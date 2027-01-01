// @vitest-environment jsdom
import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';

import { exportRowsToExcel, exportTablesToExcel, importExcel } from '../src/export/excel';

const bytesOf = (blob: Blob) =>
    new Promise<ArrayBuffer>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result as ArrayBuffer);
        reader.onerror = () => reject(reader.error);
        reader.readAsArrayBuffer(blob);
    });

const open = async (blob: Blob | null) => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(Buffer.from(await bytesOf(blob!)) as never);
    return workbook;
};

const save = async (build: (workbook: ExcelJS.Workbook) => void) => {
    const workbook = new ExcelJS.Workbook();
    build(workbook);
    return new Uint8Array((await workbook.xlsx.writeBuffer()) as ArrayBuffer);
};

describe('exportTablesToExcel', () => {
    it('returns null without tables', async () => {
        expect(await exportTablesToExcel('<p>No tables</p>')).toBeNull();
    });

    it('writes numbers as numbers, and codes and formulas as text', async () => {
        const html = `<table><tr>${['1,250.50', '-12.5%', '007', '=1+1', '12 items'].map((t) => `<td>${t}</td>`).join('')}</tr></table>`;
        const row = (await open(await exportTablesToExcel(html))).worksheets[0].getRow(1);

        expect(row.getCell(1).value).toBe(1250.5);
        expect(row.getCell(1).numFmt).toBe('#,##0.00');
        expect(row.getCell(2).value).toBeCloseTo(-0.125);
        expect(row.getCell(2).numFmt).toBe('0.0%');
        expect(row.getCell(3).value).toBe('007');
        expect(row.getCell(4).value).toBe('=1+1');
        expect(row.getCell(4).type).toBe(ExcelJS.ValueType.String);
        expect(row.getCell(5).value).toBe('12 items');
    });

    it('keeps merged cells in place, including a rowspan past the last row', async () => {
        const html =
            '<table><tr><td rowspan="2">A</td><td colspan="2">B</td></tr><tr><td>C</td><td rowspan="9">D</td></tr></table>';
        const sheet = (await open(await exportTablesToExcel(html))).worksheets[0];

        expect(sheet.getCell('A2').master.address).toBe('A1');
        expect(sheet.getCell('C1').master.address).toBe('B1');
        expect(sheet.getCell('B2').value).toBe('C');
        expect(sheet.getCell('C2').value).toBe('D');
        expect(sheet.rowCount).toBe(2);
    });

    it('carries cell formatting over', async () => {
        const html =
            '<table><tr><th style="background-color:#0b6b5d;text-align:center;border-top:2px dashed #ff0000"><span style="color:rgb(255,255,255);font-size:14pt">Region</span></th></tr></table>';
        const cell = (await open(await exportTablesToExcel(html))).worksheets[0].getCell('A1');

        expect(cell.font).toMatchObject({ bold: true, size: 14, color: { argb: 'FFFFFFFF' } });
        expect(cell.fill).toMatchObject({ pattern: 'solid', fgColor: { argb: 'FF0B6B5D' } });
        expect(cell.alignment.horizontal).toBe('center');
        expect(cell.border.top).toMatchObject({ style: 'dashed', color: { argb: 'FFFF0000' } });
    });

    it('gives every table a valid, unique sheet name', async () => {
        const html = '<table><tr><td>1</td></tr></table>'.repeat(3);
        const long = 'A very long sheet name: with [bad] characters?';
        const names = (await open(await exportTablesToExcel(html, { sheetNames: [long, long, ''] }))).worksheets.map((s) => s.name);

        expect(new Set(names).size).toBe(3);
        for (const name of names) expect(name).toMatch(/^[^\\/?*[\]:]{1,31}$/);
    });

    it('stacks tables on one sheet when asked', async () => {
        const html = '<table><tr><td>a</td></tr></table><table><tr><td>b</td></tr></table>';
        const workbook = await open(await exportTablesToExcel(html, { layout: 'single' }));

        expect(workbook.worksheets).toHaveLength(1);
        expect(workbook.worksheets[0].getCell('A3').value).toBe('b');
    });
});

describe('importExcel', () => {
    it('brings values, merges and formats in, and escapes text', async () => {
        const file = await save((workbook) => {
            const sheet = workbook.addWorksheet('Budget');
            sheet.getCell('A1').value = '<img src=x onerror=alert(1)>';
            sheet.mergeCells('A1:B1');
            sheet.getCell('A2').value = 1234.5;
            sheet.getCell('A2').numFmt = '$#,##0.00';
            sheet.getCell('B2').value = { formula: 'A2*2', result: 2469 };
            sheet.getCell('A3').value = new Date(Date.UTC(2026, 5, 30));
            sheet.getCell('B3').value = 0.125;
            sheet.getCell('B3').numFmt = '0.0%';
            workbook.addWorksheet('Empty');
            workbook.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = 'secret';
        });
        const sheets = await importExcel(file);
        const holder = document.createElement('div');
        holder.innerHTML = sheets[0].html;

        expect(sheets.map((sheet) => sheet.name)).toEqual(['Budget']);
        expect(holder.querySelector('img')).toBeNull();
        expect(holder.querySelector('td')!.colSpan).toBe(2);
        expect(Array.from(holder.querySelectorAll('td')).map((cell) => cell.textContent)).toEqual([
            '<img src=x onerror=alert(1)>',
            '$1,234.50',
            '2469',
            '2026-06-30',
            '12.5%',
        ]);
    });

    it('stops at the row limit and says so', async () => {
        const file = await save((workbook) => workbook.addWorksheet('Long').addRows(Array.from({ length: 20 }, (_, i) => [i + 1])));
        const [sheet] = await importExcel(file, { maxRows: 5 });

        expect(sheet).toMatchObject({ rows: 5, truncated: true });
    });

    it('explains a file that is not a workbook', async () => {
        await expect(importExcel(new TextEncoder().encode('nope'))).rejects.toThrow(/not an Excel/);
    });
});

it('exportRowsToExcel writes a header and typed values', async () => {
    const rows = [{ item: 'Lamp', price: 38 }];
    const sheet = (
        await open(
            await exportRowsToExcel(rows, [
                { header: 'Item', value: 'item' },
                { header: 'Double', value: (row) => row.price * 2, numberFormat: '#,##0.00' },
            ])
        )
    ).worksheets[0];

    expect(sheet.getRow(1).getCell(1).font.bold).toBe(true);
    expect(sheet.getRow(2).getCell(2).value).toBe(76);
});
