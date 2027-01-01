/** HTML tables, or plain rows, to an .xlsx workbook. */
import type { Alignment, Border, BorderStyle, Cell, Workbook } from 'exceljs';

import { XLSX_MIME } from '../../utils/files';
import { loadExcelJS } from './exceljs';

export interface TablesToExcelOptions {
    /** `sheet` puts each table on a sheet of its own; `single` stacks them on one. Defaults to `sheet`. */
    layout?: 'sheet' | 'single';
    /** Sheet names in table order; `Table 1`, `Table 2`… by default. */
    sheetNames?: readonly string[];
    /** Writes text such as `1,250.50` or `12%` as numbers Excel can add up. Defaults to true. */
    detectNumbers?: boolean;
}

export interface ExcelColumn<Row> {
    header: string;
    /** A property of the row, or how to read the value. */
    value: keyof Row | ((row: Row) => string | number | boolean | Date | null | undefined);
    /** In characters; fitted to the content by default. */
    width?: number;
    /** An Excel number format, e.g. `#,##0.00`. */
    numberFormat?: string;
}

const MIN_WIDTH = 8;
const MAX_WIDTH = 60;

const toArgb = (color: string): string | undefined => {
    const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(color.trim())?.[1];
    if (hex) return `FF${hex.length == 3 ? [...hex].map((digit) => digit + digit).join('') : hex}`.toUpperCase();

    const rgb = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+))?\s*\)$/i.exec(color.trim());
    if (!rgb || (rgb[4] !== undefined && Number(rgb[4]) == 0)) return undefined;

    return `FF${rgb.slice(1, 4).map((part) => Number(part).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
};

/** Excel refuses these characters in a sheet name, names over 31 characters, and two names alike. */
const uniqueSheetName = (wanted: string, workbook: Workbook): string => {
    const base = wanted.replace(/[\\/?*[\]:]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Sheet';
    const taken = new Set(workbook.worksheets.map((sheet) => sheet.name.toLowerCase()));
    let name = base;

    for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${base.slice(0, 31 - ` (${n})`.length)} (${n})`;

    return name;
};

interface ParsedNumber {
    value: number;
    format?: string;
}

/** Plain, grouped and percent numbers only: a leading zero (a code, a phone number) stays text. */
const parseNumber = (text: string): ParsedNumber | null => {
    const match = /^(-)?(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?(%)?$/.exec(text);
    if (!match || /^0\d/.test(match[2]) || match[2].replace(/,/g, '').length > 15) return null;

    const [, minus, whole, fraction = '', percent] = match;
    const value = Number(`${minus ?? ''}${whole.replace(/,/g, '')}${fraction}`);
    const decimals = fraction ? `.${'0'.repeat(fraction.length - 1)}` : '';

    if (percent) return { value: value / 100, format: `0${decimals}%` };
    return { value, format: whole.includes(',') ? `#,##0${decimals}` : decimals ? `0${decimals}` : undefined };
};

const cellText = (cell: HTMLElement): string => {
    const copy = cell.cloneNode(true) as HTMLElement;
    const doc = copy.ownerDocument;

    for (const br of Array.from(copy.querySelectorAll('br'))) br.replaceWith(doc.createTextNode('\n'));
    for (const block of Array.from(copy.querySelectorAll('p, div, li'))) block.append(doc.createTextNode('\n'));

    return (copy.textContent ?? '').replace(/[\u00a0\t ]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{2,}/g, '\n').trim();
};

/** The first inline value for a property on the cell, or on the text inside it. */
const inlineStyle = (cell: HTMLElement, property: string): string =>
    cell.style.getPropertyValue(property) ||
    Array.from(cell.querySelectorAll<HTMLElement>('[style]')).find((element) => element.style.getPropertyValue(property))?.style.getPropertyValue(property) ||
    '';

const BORDER_STYLES: Record<string, BorderStyle> = { dotted: 'dotted', dashed: 'dashed', double: 'double' };

const borderOf = (cell: HTMLElement, side: string): Partial<Border> | undefined => {
    const style = cell.style.getPropertyValue(`border-${side}-style`);
    if (!style || style == 'none' || style == 'hidden') return undefined;

    const width = parseFloat(cell.style.getPropertyValue(`border-${side}-width`)) || 1;
    const argb = toArgb(cell.style.getPropertyValue(`border-${side}-color`)) ?? 'FF000000';

    return { style: BORDER_STYLES[style] ?? (width >= 3 ? 'thick' : width >= 2 ? 'medium' : 'thin'), color: { argb } };
};

const writeCell = (target: Cell, source: HTMLElement, detectNumbers: boolean): string => {
    const text = cellText(source);
    const number = detectNumbers ? parseNumber(text) : null;

    // Always a value, never a formula: text starting with "=" stays text.
    target.value = number ? number.value : text || null;
    if (number?.format) target.numFmt = number.format;

    const weight = inlineStyle(source, 'font-weight');
    const size = /^([\d.]+)(pt|px)$/.exec(inlineStyle(source, 'font-size'));
    const family = inlineStyle(source, 'font-family').split(',')[0].replace(/["']/g, '').trim();
    const color = toArgb(inlineStyle(source, 'color'));
    const decoration = `${inlineStyle(source, 'text-decoration')} ${inlineStyle(source, 'text-decoration-line')}`;

    target.font = {
        name: family || 'Calibri',
        size: size ? Math.round(Number(size[1]) * (size[2] == 'px' ? 0.75 : 1) * 2) / 2 : 11,
        ...(source.tagName == 'TH' || source.querySelector('b, strong') || weight == 'bold' || Number(weight) >= 600 ? { bold: true } : {}),
        ...(source.querySelector('i, em') || inlineStyle(source, 'font-style') == 'italic' ? { italic: true } : {}),
        ...(source.querySelector('u') || decoration.includes('underline') ? { underline: true } : {}),
        ...(source.querySelector('s, strike, del') || decoration.includes('line-through') ? { strike: true } : {}),
        ...(color ? { color: { argb: color } } : {}),
    };

    const background = toArgb(source.style.backgroundColor || (source.parentElement as HTMLElement | null)?.style.backgroundColor || '');
    if (background) target.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: background } };

    const horizontal = inlineStyle(source, 'text-align');
    const vertical = source.style.verticalAlign;
    target.alignment = {
        wrapText: true,
        vertical: (/^(top|middle|bottom)$/.test(vertical) ? vertical : 'top') as Alignment['vertical'],
        ...(/^(left|center|right|justify)$/.test(horizontal) ? { horizontal: horizontal as Alignment['horizontal'] } : {}),
    };
    target.border = {
        top: borderOf(source, 'top'),
        right: borderOf(source, 'right'),
        bottom: borderOf(source, 'bottom'),
        left: borderOf(source, 'left'),
    };

    return text;
};

const toBlob = async (workbook: Workbook): Promise<Blob> =>
    new Blob([(await workbook.xlsx.writeBuffer()) as BlobPart], { type: XLSX_MIME });

/** Every outermost table in the document as a workbook; null when it has none. */
export const exportTablesToExcel = async (
    source: string | Element,
    { layout = 'sheet', sheetNames = [], detectNumbers = true }: TablesToExcelOptions = {}
): Promise<Blob | null> => {
    const root = typeof source == 'string' ? new DOMParser().parseFromString(source, 'text/html').body : source;
    const tables = Array.from(root.querySelectorAll('table')).filter((table) => !table.parentElement?.closest('table'));
    if (!tables.length) return null;

    const ExcelJS = await loadExcelJS();
    const workbook = new ExcelJS.Workbook();
    let sheet = null as ReturnType<Workbook['addWorksheet']> | null;
    let top = 1;
    let widths: number[] = [];

    tables.forEach((table, index) => {
        if (!sheet || layout == 'sheet') {
            sheet = workbook.addWorksheet(uniqueSheetName(sheetNames[index] ?? (layout == 'sheet' ? `Table ${index + 1}` : 'Tables'), workbook));
            top = 1;
            widths = [];
        }

        const current = sheet;
        /** Cells a rowspan above already covers. */
        const covered = new Set<string>();
        const rows = Array.from(table.rows);

        rows.forEach((row, rowIndex) => {
            let column = 1;

            for (const cell of Array.from(row.cells)) {
                while (covered.has(`${rowIndex}:${column}`)) column++;

                // A rowspan may claim more rows than the table has.
                const rowSpan = Math.min(Math.max(1, cell.rowSpan), rows.length - rowIndex);
                const columnSpan = Math.max(1, cell.colSpan);

                for (let r = 0; r < rowSpan; r++) {
                    for (let c = 0; c < columnSpan; c++) covered.add(`${rowIndex + r}:${column + c}`);
                }

                const text = writeCell(current.getCell(top + rowIndex, column), cell, detectNumbers);

                if (rowSpan > 1 || columnSpan > 1) {
                    current.mergeCells(top + rowIndex, column, top + rowIndex + rowSpan - 1, column + columnSpan - 1);
                }
                if (columnSpan == 1) {
                    widths[column] = Math.max(widths[column] ?? MIN_WIDTH, ...text.split('\n').map((line) => line.length + 2));
                }

                column += columnSpan;
            }
        });

        widths.forEach((width, column) => {
            current.getColumn(column).width = Math.min(width, MAX_WIDTH);
        });
        top += rows.length + 1;
    });

    return toBlob(workbook);
};

/** Plain data as a one-sheet workbook with a bold, frozen and filterable header row. */
export const exportRowsToExcel = async <Row>(
    rows: readonly Row[],
    columns: readonly ExcelColumn<Row>[],
    { sheetName = 'Sheet 1' }: { sheetName?: string } = {}
): Promise<Blob> => {
    if (!columns.length) throw new Error('At least one column is required.');

    const ExcelJS = await loadExcelJS();
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(uniqueSheetName(sheetName, workbook), { views: [{ state: 'frozen', ySplit: 1 }] });
    const values = rows.map((row) =>
        columns.map(({ value }) => (typeof value == 'function' ? value(row) : (row[value] as string | number | boolean | Date | null)) ?? null)
    );

    sheet.addRow(columns.map((column) => column.header)).font = { bold: true };
    sheet.addRows(values);
    sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: columns.length } };

    columns.forEach((column, index) => {
        const target = sheet.getColumn(index + 1);
        const longest = values.reduce((most, row) => Math.max(most, String(row[index] ?? '').length), column.header.length);

        target.width = column.width ?? Math.min(MAX_WIDTH, Math.max(MIN_WIDTH, longest + 2));
        if (column.numberFormat) target.numFmt = column.numberFormat;
    });

    return toBlob(workbook);
};
