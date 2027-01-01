/** Spreadsheets to HTML tables the editor can hold: values, merges, widths and cell formatting. */
import type { Alignment, Border, Cell, Color, Fill, Worksheet } from 'exceljs';

import { loadExcelJS } from './exceljs';

export interface ExcelImportOptions {
    /** Sheets to read, by name; every visible sheet by default. */
    sheets?: readonly string[];
    /** Rows read per sheet; the rest is left out and reported as `truncated`. Defaults to 1000. */
    maxRows?: number;
    /** Columns read per sheet. Defaults to 50. */
    maxColumns?: number;
}

export interface ExcelSheetHtml {
    name: string;
    /** One `<table>`. */
    html: string;
    rows: number;
    columns: number;
    truncated: boolean;
}

const DEFAULT_COLUMN_CHARS = 8.43;
const PX_PER_CHAR = 7;

const escapeHtml = (value: string): string =>
    value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** An ARGB colour as CSS; theme and indexed colours have no value of their own in the file. */
const cssColor = (color: Partial<Color> | undefined): string | null =>
    color?.argb && /^[0-9a-f]{8}$/i.test(color.argb) ? `#${color.argb.slice(2)}` : null;

const BORDER_CSS: Record<string, string> = {
    thin: '1px solid',
    hair: '1px dotted',
    dotted: '1px dotted',
    dashed: '1px dashed',
    dashDot: '1px dashed',
    dashDotDot: '1px dashed',
    medium: '2px solid',
    mediumDashed: '2px dashed',
    mediumDashDot: '2px dashed',
    mediumDashDotDot: '2px dashed',
    slantDashDot: '2px dashed',
    thick: '3px solid',
    double: '3px double',
};

const borderCss = (border: Partial<Border> | undefined): string =>
    border?.style ? `${BORDER_CSS[border.style] ?? '1px solid'} ${cssColor(border.color) ?? '#000000'}` : '1px solid #d0d0d0';

const fillCss = (fill: Fill | undefined): string | null =>
    fill?.type == 'pattern' && fill.pattern == 'solid' ? cssColor(fill.fgColor) : null;

const VERTICAL: Partial<Record<NonNullable<Alignment['vertical']>, string>> = { top: 'top', middle: 'middle', bottom: 'bottom' };

const pad = (value: number) => String(value).padStart(2, '0');

const formatDate = (date: Date): string => {
    const day = `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
    const time = `${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}`;
    return time == '00:00' ? day : `${day} ${time}`;
};

/** A number in the common formats: decimals, thousands, percent and a literal currency sign. */
const formatNumber = (value: number, format: string | undefined): string => {
    const pattern = (format ?? '').split(';')[0];
    if (!pattern || pattern == 'General' || pattern == '@') return String(Number(value.toPrecision(15)));

    const percent = pattern.includes('%');
    const decimals = /[0#?]\.([0#?]+)/.exec(pattern)?.[1].length ?? 0;
    const grouped = /[#0],[#0]/.test(pattern);
    const amount = (percent ? value * 100 : value).toLocaleString('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
        useGrouping: grouped,
    });
    const sign = /\[\$([^\]-]+)/.exec(pattern)?.[1] ?? /[$€£¥₹]/.exec(pattern)?.[0] ?? '';

    return `${amount.startsWith('-') ? '-' : ''}${sign}${amount.replace(/^-/, '')}${percent ? '%' : ''}`;
};

const valueText = (value: unknown, format?: string): string => {
    if (value == null) return '';
    if (value instanceof Date) return formatDate(value);
    if (typeof value == 'number') return formatNumber(value, format);
    if (typeof value == 'boolean') return value ? 'TRUE' : 'FALSE';
    if (typeof value != 'object') return String(value);

    if ('richText' in value) return (value.richText as { text: string }[]).map((run) => run.text).join('');
    if ('error' in value) return String(value.error);
    if ('result' in value) return valueText(value.result, format);
    if ('text' in value) return valueText(value.text, format);
    // A formula saved without its result: the sheet shows nothing until it is recalculated.
    return '';
};

const isNumeric = (cell: Cell): boolean => {
    const value = cell.value as unknown;
    const shown = value && typeof value == 'object' && 'result' in value ? value.result : value;
    return typeof shown == 'number' || shown instanceof Date;
};

const cellHtml = (cell: Cell, span: { rows: number; columns: number }): string => {
    const { font, alignment, border, fill } = cell;
    const styles = [
        `border-top:${borderCss(border?.top)}`,
        `border-right:${borderCss(border?.right)}`,
        `border-bottom:${borderCss(border?.bottom)}`,
        `border-left:${borderCss(border?.left)}`,
        'padding:2px 6px',
        `text-align:${alignment?.horizontal && /^(left|center|right|justify)$/.test(alignment.horizontal) ? alignment.horizontal : isNumeric(cell) ? 'right' : 'left'}`,
        `vertical-align:${(alignment?.vertical && VERTICAL[alignment.vertical]) ?? 'bottom'}`,
    ];
    const background = fillCss(fill);
    if (background) styles.push(`background-color:${background}`);

    const textStyles: string[] = [];
    const color = cssColor(font?.color);
    if (font?.name) textStyles.push(`font-family:${font.name.replace(/[^\w -]/g, '')}`);
    if (font?.size) textStyles.push(`font-size:${font.size}pt`);
    if (color) textStyles.push(`color:${color}`);
    if (font?.bold) textStyles.push('font-weight:bold');
    if (font?.italic) textStyles.push('font-style:italic');
    const lines = [font?.underline && font.underline != 'none' ? 'underline' : '', font?.strike ? 'line-through' : ''].filter(Boolean);
    if (lines.length) textStyles.push(`text-decoration:${lines.join(' ')}`);

    const text = escapeHtml(valueText(cell.value, cell.numFmt)).replace(/\r?\n/g, '<br>');
    const content = text ? (textStyles.length ? `<span style="${textStyles.join(';')}">${text}</span>` : text) : '<br>';

    return (
        `<td${span.rows > 1 ? ` rowspan="${span.rows}"` : ''}${span.columns > 1 ? ` colspan="${span.columns}"` : ''}` +
        ` style="${styles.join(';')}">${content}</td>`
    );
};

const sheetHtml = (sheet: Worksheet, maxRows: number, maxColumns: number): ExcelSheetHtml | null => {
    let lastRow = 0;
    let lastColumn = 0;

    // Formatting alone can stretch a sheet to its last row, so only cells that hold something count.
    sheet.eachRow((row, rowNumber) =>
        row.eachCell((cell, columnNumber) => {
            if (valueText(cell.value, cell.numFmt) == '') return;
            lastRow = Math.max(lastRow, rowNumber);
            lastColumn = Math.max(lastColumn, columnNumber);
        })
    );
    if (!lastRow) return null;

    const rows = Math.min(lastRow, maxRows);
    const columns = Math.min(lastColumn, maxColumns);

    /** How far each merge reaches from its master, within what is read. */
    const spans = new Map<string, { rows: number; columns: number }>();
    for (let r = 1; r <= rows; r++) {
        for (let c = 1; c <= columns; c++) {
            const cell = sheet.getCell(r, c);
            if (!cell.isMerged) continue;

            const span = spans.get(cell.master.address) ?? { rows: 1, columns: 1 };
            span.rows = Math.max(span.rows, r - Number(cell.master.row) + 1);
            span.columns = Math.max(span.columns, c - Number(cell.master.col) + 1);
            spans.set(cell.master.address, span);
        }
    }

    const body: string[] = [];
    for (let r = 1; r <= rows; r++) {
        const cells: string[] = [];
        for (let c = 1; c <= columns; c++) {
            const cell = sheet.getCell(r, c);
            if (cell.isMerged && cell.master.address != cell.address) continue;
            cells.push(cellHtml(cell, spans.get(cell.address) ?? { rows: 1, columns: 1 }));
        }
        body.push(`<tr>${cells.join('')}</tr>`);
    }

    const widths = Array.from({ length: columns }, (_, index) =>
        Math.round((sheet.getColumn(index + 1).width ?? DEFAULT_COLUMN_CHARS) * PX_PER_CHAR + 5)
    );

    return {
        name: sheet.name,
        html:
            `<table style="border-collapse:collapse;width:${widths.reduce((sum, width) => sum + width, 0)}px">` +
            `<colgroup>${widths.map((width) => `<col style="width:${width}px">`).join('')}</colgroup>` +
            `<tbody>${body.join('')}</tbody></table>`,
        rows,
        columns,
        truncated: lastRow > rows || lastColumn > columns,
    };
};

/** Reads an .xlsx file; empty and hidden sheets are left out. */
export const importExcel = async (
    file: Blob | ArrayBuffer | Uint8Array,
    { sheets, maxRows = 1000, maxColumns = 50 }: ExcelImportOptions = {}
): Promise<ExcelSheetHtml[]> => {
    const ExcelJS = await loadExcelJS();
    const workbook = new ExcelJS.Workbook();
    const data = file instanceof Blob ? await file.arrayBuffer() : file;

    try {
        await workbook.xlsx.load(data as ArrayBuffer);
    } catch {
        throw new Error('This file is not an Excel (.xlsx) workbook. Save it as .xlsx in Excel and try again.');
    }

    return workbook.worksheets
        .filter((sheet) => (sheets ? sheets.includes(sheet.name) : sheet.state == 'visible'))
        .map((sheet) => sheetHtml(sheet, maxRows, maxColumns))
        .filter((sheet): sheet is ExcelSheetHtml => sheet != null);
};
