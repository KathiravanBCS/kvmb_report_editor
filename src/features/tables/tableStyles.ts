/*
 * Table styles: the company's own group, then Word-style Plain, Grid and List families, each in the
 * automatic colour and the six Office accents. A style is roosterjs table metadata; `formatTableStyle`
 * applies one to the table at the caret and keeps text readable on dark header and first-column fills.
 */
import {
    TableBorderFormat,
    applyTableFormat,
    getFirstSelectedTable,
    mutateBlock,
    mutateSegment,
    updateTableCellMetadata,
} from 'roosterjs-content-model-dom';
import type {
    IEditor,
    ReadonlyContentModelTable,
    TableMetadataFormat,
} from 'roosterjs-content-model-types';

import { COMPANY_GREY, COMPANY_INK, COMPANY_ORANGE } from '../formatting/companyColors';

export interface TableStyle {
    key: string;
    label: string;
    format: TableMetadataFormat;
}

export interface TableStyleGroup {
    label: string;
    styles: TableStyle[];
}

interface Palette {
    main: string;
    l80: string;
    l60: string;
    l40: string;
}

const channel = (hex: string, index: number) => parseInt(hex.slice(1 + index * 2, 3 + index * 2), 16);

const hex2 = (value: number) =>
    Math.round(Math.min(255, Math.max(0, value)))
        .toString(16)
        .padStart(2, '0');

/** Word's "Lighter n%": the colour's hue and saturation with its lightness moved toward white. */
const lighter = (hex: string, amount: number): string => {
    const [r, g, b] = [0, 1, 2].map((index) => channel(hex, index) / 255);
    const high = Math.max(r, g, b);
    const low = Math.min(r, g, b);
    const light = (high + low) / 2;
    const span = high - low;
    const sat = span == 0 ? 0 : span / (1 - Math.abs(2 * light - 1));
    let hue = 0;

    if (span != 0) {
        if (high == r) hue = ((g - b) / span) % 6;
        else if (high == g) hue = (b - r) / span + 2;
        else hue = (r - g) / span + 4;
    }

    const next = light * (1 - amount) + amount;
    const chroma = (1 - Math.abs(2 * next - 1)) * sat;
    const x = chroma * (1 - Math.abs((((hue % 6) + 6) % 6) % 2 - 1));
    const m = next - chroma / 2;
    const sector = Math.floor(((hue % 6) + 6) % 6);
    const [dr, dg, db] = [
        [chroma, x, 0],
        [x, chroma, 0],
        [0, chroma, x],
        [0, x, chroma],
        [x, 0, chroma],
        [chroma, 0, x],
    ][sector];

    return `#${hex2((dr + m) * 255)}${hex2((dg + m) * 255)}${hex2((db + m) * 255)}`;
};

const palette = (main: string): Palette => ({
    main,
    l80: lighter(main, 0.8),
    l60: lighter(main, 0.6),
    l40: lighter(main, 0.4),
});

const ACCENTS: { suffix: string; label: string; colors: Palette }[] = [
    { suffix: '', label: '', colors: palette('#000000') },
    { suffix: '_ACCENT_1', label: ' - Accent 1', colors: palette('#156082') },
    { suffix: '_ACCENT_2', label: ' - Accent 2', colors: palette('#E97132') },
    { suffix: '_ACCENT_3', label: ' - Accent 3', colors: palette('#196B24') },
    { suffix: '_ACCENT_4', label: ' - Accent 4', colors: palette('#0F9ED5') },
    { suffix: '_ACCENT_5', label: ' - Accent 5', colors: palette('#A02B93') },
    { suffix: '_ACCENT_6', label: ' - Accent 6', colors: palette('#4EA72E') },
];

const bold = { fontWeight: 'bold' };

const style = (overrides: TableMetadataFormat): TableMetadataFormat => ({
    topBorderColor: null,
    bottomBorderColor: null,
    verticalBorderColor: null,
    hasHeaderRow: true,
    hasFirstColumn: false,
    hasBandedRows: false,
    hasBandedColumns: false,
    tableBorderFormat: TableBorderFormat.Default,
    bgColorEven: null,
    bgColorOdd: null,
    headerRowColor: null,
    verticalAlign: null,
    ...overrides,
});

const LINE = '#ABABAB';
const SHADE = '#F2F2F2';

const companyHeader = { ...bold, textAlign: 'center' } as const;

/** A coloured header over a table with no rules at all. */
const companyOpen = (headerRowColor: string): TableMetadataFormat =>
    style({
        tableBorderFormat: TableBorderFormat.Clear,
        headerRowColor,
        verticalAlign: 'middle',
        headerRowCustomStyles: companyHeader,
    });

/** The same header with a thin black rule round every cell, the header's included. */
const companyGrid = (headerRowColor: string): TableMetadataFormat =>
    style({
        topBorderColor: COMPANY_INK,
        bottomBorderColor: COMPANY_INK,
        verticalBorderColor: COMPANY_INK,
        headerRowColor,
        verticalAlign: 'middle',
        headerRowCustomStyles: {
            ...companyHeader,
            borderTopColor: COMPANY_INK,
            borderRightColor: COMPANY_INK,
            borderBottomColor: COMPANY_INK,
            borderLeftColor: COMPANY_INK,
        },
    });

const COMPANY_STYLES: TableStyle[] = [
    { key: 'KVMB_ORANGE_HEADER', label: 'Brand Orange Header', format: companyOpen(COMPANY_ORANGE) },
    { key: 'KVMB_ORANGE_GRID', label: 'Brand Orange Grid', format: companyGrid(COMPANY_ORANGE) },
    { key: 'KVMB_GREY_HEADER', label: 'Brand Grey Header', format: companyOpen(COMPANY_GREY) },
    { key: 'KVMB_GREY_GRID', label: 'Brand Grey Grid', format: companyGrid(COMPANY_GREY) },
];

const PLAIN_STYLES: TableStyle[] = [
    {
        key: 'TABLE_GRID',
        label: 'Table Grid',
        format: style({
            topBorderColor: LINE,
            bottomBorderColor: LINE,
            verticalBorderColor: LINE,
            hasHeaderRow: false,
        }),
    },
    {
        key: 'PLAIN_TABLE_1',
        label: 'Plain Table 1',
        format: style({
            topBorderColor: LINE,
            bottomBorderColor: LINE,
            hasBandedRows: true,
            bgColorOdd: SHADE,
            hasFirstColumn: true,
            headerRowCustomStyles: { ...bold, borderBottomColor: LINE },
            firstColumnCustomStyles: bold,
        }),
    },
    {
        key: 'PLAIN_TABLE_2',
        label: 'Plain Table 2',
        format: style({
            topBorderColor: LINE,
            bottomBorderColor: LINE,
            tableBorderFormat: TableBorderFormat.EspecialType2,
            hasFirstColumn: true,
            headerRowCustomStyles: bold,
            firstColumnCustomStyles: bold,
        }),
    },
    {
        key: 'PLAIN_TABLE_3',
        label: 'Plain Table 3',
        format: style({
            tableBorderFormat: TableBorderFormat.Clear,
            hasFirstColumn: true,
            headerRowCustomStyles: { ...bold, borderBottomColor: LINE },
            firstColumnCustomStyles: { borderRightColor: LINE },
        }),
    },
    {
        key: 'PLAIN_TABLE_4',
        label: 'Plain Table 4',
        format: style({
            tableBorderFormat: TableBorderFormat.Clear,
            hasBandedRows: true,
            bgColorOdd: SHADE,
            hasFirstColumn: true,
            headerRowCustomStyles: bold,
            firstColumnCustomStyles: bold,
        }),
    },
    {
        key: 'PLAIN_TABLE_5',
        label: 'Plain Table 5',
        format: style({
            tableBorderFormat: TableBorderFormat.Clear,
            hasFirstColumn: true,
            headerRowCustomStyles: { italic: true, borderBottomColor: LINE },
            firstColumnCustomStyles: { italic: true, borderRightColor: LINE, textAlign: 'end' },
        }),
    },
];

interface Family {
    key: string;
    label: string;
    build(colors: Palette): TableMetadataFormat;
}

const GRID_FAMILIES: Family[] = [
    {
        key: 'GRID_TABLE_1_LIGHT',
        label: 'Grid Table 1 Light',
        build: (c) =>
            style({
                topBorderColor: c.l60,
                bottomBorderColor: c.l60,
                verticalBorderColor: c.l60,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.l40 },
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'GRID_TABLE_2',
        label: 'Grid Table 2',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.main },
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'GRID_TABLE_3',
        label: 'Grid Table 3',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                verticalBorderColor: c.l40,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.main },
                firstColumnCustomStyles: { ...bold, borderRightColor: c.main },
            }),
    },
    {
        key: 'GRID_TABLE_4',
        label: 'Grid Table 4',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                verticalBorderColor: c.l40,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                headerRowColor: c.main,
                hasFirstColumn: true,
                headerRowCustomStyles: bold,
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'GRID_TABLE_5_DARK',
        label: 'Grid Table 5 Dark',
        build: (c) =>
            style({
                topBorderColor: '#FFFFFF',
                bottomBorderColor: '#FFFFFF',
                verticalBorderColor: '#FFFFFF',
                hasBandedRows: true,
                bgColorOdd: c.l60,
                bgColorEven: c.l80,
                headerRowColor: c.main,
                hasFirstColumn: true,
                headerRowCustomStyles: bold,
                firstColumnCustomStyles: { ...bold, backgroundColor: c.main },
            }),
    },
    {
        key: 'GRID_TABLE_6_COLORFUL',
        label: 'Grid Table 6 Colorful',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                verticalBorderColor: c.l40,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.main },
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'GRID_TABLE_7_COLORFUL',
        label: 'Grid Table 7 Colorful',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                verticalBorderColor: c.l40,
                tableBorderFormat: TableBorderFormat.NoSideBorders,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.main },
                firstColumnCustomStyles: { ...bold, italic: true },
            }),
    },
];

const LIST_FAMILIES: Family[] = [
    {
        key: 'LIST_TABLE_1_LIGHT',
        label: 'List Table 1 Light',
        build: (c) =>
            style({
                tableBorderFormat: TableBorderFormat.Clear,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.l40 },
            }),
    },
    {
        key: 'LIST_TABLE_2',
        label: 'List Table 2',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.l40 },
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'LIST_TABLE_3',
        label: 'List Table 3',
        build: (c) =>
            style({
                topBorderColor: c.main,
                bottomBorderColor: c.main,
                verticalBorderColor: c.main,
                tableBorderFormat: TableBorderFormat.ListWithSideBorders,
                headerRowColor: c.main,
                hasFirstColumn: true,
                headerRowCustomStyles: bold,
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'LIST_TABLE_4',
        label: 'List Table 4',
        build: (c) =>
            style({
                topBorderColor: c.l40,
                bottomBorderColor: c.l40,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                headerRowColor: c.main,
                hasFirstColumn: true,
                headerRowCustomStyles: bold,
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'LIST_TABLE_5_DARK',
        label: 'List Table 5 Dark',
        build: (c) =>
            style({
                tableBorderFormat: TableBorderFormat.Clear,
                hasBandedRows: true,
                bgColorOdd: c.l60,
                bgColorEven: c.l80,
                headerRowColor: c.main,
                hasFirstColumn: true,
                headerRowCustomStyles: bold,
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'LIST_TABLE_6_COLORFUL',
        label: 'List Table 6 Colorful',
        build: (c) =>
            style({
                topBorderColor: c.main,
                bottomBorderColor: c.main,
                hasBandedRows: true,
                bgColorOdd: c.l80,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, borderBottomColor: c.main },
                firstColumnCustomStyles: bold,
            }),
    },
    {
        key: 'LIST_TABLE_7_COLORFUL',
        label: 'List Table 7 Colorful',
        build: (c) =>
            style({
                tableBorderFormat: TableBorderFormat.Clear,
                hasFirstColumn: true,
                headerRowCustomStyles: { ...bold, italic: true, borderBottomColor: c.main },
                firstColumnCustomStyles: { ...bold, italic: true },
            }),
    },
];

const expand = (families: Family[]): TableStyle[] =>
    families.flatMap((family) =>
        ACCENTS.map((accent) => ({
            key: family.key + accent.suffix,
            label: family.label + accent.label,
            format: family.build(accent.colors),
        }))
    );

export const TABLE_STYLE_GROUPS: TableStyleGroup[] = [
    { label: 'Brand Tables', styles: COMPANY_STYLES },
    { label: 'Plain Tables', styles: PLAIN_STYLES },
    { label: 'Grid Tables', styles: expand(GRID_FAMILIES) },
    { label: 'List Tables', styles: expand(LIST_FAMILIES) },
];

const ALL_STYLES = TABLE_STYLE_GROUPS.flatMap((group) => group.styles);

export const findTableStyle = (key: string): TableStyle | undefined =>
    ALL_STYLES.find((entry) => entry.key == key);

/** What makes one style differ from another; the header, first-column and banding switches are the user's own. */
const signature = (format: TableMetadataFormat | undefined) =>
    JSON.stringify([
        format?.tableBorderFormat ?? null,
        format?.topBorderColor ?? null,
        format?.bottomBorderColor ?? null,
        format?.verticalBorderColor ?? null,
        format?.headerRowColor ?? null,
        format?.bgColorEven ?? null,
        format?.bgColorOdd ?? null,
        format?.headerRowCustomStyles ?? null,
        format?.firstColumnCustomStyles ?? null,
    ]);

const SIGNATURES = new Map(ALL_STYLES.map((entry) => [signature(entry.format), entry.key]));

/** The style a table's stored metadata matches, for highlighting it in the gallery. */
export const findTableStyleKey = (format: TableMetadataFormat | undefined): string | undefined =>
    format ? SIGNATURES.get(signature(format)) : undefined;

const WHITE = '#ffffff';
const DARK_FILL_LUMINANCE = 0.4;

const luminanceOf = (hex: string): number | undefined => {
    const match = /^#([0-9a-f]{6})$/i.exec(hex.trim());

    if (!match) return undefined;

    const [r, g, b] = [0, 1, 2].map((index) => {
        const value = channel(`#${match[1]}`, index) / 255;

        return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
    });

    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};

/** White on a fill dark enough for it, as Word's accent headers; undefined leaves the default. */
export const textColorOn = (fill: string | undefined): string | undefined => {
    const luminance = fill ? luminanceOf(fill) : undefined;

    return luminance !== undefined && luminance < DARK_FILL_LUMINANCE ? WHITE : undefined;
};

const isAutomaticText = (color: string | undefined) =>
    !!color && /^(#fff(fff)?|#000(000)?|white|black|rgb\(255, ?255, ?255\)|rgb\(0, ?0, ?0\))$/i.test(color.trim());

const sameText = (color: string | undefined, target: string | undefined) =>
    target === undefined ? !color : !!color && color.trim().toLowerCase() == target;

/** An explicit colour the user chose is kept; only the automatic black or white follows the fill. */
const needsText = (color: string | undefined, target: string | undefined) =>
    (!color || isAutomaticText(color)) && !sameText(color, target);

const retintCell = (readonlyCell: ReadonlyContentModelTable['rows'][number]['cells'][number]) => {
    const fill = readonlyCell.format.backgroundColor;

    if (!fill) return;

    const target = textColorOn(fill);
    const stale =
        needsText(readonlyCell.format.textColor, target) ||
        readonlyCell.blocks.some(
            (block) =>
                block.blockType == 'Paragraph' &&
                (needsText(block.segmentFormat?.textColor, target) ||
                    block.segments.some((segment) => needsText(segment.format.textColor, target)))
        );

    if (!stale) return;

    const cell = mutateBlock(readonlyCell);

    if (target) cell.format.textColor = target;
    else delete cell.format.textColor;

    cell.blocks.forEach((readonlyBlock) => {
        if (readonlyBlock.blockType != 'Paragraph') return;

        const block = mutateBlock(readonlyBlock);

        if (needsText(block.segmentFormat?.textColor, target)) {
            if (target) block.segmentFormat = { ...block.segmentFormat, textColor: target };
            else delete block.segmentFormat?.textColor;
        }

        block.segments.forEach((segment) => {
            if (!needsText(segment.format.textColor, target)) return;

            mutateSegment(block, segment, (editable) => {
                if (target) editable.format.textColor = target;
                else delete editable.format.textColor;
            });
        });
    });
};

/** Applies a style, or a change to one, to the table at the caret as a single edit. */
export const formatTableStyle = (
    editor: IEditor,
    format: TableMetadataFormat,
    keepCellShade = false
) => {
    editor.focus();

    editor.formatContentModel(
        (model) => {
            const [table] = getFirstSelectedTable(model);

            if (!table) return false;

            table.rows.forEach((row) =>
                row.cells.forEach((cell) =>
                    updateTableCellMetadata(mutateBlock(cell), (metadata) => {
                        if (metadata) delete metadata.borderOverride;

                        return metadata;
                    })
                )
            );

            applyTableFormat(table, format, keepCellShade);
            table.rows.forEach((row) => row.cells.forEach(retintCell));

            return true;
        },
        { apiName: 'formatTable' }
    );
};
