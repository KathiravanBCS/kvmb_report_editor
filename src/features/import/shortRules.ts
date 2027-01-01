/*
 * A short rule in Word, like the dash under a cover's subtitle, is an empty paragraph with a bottom border, shortened by
 * a right indent. In a table cell that indent is a fixed length, but the editor can hold the table narrower than Word did,
 * and the same indent then leaves the line no room at all. The editor has one block that keeps its own length, a horizontal
 * line, so such a paragraph is imported as one, as long as Word drew it, and the Word export turns it back into the indent.
 */
import { textOf } from './paragraphAlignment';
import type { AlignedParagraph } from './paragraphGeometry';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** What Word gives a cell that states no margin of its own, per side, in twips. */
const DEFAULT_CELL_MARGIN = 108;

const PX_PER_TWIP = 96 / 1440;

const own = (parent: Element | null, name: string): Element | null =>
    (parent && Array.from(parent.children).find((el) => el.localName == name && el.namespaceURI == W_NS)) || null;

const twips = (el: Element | null, ...names: string[]): number | undefined => {
    for (const name of names) {
        const value = el?.getAttributeNS(W_NS, name);

        if (value != null && /^-?\d+$/.test(value)) return Number(value);
    }

    return undefined;
};

const drawn = (border: Element | null): boolean => {
    const style = border?.getAttributeNS(W_NS, 'val');

    return !!border && !!style && style != 'none' && style != 'nil';
};

/** The text width of the cell holding `paragraph`, in twips: its width less its left and right margins. */
const cellTextWidth = (paragraph: Element): number | null => {
    let cell: Element | null = paragraph.parentElement;
    while (cell && cell.localName != 'tc') cell = cell.parentElement;
    if (!cell) return null;

    const properties = own(cell, 'tcPr');
    const width = own(properties, 'tcW');
    if (!width || (width.getAttributeNS(W_NS, 'type') ?? 'dxa') != 'dxa') return null;

    const total = twips(width, 'w');
    if (!total) return null;

    const table = cell.parentElement?.parentElement ?? null;
    const tableMargins = own(own(table, 'tblPr'), 'tblCellMar');
    const cellMargins = own(properties, 'tcMar');

    const side = (names: string[]) =>
        twips(own(cellMargins, names[0]) ?? own(cellMargins, names[1]), 'w') ??
        twips(own(tableMargins, names[0]) ?? own(tableMargins, names[1]), 'w') ??
        DEFAULT_CELL_MARGIN;

    return total - side(['left', 'start']) - side(['right', 'end']);
};

/** The indents of an empty paragraph that is only a bottom rule, shortened from the right, in twips; null for any other. */
const ruleIndents = (paragraph: Element): { left: number; right: number } | null => {
    const properties = own(paragraph, 'pPr');
    const borders = own(properties, 'pBdr');

    if (!drawn(own(borders, 'bottom'))) return null;
    if (['top', 'left', 'right', 'between', 'bar'].some((name) => drawn(own(borders, name)))) return null;

    const indent = own(properties, 'ind');
    const right = twips(indent, 'right', 'end');
    if (!right || right <= 0) return null;

    if (textOf(paragraph).trim()) return null;
    if (['drawing', 'pict', 'object'].some((name) => paragraph.getElementsByTagNameNS(W_NS, name).length)) return null;

    return { left: Math.max(0, twips(indent, 'left', 'start') ?? 0), right };
};

const px = (value: number) => `${Math.round(value * 100) / 100}px`;

export const shortRulesAsLines = (paragraphs: AlignedParagraph[]): void => {
    for (const { source, element } of paragraphs) {
        const indents = ruleIndents(source);
        const text = indents ? cellTextWidth(source) : null;

        if (!indents || !text) continue;

        const length = text - indents.left - indents.right;
        const { borderBottomWidth: width, borderBottomStyle: style, borderBottomColor: color } = element.style;

        if (length <= 0 || !width || !style || style == 'none') continue;

        // The empty line above the border takes the room the rule's top margin now stands for.
        const above = (Number.parseFloat(element.style.marginTop) || 0) + (Number.parseFloat(element.style.lineHeight) || 17);
        const below = Number.parseFloat(element.style.marginBottom) || 0;

        const line = element.ownerDocument.createElement('hr');

        line.setAttribute(
            'style',
            `width:${px(length * PX_PER_TWIP)};` +
                `margin:${px(above)} 0 ${px(below)} ${px(indents.left * PX_PER_TWIP)};` +
                `border-top:${width} ${style} ${color || '#000'}`
        );
        // The indent used to hold its cell open (a margin counts toward the cell's least width), and the columns beside
        // it were laid out against that. The cell keeps the width it had, rather than shrinking to the page and
        // wrapping the text around the line differently from Word.
        const cell = element.closest<HTMLElement>('td, th');

        if (cell) {
            // The editor sizes every cell by its border box, padding included.
            const paddings = (Number.parseFloat(cell.style.paddingLeft) || 0) + (Number.parseFloat(cell.style.paddingRight) || 0);
            const held = (indents.left + indents.right) * PX_PER_TWIP + paddings;

            if (held > (Number.parseFloat(cell.style.minWidth) || 0)) cell.style.minWidth = px(held);
        }

        element.replaceWith(line);
    }
};
