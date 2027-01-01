// Page numbering: where the count starts and stops, how a number is written and which side the
// odd pages print it on. The numbers themselves stay {{page}} fields in the header and footer.
export const PAGE_FIELD = '{{page}}';
export const PAGES_FIELD = '{{pages}}';

export type PageNumberStyle = 'decimal' | 'lowerRoman' | 'upperRoman' | 'lowerLetter' | 'upperLetter';
export type PageNumberSides = 'none' | 'oddRight' | 'oddLeft';

export interface PageNumbering {
    /** The number printed on the first numbered page. */
    start: number;
    style: PageNumberStyle;
    /** The first page that prints a number, counting from 1. */
    from: number;
    /** The last page that prints one; 0 runs through the last page of the document. */
    to: number;
    /** Odd pages carry the number on one side and even pages on the other. */
    sides: PageNumberSides;
}

export const DEFAULT_NUMBERING: PageNumbering = { start: 1, style: 'decimal', from: 1, to: 0, sides: 'none' };

export const NUMBER_STYLES: { value: PageNumberStyle; label: string }[] = [
    { value: 'decimal', label: '1, 2, 3' },
    { value: 'lowerRoman', label: 'i, ii, iii' },
    { value: 'upperRoman', label: 'I, II, III' },
    { value: 'lowerLetter', label: 'a, b, c' },
    { value: 'upperLetter', label: 'A, B, C' },
];

export const NUMBER_SIDES: { value: PageNumberSides; label: string }[] = [
    { value: 'none', label: 'None' },
    { value: 'oddRight', label: 'Odd pages on the right, even pages on the left' },
    { value: 'oddLeft', label: 'Odd pages on the left, even pages on the right' },
];

const MAX_PAGE = 9999;

const whole = (value: unknown, min: number, max: number, fallback: number): number => {
    const number = typeof value == 'number' ? Math.trunc(value) : NaN;

    return Number.isFinite(number) ? Math.min(max, Math.max(min, number)) : fallback;
};

export const normalizeNumbering = (raw: Partial<PageNumbering> | null | undefined): PageNumbering => {
    const from = whole(raw?.from, 1, MAX_PAGE, 1);
    const to = whole(raw?.to, 0, MAX_PAGE, 0);

    return {
        start: whole(raw?.start, 1, MAX_PAGE, 1),
        style: NUMBER_STYLES.some((entry) => entry.value == raw?.style) ? (raw?.style as PageNumberStyle) : 'decimal',
        from,
        to: to > 0 ? Math.max(to, from) : 0,
        sides: NUMBER_SIDES.some((entry) => entry.value == raw?.sides) ? (raw?.sides as PageNumberSides) : 'none',
    };
};

export const isDefaultNumbering = (numbering: PageNumbering | undefined): boolean =>
    !numbering || JSON.stringify(normalizeNumbering(numbering)) == JSON.stringify(DEFAULT_NUMBERING);

/** The number a page prints, or null where the numbering does not reach it. */
export const numberOnPage = (
    numbering: PageNumbering | undefined,
    pageIndex: number,
    pageCount: number
): number | null => {
    const { start, from, to } = numbering ?? DEFAULT_NUMBERING;
    const page = pageIndex + 1;
    const last = to > 0 ? Math.min(to, pageCount) : pageCount;

    return page < from || page > last ? null : start + (page - from);
};

const ROMAN: [number, string][] = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
];

const roman = (value: number): string => {
    if (value > 3999) return String(value);

    let rest = value;
    let out = '';

    for (const [size, letters] of ROMAN) {
        while (rest >= size) {
            out += letters;
            rest -= size;
        }
    }

    return out;
};

// Word's own run of letters: a to z, then aa to zz, then aaa.
const letters = (value: number): string =>
    String.fromCharCode(97 + ((value - 1) % 26)).repeat(Math.floor((value - 1) / 26) + 1);

export const formatNumber = (value: number, style: PageNumberStyle): string => {
    switch (style) {
        case 'lowerRoman':
            return roman(value);
        case 'upperRoman':
            return roman(value).toUpperCase();
        case 'lowerLetter':
            return letters(value);
        case 'upperLetter':
            return letters(value).toUpperCase();
        default:
            return String(value);
    }
};

/** Which side of the sheet prints the number: odd and even numbers sit opposite each other. */
export const sideOf = (sides: PageNumberSides, value: number): 'left' | 'right' =>
    (value % 2 == 1) == (sides == 'oddRight') ? 'right' : 'left';

export const hasPageField = (html: string): boolean => html.includes(PAGE_FIELD) || html.includes(PAGES_FIELD);

export const NUMBER_BLOCKS = 'p, div, li, h1, h2, h3, h4, h5, h6, td, th';

/** The text nodes holding a page field, and the block each sits in (null for bare text). */
export const fieldBlocks = (root: ParentNode, fields: readonly string[]): { node: Text; block: HTMLElement | null }[] => {
    const found: { node: Text; block: HTMLElement | null }[] = [];
    const walker = document.createTreeWalker(root as Node, NodeFilter.SHOW_TEXT);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (!fields.some((field) => node.textContent?.includes(field))) continue;

        found.push({ node: node as Text, block: node.parentElement?.closest<HTMLElement>(NUMBER_BLOCKS) ?? null });
    }

    return found;
};

const NO_BREAK_SPACE = String.fromCharCode(160);
const NUMBER_WORDS = new RegExp(`\\b(?:page|of)\\b|[\\s${NO_BREAK_SPACE}\\-\\u2013\\u2014|/()[\\]\\u00b7.:]`, 'gi');

/** A block that is nothing but a page number: its fields and the words and marks that dress them. */
export const isNumberOnly = (block: HTMLElement): boolean =>
    !block.querySelector('img, table') &&
    (block.textContent ?? '')
        .split(PAGE_FIELD)
        .join('')
        .split(PAGES_FIELD)
        .join('')
        .replace(NUMBER_WORDS, '') == '';

const stripped = new Map<string, string>();

/** The markup without its page number: a block that is only a number goes, in a mixed one the field does. */
const withoutFields = (html: string, fields: readonly string[]): string => {
    if (!fields.some((field) => html.includes(field))) return html;

    const key = `${fields.join()}|${html}`;
    const kept = stripped.get(key);
    if (kept !== undefined) return kept;

    const holder = document.createElement('template');
    holder.innerHTML = html;

    for (const { node, block } of fieldBlocks(holder.content, fields)) {
        if (block && isNumberOnly(block)) block.remove();
        else if (node.isConnected) node.textContent = fields.reduce((text, field) => text.split(field).join(''), node.textContent ?? '');
    }

    if (stripped.size > 200) stripped.clear();
    stripped.set(key, holder.innerHTML);

    return holder.innerHTML;
};

/** The markup with its page number taken out, and the words that dress it. */
export const withoutPageNumber = (html: string): string => withoutFields(html, [PAGE_FIELD]);

/** The markup with every page field taken out, the page count's too. */
export const withoutPageFields = (html: string): string => withoutFields(html, [PAGE_FIELD, PAGES_FIELD]);

const aligned = new Map<string, string>();

/** The blocks that hold the page number set to one side. A three-column line keeps its own layout. */
export const alignNumberBlocks = (html: string, side: 'left' | 'right'): string => {
    const key = `${side}|${html}`;
    const kept = aligned.get(key);
    if (kept !== undefined) return kept;

    const holder = document.createElement('template');
    holder.innerHTML = html;

    const walker = document.createTreeWalker(holder.content, NodeFilter.SHOW_TEXT);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (!node.textContent?.includes(PAGE_FIELD)) continue;

        const block = node.parentElement?.closest<HTMLElement>(NUMBER_BLOCKS);
        if (block && !block.querySelector('[data-kvmb-col]') && !block.closest('[data-kvmb-col]')) {
            block.style.textAlign = side;
        }
    }

    if (aligned.size > 200) aligned.clear();
    aligned.set(key, holder.innerHTML);

    return holder.innerHTML;
};

/** A header or footer as one page prints it, its number and its side settled. */
export const resolvePageFields = (
    html: string,
    numbering: PageNumbering | undefined,
    pageIndex: number,
    pageCount: number
): string => {
    const value = numberOnPage(numbering, pageIndex, pageCount);
    const total = String(pageCount);

    if (value === null) return withoutPageNumber(html).split(PAGES_FIELD).join(total);

    const { style, sides } = numbering ?? DEFAULT_NUMBERING;
    const placed = sides == 'none' || !html.includes(PAGE_FIELD) ? html : alignNumberBlocks(html, sideOf(sides, value));

    return placed.split(PAGE_FIELD).join(formatNumber(value, style)).split(PAGES_FIELD).join(total);
};

const NUMBERING_ATTR = 'data-kvmb-page-numbering';

export const serializeNumbering = (numbering: PageNumbering | undefined): Record<string, string> =>
    numbering && !isDefaultNumbering(numbering) ? { [NUMBERING_ATTR]: JSON.stringify(normalizeNumbering(numbering)) } : {};

export const parseNumbering = (source: Element | null): PageNumbering | undefined => {
    const raw = source?.getAttribute(NUMBERING_ATTR);
    if (!raw) return undefined;

    try {
        const numbering = normalizeNumbering(JSON.parse(raw) as Partial<PageNumbering>);

        return isDefaultNumbering(numbering) ? undefined : numbering;
    } catch {
        return undefined;
    }
};
