/*
 * Takes Word's own table of contents out of an import. Its rows are a cached
 * rendering carrying Word's page numbers, which this editor's pagination does
 * not share, so they go and the editor's own TOC entity takes their place.
 */

import { MARKER_ATTR } from '../../export/word/importFromWord';

import { HARD_BREAK_ATTR } from '../pagination/PaginationEngine';

import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** Where Word's contents page sat, so the editor's own TOC can replace it. */
export interface StrippedToc {
    /** Title of the heading that sat above the field, when it had one. */
    title: string;
    /** Top-level block index the contents sat before, resolved after layout. */
    blockIndex: number;
}

export interface StripTocResult {
    html: string;
    /** Null when the document carried no TOC field. */
    toc: StrippedToc | null;
    /** Number of imported lines the strip removed. */
    removed: number;
}

const collapse = (text: string): string => text.replace(/\s+/g, ' ').trim();

const keyOf = (text: string): string =>
    collapse(text)
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, ' ')
        .trim();

/** Matched by text, not style: these memos title it with direct formatting. */
const isTocHeading = (text: string): boolean => /^(table of )?contents$/i.test(collapse(text));

/** Visible text of a paragraph; `instrText` never reaches the rendered HTML. */
const sourceText = (paragraph: Element): string => {
    let text = '';

    const walk = (node: Element) => {
        for (const child of Array.from(node.children)) {
            if (child.localName == 'p' || child.localName == 'tbl') continue;
            if (child.localName == 'delText' || child.localName == 'instrText') continue;

            if (child.localName == 't') {
                text += child.textContent ?? '';
                continue;
            }

            walk(child);
        }
    };

    walk(paragraph);

    return text;
};

/** Body paragraphs in render order; mirrors the walk in `paginationRules`. */
const bodyParagraphs = (body: Element): Element[] => {
    const paragraphs: Element[] = [];

    const walk = (node: Element) => {
        for (const child of Array.from(node.children)) {
            if (child.localName == 'p') {
                paragraphs.push(child);
                walk(child);
                continue;
            }

            if (
                child.localName == 'tbl' ||
                child.localName == 'tr' ||
                child.localName == 'tc' ||
                child.localName == 'sdt' ||
                child.localName == 'sdtContent'
            ) {
                walk(child);
            }
        }
    };

    walk(body);

    return paragraphs;
};

/** The field instruction a run carries, upper-cased, or ''. */
const instructionName = (element: Element): string =>
    element.textContent?.trim().split(/\s+/)[0]?.toUpperCase() ?? '';

interface FieldRange {
    /** First and last source-paragraph index the field's rendering spans. */
    from: number;
    to: number;
}

/**
 * The paragraph range Word's TOC field covers. Depth is counted, not assumed:
 * every row holds its own PAGEREF field, so the TOC's `end` is the one at zero.
 */
const findTocField = (paragraphs: Element[]): FieldRange | null => {
    let depth = 0;
    let from = -1;
    // The instruction naming a field can arrive a run or two after its begin.
    let isToc = false;

    for (let index = 0; index < paragraphs.length; index++) {
        for (const run of Array.from(paragraphs[index].getElementsByTagNameNS(W_NS, '*'))) {
            if (run.localName == 'fldChar') {
                const type = run.getAttributeNS(W_NS, 'fldCharType');

                if (type == 'begin') {
                    depth += 1;
                    if (depth == 1) {
                        from = index;
                        isToc = false;
                    }
                    continue;
                }

                if (type == 'end') {
                    depth = Math.max(0, depth - 1);
                    if (depth == 0 && isToc) return { from, to: index };
                    continue;
                }

                continue;
            }

            if (run.localName == 'instrText' && depth == 1) {
                if (instructionName(run) == 'TOC') isToc = true;
            }
        }
    }

    return null;
};

/** A line that is nothing but a page number, as a typed contents list writes one. */
const isPageNumber = (text: string): boolean => /^\d{1,4}$/.test(text);

/** A row carrying its page number on the same line, over dot leaders or a tab. */
const isLeaderRow = (text: string): boolean => /[.…\t]\s*\d{1,4}$/.test(text);

/** Outline level, or null. A typed list ends at the first real heading. */
const outlineLevelOf = (paragraph: Element): number | null => {
    const pPr = paragraph.getElementsByTagNameNS(W_NS, 'pPr')[0] ?? null;

    const explicit = pPr
        ?.getElementsByTagNameNS(W_NS, 'outlineLvl')[0]
        ?.getAttributeNS(W_NS, 'val');

    if (explicit != null) return Number(explicit) + 1;

    const styleId = pPr?.getElementsByTagNameNS(W_NS, 'pStyle')[0]?.getAttributeNS(W_NS, 'val');
    const heading = /^Heading([1-9])$/i.exec(styleId ?? '');

    return heading ? Number(heading[1]) : null;
};

/** How far past the title a typed list is allowed to run before it is not one. */
const MAX_TYPED_ROWS = 60;

/**
 * A contents list typed by hand, with no field behind it. Word gives these no
 * markup, so they are recognised by shape: rows that carry page numbers, ending
 * at the first heading. Strict on purpose — text with no numbers is prose.
 */
const findTypedToc = (paragraphs: Element[]): FieldRange | null => {
    const start = paragraphs.findIndex((paragraph) => isTocHeading(sourceText(paragraph)));
    if (start < 0) return null;

    let end = start;
    let numbered = 0;
    let rows = 0;

    for (let index = start + 1; index < paragraphs.length && rows < MAX_TYPED_ROWS; index++) {
        const text = collapse(sourceText(paragraphs[index]));

        // The document proper begins here; what ran above was the list.
        if (outlineLevelOf(paragraphs[index]) != null) break;

        if (!text) {
            end = index;
            continue;
        }

        rows += 1;
        end = index;

        if (isPageNumber(text) || isLeaderRow(text)) numbered += 1;
    }

    // Mostly page numbers, or it is prose under a heading of that name.
    if (rows < 2 || numbered * 3 < rows) return null;

    // Back off blank lines at the tail, so the spacing above the heading stays.
    while (end > start && !collapse(sourceText(paragraphs[end]))) end -= 1;

    return { from: start, to: end };
};

const MAX_BLANKS_ABOVE = 4;

/** Widens upward over the title and its padding, so no heading is stranded. */
const withHeading = (
    paragraphs: Element[],
    range: FieldRange
): { range: FieldRange; title: string } => {
    let from = range.from;
    let title = '';
    let blanks = 0;

    for (let index = range.from - 1; index >= 0; index--) {
        const text = collapse(sourceText(paragraphs[index]));

        if (!text) {
            if (++blanks > MAX_BLANKS_ABOVE) break;
            continue;
        }

        if (isTocHeading(text)) {
            from = index;
            title = text;
        }

        break;
    }

    return { range: { from, to: range.to }, title };
};

/** Blocks the converter renders one-per-paragraph, as `paginationRules` reads them. */
const RENDERED_BLOCKS = 'p, h1, h2, h3, h4, h5, h6';

const renderedText = (element: Element): string => {
    let text = '';

    for (const node of Array.from(element.childNodes)) {
        if (node.nodeType == Node.TEXT_NODE) {
            text += node.textContent ?? '';
            continue;
        }

        if (node.nodeType != Node.ELEMENT_NODE) continue;
        if ((node as Element).hasAttribute(MARKER_ATTR)) continue;

        text += renderedText(node as Element);
    }

    return text;
};

const LOOK_AHEAD = 40;

/** Rendered index of a paragraph, searched forward from `cursor` by text key. */
const locate = (key: string, keys: string[], cursor: number): number => {
    if (!key) return -1;

    for (let probe = cursor; probe < keys.length && probe < cursor + LOOK_AHEAD; probe++) {
        if (keys[probe] == key) return probe;
    }

    return -1;
};

/** The body-level block an element sits in; a nested row leaves its wrapper. */
const topLevel = (element: Element, body: Element): Element => {
    let node: Element = element;

    while (node.parentElement && node.parentElement != body) node = node.parentElement;

    return node;
};

/**
 * Removes Word's contents page, reporting where it sat. Returns the HTML
 * untouched when there is none, or too little matched to trust the removal.
 */
/**
 * The `_Toc…` bookmarks a field's rows link to. docx-preview renders these as
 * real anchors, and they are the one part of a row it does not rewrite — its
 * text, numbering and page number are all remade on the way through.
 */
const tocAnchors = (paragraphs: Element[], range: FieldRange): Set<string> => {
    const anchors = new Set<string>();

    for (let index = range.from; index <= range.to; index++) {
        for (const link of Array.from(
            paragraphs[index].getElementsByTagNameNS(W_NS, 'hyperlink')
        )) {
            const anchor = link.getAttributeNS(W_NS, 'anchor');
            if (anchor) anchors.add(anchor);
        }
    }

    return anchors;
};

/** Rows found by their anchors; empty when the converter dropped the links. */
const rowsByAnchor = (body: HTMLElement, anchors: Set<string>): Set<Element> => {
    const rows = new Set<Element>();
    if (anchors.size == 0) return rows;

    for (const link of Array.from(body.querySelectorAll<HTMLAnchorElement>('a[href^="#"]'))) {
        const anchor = (link.getAttribute('href') ?? '').slice(1);
        if (!anchors.has(anchor)) continue;

        // The block, not the link: the page number and leader are its siblings.
        const row = link.closest(RENDERED_BLOCKS);
        if (row) rows.add(row);
    }

    return rows;
};

export const stripWordToc = (html: string, pkg: DocxPackage): StripTocResult => {
    const body = pkg.xml('word/document.xml')?.getElementsByTagNameNS(W_NS, 'body')[0];
    if (!body) return { html, toc: null, removed: 0 };

    const paragraphs = bodyParagraphs(body);

    // A real field first: it says where the contents end, where shape infers.
    const field = findTocField(paragraphs);
    const typed = field ? null : findTypedToc(paragraphs);
    if (!field && !typed) return { html, toc: null, removed: 0 };

    // A typed list starts at its own title; only a field reaches back for one.
    const { range, title } = field
        ? withHeading(paragraphs, field)
        : { range: typed!, title: collapse(sourceText(paragraphs[typed!.from])) };

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const rendered = Array.from(doc.body.querySelectorAll<HTMLElement>(RENDERED_BLOCKS));
    if (rendered.length == 0) return { html, toc: null, removed: 0 };

    const keys = rendered.map((element) => keyOf(renderedText(element)));

    // Anchors first: the converter rewrites a row's text but keeps its link,
    // so this matches where comparing text does not.
    const doomed = field
        ? rowsByAnchor(doc.body, tocAnchors(paragraphs, field))
        : new Set<Element>();

    if (doomed.size > 0) {
        // The title and padding carry no link, but are contiguous with the
        // rows, so they are taken by walking out from the matched span.
        const indices = Array.from(doomed).map((row) => rendered.indexOf(row as HTMLElement));
        let low = Math.min(...indices);
        let high = Math.max(...indices);

        // Rows between matches that the anchors missed belong to the run too.
        for (let index = low; index <= high; index++) doomed.add(rendered[index]);

        while (low > 0) {
            const above = rendered[low - 1];
            const text = collapse(renderedText(above));

            if (text && !isTocHeading(text)) break;

            doomed.add(above);
            low -= 1;
            if (text) break; // the title itself; nothing above it belongs
        }

        while (high + 1 < rendered.length && !collapse(renderedText(rendered[high + 1]))) {
            doomed.add(rendered[high + 1]);
            high += 1;
        }
    } else {
        // No links to go on. Anchored on the last keyed paragraph above the
        // range, so an identical line higher up cannot match first.
        let cursor = 0;
        for (let index = 0; index < range.from; index++) {
            const at = locate(keyOf(sourceText(paragraphs[index])), keys, cursor);
            if (at >= 0) cursor = at + 1;
        }

        let matched = 0;
        let keyed = 0;

        for (let index = range.from; index <= range.to; index++) {
            const key = keyOf(sourceText(paragraphs[index]));

            if (!key) {
                // A blank line renders as an empty block; take it when it is one.
                const next = rendered[cursor];
                if (next && !keys[cursor]) {
                    doomed.add(next);
                    cursor += 1;
                }
                continue;
            }

            keyed += 1;

            const at = locate(key, keys, cursor);
            if (at < 0) continue;

            doomed.add(rendered[at]);
            matched += 1;
            cursor = at + 1;
        }

        // Too little matched to trust: leave the import as it came.
        if (keyed > 0 && matched * 2 < keyed) return { html, toc: null, removed: 0 };
    }

    if (doomed.size == 0) return { html, toc: null, removed: 0 };

    const blocks = Array.from(doc.body.children);
    const first = Array.from(doomed)
        .map((element) => blocks.indexOf(topLevel(element, doc.body)))
        .filter((index) => index >= 0)
        .sort((a, b) => a - b)[0];

    for (const element of doomed) {
        const block = topLevel(element, doc.body);

        // The wrapper goes only when nothing in it survives.
        const survivors = Array.from(block.querySelectorAll(RENDERED_BLOCKS)).filter(
            (candidate) => !doomed.has(candidate)
        );

        if (block == element || survivors.length == 0) block.remove();
        else element.remove();
    }

    /*
     * What fenced Word's contents page goes too — its padding paragraphs and its
     * page breaks — or the TOC lands among the leftovers and spans three pages.
     * Swept outwards from the gap, stopping at the first block with content.
     */
    const isBlankBlock = (element: Element): boolean =>
        !element.hasAttribute(HARD_BREAK_ATTR) && !collapse(element.textContent ?? '');

    let at = Math.max(0, first ?? 0);
    let children = Array.from(doc.body.children);

    // Downwards first: the indices above `at` stay valid while this runs.
    while (at < children.length) {
        const next = children[at];

        if (!next || (!next.hasAttribute(HARD_BREAK_ATTR) && !isBlankBlock(next))) break;

        next.remove();
        children = Array.from(doc.body.children);
    }

    // Then upwards, moving the insertion point with each block taken.
    while (at > 0) {
        const previous = children[at - 1];

        if (!previous || (!previous.hasAttribute(HARD_BREAK_ATTR) && !isBlankBlock(previous))) break;

        previous.remove();
        at -= 1;
        children = Array.from(doc.body.children);
    }

    return {
        html: doc.body.innerHTML,
        toc: { title: title || 'Table of Contents', blockIndex: at },
        removed: doomed.size,
    };
};
