// The table of contents.


import { OUTLINE_ID_PATTERN } from '../import/paginationRules';
import { HARD_BREAK_ATTR } from '../pagination/PaginationEngine';

/** Entity type, as RoosterJS encodes it in the wrapper's class list. */
export const TOC_ENTITY_TYPE = 'KvmbToc';

export const TOC_SELECTOR = `[class*="_EType_${TOC_ENTITY_TYPE}"]`;

/** Marks a TOC that is still showing its message rather than real rows. */
export const TOC_PLACEHOLDER_ATTR = 'data-toc-placeholder';

export const DEFAULT_TOC_TITLE = 'Table of Contents';

/** The contents page's look, as Word's gallery offers several. */
export type TocStyleId = 'formal' | 'word' | 'classic' | 'plain' | 'modern';

export const TOC_STYLE_ATTR = 'data-toc-style';

export const DEFAULT_TOC_STYLE: TocStyleId = 'formal';

export const TOC_STYLES: { id: TocStyleId; label: string; description: string }[] = [
    {
        id: 'formal',
        label: 'Formal',
        description: 'Orange serif heading, entries on a grey panel with a number column.',
    },
    {
        id: 'word',
        label: 'Word',
        description: 'As the Word export prints it: every level on one left edge, number beside the title.',
    },
    {
        id: 'classic',
        label: 'Classic',
        description: 'Word’s automatic table: blue heading, dotted leaders, indented levels.',
    },
    {
        id: 'plain',
        label: 'Plain',
        description: 'Black text only — a bold heading and dotted leaders.',
    },
    {
        id: 'modern',
        label: 'Modern',
        description: 'Accent heading over a rule, bold chapters, no leader dots.',
    },
];

const isTocStyle = (value: string | null | undefined): value is TocStyleId =>
    TOC_STYLES.some((style) => style.id == value);

/** What the placed page says until an export fills it in. */
const PLACEHOLDER_HINT =
    'Table of Contents will be filled automatically during file export.';

/** Prefix for the ids the TOC assigns to the headings it points at. */
const TARGET_ID_PREFIX = 'kvmb-toc-h';

/** Heading tags always offered, alongside outline list items. */
const HEADING_TAGS = 'h1, h2, h3, h4, h5, h6';

/** A heading the TOC could list. */
export interface TocCandidate {
    id: string;
    text: string;
    marker: string;
    level: number;
    order: number;
}

/** One row of a TOC, and whether the author wants it listed. */
export interface TocEntry extends TocCandidate {
    included: boolean;
}

/** Where the author put the contents page, what it is titled and how it looks. */
export interface TocPlacement {
    title: string;
    style?: TocStyleId;
    page: number;
}

const escapeHtml = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

/** The element an id can be pinned to. */
const idCarrier = (item: HTMLElement): HTMLElement =>
    item.tagName == 'LI' ? (item.querySelector<HTMLElement>(':scope > p') ?? item) : item;

const visibleText = (el: HTMLElement): string => (el.textContent ?? '').replace(/\s+/g, ' ').trim();

const isInsideToc = (element: Element): boolean => !!element.closest(TOC_SELECTOR);

/** Text belonging to a contents page the document already carried. */
const isTocOwnHeading = (text: string): boolean =>
    /^(table of )?contents$/i.test(text) || /\.{4,}\s*\d+$/.test(text);

/** Outline level of a heading, or null when the element is not one. */
const outlineLevelOf = (element: HTMLElement): number | null => {
    const fromId = OUTLINE_ID_PATTERN.exec(element.id);
    if (fromId) return Number(fromId[1]);

    const heading = /^H([1-6])$/.exec(element.tagName);
    return heading ? Number(heading[1]) : null;
};

/** Every element the TOC could point at, in document order — the single source of that order. */
const candidateElements = (root: HTMLElement): HTMLElement[] =>
    Array.from(root.querySelectorAll<HTMLElement>(`${HEADING_TAGS}, p[id^="kvmb-h"]`))
        .filter(
            (element) =>
                !isInsideToc(element) &&
                outlineLevelOf(element) != null &&
                !!visibleText(element) &&
                !isTocOwnHeading(visibleText(element))
        )
        .sort((a, b) =>
            a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1
        );

/** Every heading the document offers, in document order. */
export const discoverHeadings = (root: HTMLElement): TocCandidate[] =>
    candidateElements(root).map((element, order) => ({
        id: idCarrier(element).id || '',
        text: visibleText(element),
        marker: markerOf(element),
        level: outlineLevelOf(element) ?? 1,
        order,
    }));

/** The number the document prints beside a heading, when it has one. */
const markerOf = (element: HTMLElement): string => {
    const item = element.closest('li');
    const raw = (item?.style.listStyleType ?? '').trim();
    const literal = /^["'](.*)["']$/.exec(raw);

    return literal ? literal[1].trim() : '';
};

/** Gives every listed heading an id, returning it per candidate order. */
export const assignTargetIds = (root: HTMLElement, entries: TocEntry[]): Map<number, string> => {
    const byOrder = new Map<number, string>();
    const candidates = candidateElements(root);

    entries.forEach((entry) => {
        const element = candidates[entry.order];
        if (!element) return;

        const carrier = idCarrier(element);
        if (!carrier.id) carrier.id = `${TARGET_ID_PREFIX}-${entry.order}`;

        byOrder.set(entry.order, carrier.id);
    });

    return byOrder;
};

// The number sits outside the link in its own column, so titles align however wide the numbers get.
const rowHtml = (entry: TocEntry, id: string, page: number): string =>
    `<p class="kvmb-ae-toc-row" data-toc-order="${entry.order}" data-toc-depth="${entry.level}">` +
    `<span class="kvmb-ae-toc-marker">${escapeHtml(entry.marker)}</span>` +
    `<a class="toc-link" href="#${escapeHtml(id)}" data-toc-level="${entry.level}">` +
    `<span class="toc-title">${escapeHtml(entry.text)}</span></a>` +
    '<span class="toc-filler"></span>' +
    `<span class="toc-pageNo">${page > 0 ? page : ''}</span></p>`;

const titleHtml = (title: string): string =>
    `<p class="kvmb-ae-toc-title">${escapeHtml(title)}</p>`;

/** The placed but unfilled TOC, as an entity wrapper RoosterJS keeps intact. */
export const buildTocPlaceholderHtml = (
    title: string,
    style: TocStyleId = DEFAULT_TOC_STYLE
): string =>
    `<div class="_Entity _EType_${TOC_ENTITY_TYPE} _EId_${TOC_ENTITY_TYPE}0 _EReadonly_1" ` +
    `${TOC_PLACEHOLDER_ATTR}="1" ${TOC_STYLE_ATTR}="${style}" contenteditable="false">` +
    `${titleHtml(title)}<p class="kvmb-ae-toc-hint">${PLACEHOLDER_HINT}</p></div>`;

/** A filled contents page with placeholder rows, for the dialog's style previews. */
export const buildTocSampleHtml = (style: TocStyleId, title: string): string => {
    const rows: [string, string, number, number][] = [
        ['1.', 'Heading 1', 1, 1],
        ['1.1', 'Sub heading 1.1', 2, 1],
        ['1.2', 'Sub heading 1.2', 2, 2],
        ['2.', 'Heading 2', 1, 3],
        ['2.1', 'Sub heading 2.1', 2, 4],
    ];

    return (
        `<div class="_EType_${TOC_ENTITY_TYPE}" ${TOC_STYLE_ATTR}="${style}">${titleHtml(title)}` +
        rows
            .map(([marker, text, level, page], order) =>
                rowHtml({ id: '', text, marker, level, order, included: true }, '', page)
            )
            .join('') +
        '</div>'
    );
};

/** Writes the rows into the placed contents page and hands back the undo. */
export const fillToc = (
    root: HTMLElement,
    entries: TocEntry[],
    ids: Map<number, string>,
    pageOf: (id: string) => number
): (() => void) | null => {
    const toc = findToc(root);
    if (!toc) return null;

    const before = toc.innerHTML;
    const wasPlaceholder = toc.hasAttribute(TOC_PLACEHOLDER_ATTR);
    const rows = entries
        .filter((entry) => entry.included)
        .map((entry) => {
            const id = ids.get(entry.order);
            return id ? rowHtml(entry, id, pageOf(id)) : '';
        })
        .join('');

    toc.removeAttribute(TOC_PLACEHOLDER_ATTR);
    toc.innerHTML = titleHtml(readTocTitle(root)) + rows;

    return () => {
        const current = findToc(root);
        if (!current) return;

        current.innerHTML = before;
        if (wasPlaceholder) current.setAttribute(TOC_PLACEHOLDER_ATTR, '1');
    };
};

/** A hard page break, so the TOC always begins and ends a page of its own. */
export const tocPageBreakHtml = (): string =>
    `<div class="kvmb-ae-hard-break" ${HARD_BREAK_ATTR}="page" contenteditable="false" ` +
    'style="break-before:page;page-break-before:always"></div>';

/** The TOC already in the document, if there is one. */
export const findToc = (root: HTMLElement): HTMLElement | null =>
    root.querySelector<HTMLElement>(TOC_SELECTOR);

/** The style of the TOC already in the document, so reopening the dialog shows it. */
export const readTocStyle = (root: HTMLElement): TocStyleId => {
    const value = findToc(root)?.getAttribute(TOC_STYLE_ATTR);

    return isTocStyle(value) ? value : DEFAULT_TOC_STYLE;
};

/** The title of the TOC already in the document, so reopening the dialog shows it. */
export const readTocTitle = (root: HTMLElement): string => {
    const title = findToc(root)?.querySelector<HTMLElement>('.kvmb-ae-toc-title');

    return (title && visibleText(title)) || DEFAULT_TOC_TITLE;
};

/**
 * Rewrites the page number on every row, in place and only the numbers: this runs after every
 * repagination, and rebuilding the block would push it through the content model, moving the caret
 * and dirtying the document.
 */
export const refreshTocPages = (root: HTMLElement, pageOf: (id: string) => number): boolean => {
    const toc = findToc(root);
    if (!toc) return false;

    let changed = false;

    for (const row of Array.from(toc.querySelectorAll<HTMLElement>('.kvmb-ae-toc-row'))) {
        const href = row.querySelector('a.toc-link')?.getAttribute('href') ?? '';
        const cell = row.querySelector<HTMLElement>('.toc-pageNo');
        if (!href.startsWith('#') || !cell) continue;

        const page = pageOf(href.slice(1));
        const text = page > 0 ? String(page) : '';

        if (cell.textContent != text) {
            cell.textContent = text;
            changed = true;
        }
    }

    return changed;
};

const isTocEntityBlock = (block: { blockType: string }): boolean => {
    if (block.blockType != 'Entity') return false;

    const wrapper = (block as { wrapper?: HTMLElement }).wrapper;
    return !!wrapper && wrapper.className.includes(`_EType_${TOC_ENTITY_TYPE}`);
};

const isHardBreakBlock = (block: { blockType: string }): boolean => {
    if (block.blockType != 'Entity') return false;

    const wrapper = (block as { wrapper?: HTMLElement }).wrapper;
    return !!wrapper && wrapper.getAttribute(HARD_BREAK_ATTR) == 'page';
};

/** The shape this needs from a block group, no more. */
interface TocBlockGroup {
    blocks: { blockType: string }[];
}

/**
 * Takes the TOC out of the model with the page breaks that fenced it — both, or its blank page is
 * left behind.
 */
export const removeTocFromModel = (group: TocBlockGroup): boolean => {
    let removed = false;

    for (let index = group.blocks.length - 1; index >= 0; index -= 1) {
        const block = group.blocks[index];

        if (isTocEntityBlock(block)) {
            let from = index;
            let to = index;

            if (isHardBreakBlock(group.blocks[to + 1] ?? { blockType: '' })) to += 1;
            if (from > 0 && isHardBreakBlock(group.blocks[from - 1] ?? { blockType: '' })) from -= 1;

            group.blocks.splice(from, to - from + 1);
            index = from;
            removed = true;
            continue;
        }

        const nested = block as unknown as Partial<TocBlockGroup>;
        if (Array.isArray(nested.blocks)) {
            if (removeTocFromModel(nested as TocBlockGroup)) removed = true;
        }
    }

    return removed;
};
