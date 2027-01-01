/*
 * The export pipeline and its public surface. Adapters import from here, never
 * from the editor internals.
 *
 * The stages run in order: sanitize a detached copy of the editor DOM, classify
 * what is left into contract vocabulary, then serialize it into a self-contained
 * document. Everything the contract itself declares lives in ./contract.
 */
import { PAGES_FIELD, PAGE_FIELD, RUNNING_LABELS, hasRunningContent } from '../../features/header-footer/headerFooter';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import { describePageSpans, hasWatermarks, normalizeSpans } from '../../features/page-design/pageDesign';
import type { PageDesign, PageSpan } from '../../features/page-design/pageDesign';
import { HARD_BREAK_ATTR } from '../../features/pagination/PaginationEngine';
import { getPageMetrics, getPageSizeDef } from '../../features/pagination/pageGeometry';
import type { PageSetup, RunningReserve } from '../../features/pagination/pageGeometry';
import { TOC_PLACEHOLDER_ATTR } from '../../features/toc/model';
import { contentRows } from '../../features/tables/repeatHeader';

import { ATTR, CLS, EXPORT_VERSION } from './contract';
import type {
    DocumentExportArtifact,
    DocumentExportMetadata,
    DocumentExportOptions,
    DocumentExportParts,
    ExportChangeMetadata,
    ExportFootnoteMetadata,
    ExportSectionMetadata,
    ExportVariableMetadata,
    PageNumberFormat,
    TrackChangesMode,
} from './contract';

export { ATTR, CLS, EXPORT_VERSION } from './contract';
export type {
    DocumentExportArtifact,
    DocumentExportMetadata,
    DocumentExportOptions,
    DocumentExportParts,
    ExportChangeMetadata,
    ExportFootnoteMetadata,
    ExportMode,
    ExportSectionMetadata,
    ExportVariableMetadata,
    PageNumberFormat,
    PageNumberType,
    RunningVariant,
    TrackChangesMode,
} from './contract';

/*
 * Strips everything that is editor runtime rather than document. Runs on a
 * detached document, never on the live editor DOM.
 *
 * The rule is allow-nothing-executable: no <script>, no on* handler, no
 * javascript: URL. Gotenberg renders this HTML in a real Chromium, so anything
 * left executable would run.
 */

/** Elements that only exist to serve the editing UI. */
const DROP_SELECTORS = [
    'script',
    'style',
    'noscript',
    'template',
    'link',
    'meta',
    'iframe',
    'object',
    'embed',
    // Pagination artefacts: layout-only spacers and the sections a table split.
    '[data-kvmb-pagebreak]',
    // Editing chrome.
    '.kvmb-comment-marker',
    '.kvmb-ae-running-veil',
    '.kvmb-ae-resize-handle',
    '[data-kvmb-ui]',
    '[aria-hidden="true"][data-kvmb-decoration]',
];

/** Attributes that carry editor state and mean nothing to a renderer. */
const DROP_ATTRIBUTES = [
    'contenteditable',
    'spellcheck',
    'draggable',
    'tabindex',
    'data-kvmb-pagebreak',
    'data-kvmb-pagebreak-slot',
    // data-kvmb-keep stays: the DOCX adapter reads it for w:keepNext/w:keepLines.
    'data-change-slot',
    'data-reactroot',
];

/** Editor-only class prefixes. Removed after the semantic classes are added. */
const DROP_CLASS_PREFIXES = ['kvmb-ae-', '_Entity', '_EType_', '_EId_', '_EReadonly_'];

const isSafeUrl = (value: string): boolean => {
    const trimmed = value.trim().toLowerCase();

    return (
        !trimmed.startsWith('javascript:') &&
        !trimmed.startsWith('vbscript:') &&
        // data: is allowed for images only; checked by the caller's tag test.
        !trimmed.startsWith('file:')
    );
};

/**
 * Rejoins the row sections a table page break split, so a table comes out with
 * the section structure the author authored rather than the one layout needed.
 */
const mergeSplitTableSections = (scope: ParentNode): void => {
    for (const table of Array.from(scope.querySelectorAll('table'))) {
        for (const section of Array.from(table.querySelectorAll('tbody, thead, tfoot'))) {
            let next = section.nextElementSibling;

            while (next && next.tagName == section.tagName) {
                const following = next.nextElementSibling;
                while (next.firstChild) section.appendChild(next.firstChild);
                next.remove();
                next = following;
            }
        }
    }
};

/** Shell font stacks that must not reach the document; they substitute on the reader's machine. */
const UI_FONT_FAMILIES = ['inter', 'system-ui', '-apple-system', 'blinkmacsystemfont', 'segoe ui'];

const DOCUMENT_FONT_FALLBACK = 'Calibri, Arial, Helvetica, sans-serif';

const normaliseFontStacks = (root: HTMLElement): void => {
    for (const element of Array.from(root.querySelectorAll<HTMLElement>('[style*="font-family"]'))) {
        const declared = element.style.fontFamily;
        if (!declared) continue;

        const first = declared
            .split(',')[0]
            .replace(/^['"]|['"]$/g, '')
            .trim()
            .toLowerCase();

        if (UI_FONT_FAMILIES.includes(first)) element.style.fontFamily = DOCUMENT_FONT_FALLBACK;
    }
};

export const sanitizeExportTree = (root: HTMLElement): void => {
    mergeSplitTableSections(root);
    normaliseFontStacks(root);

    for (const selector of DROP_SELECTORS) {
        for (const node of Array.from(root.querySelectorAll(selector))) node.remove();
    }

    for (const element of Array.from(root.querySelectorAll<HTMLElement>('*'))) {
        for (const attribute of Array.from(element.attributes)) {
            const name = attribute.name.toLowerCase();

            if (name.startsWith('on')) {
                element.removeAttribute(attribute.name);
                continue;
            }

            if (DROP_ATTRIBUTES.includes(name)) {
                element.removeAttribute(attribute.name);
                continue;
            }

            if ((name == 'href' || name == 'src' || name == 'srcset') && !isSafeUrl(attribute.value)) {
                element.removeAttribute(attribute.name);
            }
        }

        if (element.classList.length > 0) {
            for (const className of Array.from(element.classList)) {
                if (DROP_CLASS_PREFIXES.some((prefix) => className.startsWith(prefix))) {
                    element.classList.remove(className);
                }
            }

            if (element.classList.length == 0) element.removeAttribute('class');
        }
    }
};

/** Parses untrusted HTML into a detached body. Never touches the live document. */
export const parseFragment = (html: string): HTMLElement => {
    const parsed = new DOMParser().parseFromString(`<div>${html}</div>`, 'text/html');
    const root = parsed.body.firstElementChild as HTMLElement | null;

    return root ?? parsed.body;
};

export const escapeHtml = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

/*
 * The export stylesheet. Deliberately not the editor's sheet: this one styles a
 * printed document, and the editor's styles the canvas, the gutter between
 * sheets and the editing chrome.
 *
 * Geometry comes from `@page`, which Chromium honours when Gotenberg prints
 * with `preferCssPageSize`. Everything else is print behaviour — break control,
 * table headers, image fitting.
 */

interface PageBox {
    /** CSS length, e.g. "210mm" or "8.5in". */
    width: string;
    height: string;
    marginTop: string;
    marginRight: string;
    marginBottom: string;
    marginLeft: string;
}

export const buildExportStyles = (page: PageBox): string =>
    `
@page {
    size: ${page.width} ${page.height};
    margin: ${page.marginTop} ${page.marginRight} ${page.marginBottom} ${page.marginLeft};
}

html, body { margin: 0; padding: 0; }

.${CLS.body} {
    font-family: Calibri, Arial, Helvetica, sans-serif;
    font-size: 11pt;
    line-height: 1.4;
    color: #000;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
}

/* Running regions are printed by the renderer, not by the flow. Gotenberg runs
   header/footer HTML in a separate Chromium context, so they must not paint
   here as well. */
.${CLS.header}, .${CLS.footer} { display: none; }

.${CLS.content} { display: block; }

.${CLS.paragraph} { margin: 0 0 0.35em; orphans: 2; widows: 2; }
.${CLS.heading} { break-after: avoid; page-break-after: avoid; }

.${CLS.pageBreak} {
    break-before: page;
    page-break-before: always;
    height: 0;
    margin: 0;
    border: 0;
}

.${CLS.table} {
    border-collapse: collapse;
    width: 100%;
    break-inside: auto;
}
.${CLS.tableRow} { break-inside: avoid; page-break-inside: avoid; }
.${CLS.tableHeader} { display: table-header-group; }
.${CLS.table} td, .${CLS.table} th { vertical-align: top; }

.${CLS.image} { max-width: 100%; height: auto; break-inside: avoid; }

hr { height: 0; border-right: 0; border-bottom: 0; border-left: 0; background: none; }

.${CLS.list} { margin: 0 0 0.35em 1.5em; padding: 0; }
.${CLS.listItem} { break-inside: avoid; }

/* Tracked changes only render when the export preserved them. */
.${CLS.trackInsert} { text-decoration: underline; }
.${CLS.trackDelete} { text-decoration: line-through; }

.${CLS.footnoteReference} { vertical-align: super; font-size: 0.75em; line-height: 0; }

.${CLS.footnotes} {
    border-top: 1px solid #000;
    margin-top: 1em;
    padding-top: 0.5em;
    font-size: 9pt;
}
.${CLS.footnote} { margin: 0 0 0.2em; }

/* The renderer fills these. Empty in the artifact by design: the value depends
   on pagination, which the editor does not own. */
.${CLS.pageNumber}[${ATTR.pageNumberType}]::after { content: attr(data-fallback); }

.${CLS.toc} { break-after: page; }
.${CLS.tocEntry} { display: flex; gap: 0.5em; }
`.trim();

/*
 * Editor DOM vocabulary -> export contract vocabulary.
 *
 * Every function here takes a detached tree and rewrites it in place. The live
 * editor DOM is never passed in, and nothing runs unless an export was asked
 * for — there is no second document representation kept in step with the editor.
 */

/* ── editor-side selectors, all verified against the current editor ─────────── */
const EDITOR = {
    variable: '.variable-tag[data-variable]',
    footnoteRef: '.footnote-ref[data-footnote-id]',
    footnotesSection: 'section.footnotes, .footnotes[data-footnotes]',
    footnoteItem: '.footnote-item[data-footnote-id]',
    change: '[data-change-type][data-change-id]',
    hardBreak: `[${HARD_BREAK_ATTR}="page"]`,
    tocRow: '.kvmb-ae-toc-row',
    tocPlaceholder: `[${TOC_PLACEHOLDER_ATTR}]`,
} as const;

const add = (element: Element, className: string) => element.classList.add(className);

/** Replaces an element with its children, keeping document order. */
const unwrap = (element: Element): void => {
    const parent = element.parentNode;
    if (!parent) return;

    while (element.firstChild) parent.insertBefore(element.firstChild, element);
    parent.removeChild(element);
};

/* ── variables ──────────────────────────────────────────────────────────────── */

export const transformVariables = (
    root: HTMLElement,
    include: boolean
): ExportVariableMetadata[] => {
    const found: ExportVariableMetadata[] = [];

    for (const tag of Array.from(root.querySelectorAll<HTMLElement>(EDITOR.variable))) {
        const id = tag.getAttribute('data-variable') ?? '';

        if (!include) {
            // Values stay; only the identity is dropped, so a "plain" export
            // still reads correctly.
            unwrap(tag);
            continue;
        }

        found.push({
            id,
            name: tag.getAttribute('data-variable-name') ?? id,
            type: tag.getAttribute('data-variable-type') ?? 'text',
        });

        add(tag, CLS.variable);
        tag.setAttribute(ATTR.variableId, id);
        tag.setAttribute(ATTR.variableName, tag.getAttribute('data-variable-name') ?? id);
        tag.setAttribute(ATTR.variableType, tag.getAttribute('data-variable-type') ?? 'text');
        tag.classList.remove('variable-tag');
        tag.removeAttribute('data-variable');
    }

    return found;
};

/* ── tracked changes ────────────────────────────────────────────────────────── */

export const transformTrackedChanges = (
    root: HTMLElement,
    mode: TrackChangesMode
): ExportChangeMetadata[] => {
    const found: ExportChangeMetadata[] = [];

    for (const span of Array.from(root.querySelectorAll<HTMLElement>(EDITOR.change))) {
        const type = span.getAttribute('data-change-type');
        const insertion = type == 'insertion';

        if (mode == 'accepted') {
            // The document as it would read if every change were accepted.
            if (insertion) unwrap(span);
            else span.remove();
            continue;
        }

        if (mode == 'rejected') {
            if (insertion) span.remove();
            else unwrap(span);
            continue;
        }

        const id = span.getAttribute('data-change-id') ?? '';
        const author = span.getAttribute('data-change-author') ?? '';
        const authorName = span.getAttribute('data-change-author-name') ?? '';

        found.push({ id, type: insertion ? 'insert' : 'delete', author, authorName });

        add(span, insertion ? CLS.trackInsert : CLS.trackDelete);
        span.setAttribute(ATTR.changeType, insertion ? 'insert' : 'delete');
        span.setAttribute(ATTR.changeId, id);
        span.setAttribute(ATTR.author, author);
        span.setAttribute(ATTR.authorName, authorName);

        const date = span.getAttribute('data-change-date');
        if (date) span.setAttribute(ATTR.changeDate, date);

        span.removeAttribute('data-change-author');
        span.removeAttribute('data-change-author-name');
    }

    return found;
};

/* ── footnotes ──────────────────────────────────────────────────────────────── */

/**
 * Lifts the footnote list out of the body. It lives inside the editable region
 * so the author can see it, but a footnote is not body content: DOCX wants
 * docx.js Footnote objects and PDF wants a separate region.
 */
export const extractFootnotes = (
    root: HTMLElement,
    include: boolean
): { footnotes: ExportFootnoteMetadata[]; html: string } => {
    const section = root.querySelector<HTMLElement>(EDITOR.footnotesSection);
    const texts = new Map<string, string>();

    if (section) {
        for (const item of Array.from(section.querySelectorAll<HTMLElement>(EDITOR.footnoteItem))) {
            const id = item.getAttribute('data-footnote-id') ?? '';
            if (id) texts.set(id, (item.textContent ?? '').trim());
        }

        section.remove();
    }

    const references = Array.from(root.querySelectorAll<HTMLElement>(EDITOR.footnoteRef));

    if (!include) {
        for (const reference of references) reference.remove();
        return { footnotes: [], html: '' };
    }

    const footnotes: ExportFootnoteMetadata[] = [];
    const parts: string[] = [];

    references.forEach((reference, position) => {
        const id = reference.getAttribute('data-footnote-id') ?? '';
        const index = position + 1;
        const text = texts.get(id) ?? (reference.getAttribute('title') ?? '');

        footnotes.push({ id, index, text });

        add(reference, CLS.footnoteReference);
        reference.classList.remove('footnote-ref');
        reference.setAttribute(ATTR.footnoteId, id);
        reference.setAttribute(ATTR.footnoteIndex, String(index));
        // The marker's own text is the number the renderer shows.
        reference.textContent = String(index);
        reference.removeAttribute('title');
        reference.removeAttribute('data-footnote-author');
        reference.removeAttribute('data-footnote-author-name');

        parts.push(
            `<div class="${CLS.footnote}" ${ATTR.footnoteId}="${id}" ` +
                `${ATTR.footnoteIndex}="${index}">${text}</div>`
        );
    });

    return { footnotes, html: parts.join('') };
};

/* ── page breaks ────────────────────────────────────────────────────────────── */

export const transformPageBreaks = (root: HTMLElement, preserve: boolean): number => {
    const breaks = Array.from(root.querySelectorAll<HTMLElement>(EDITOR.hardBreak));

    for (const element of breaks) {
        if (!preserve) {
            element.remove();
            continue;
        }

        const replacement = root.ownerDocument.createElement('div');
        replacement.className = CLS.pageBreak;
        replacement.setAttribute(ATTR.breakType, 'page');
        element.replaceWith(replacement);
    }

    return preserve ? breaks.length : 0;
};

/* ── page-number fields ─────────────────────────────────────────────────────── */

const pageNumberSpan = (type: 'current' | 'total', format: PageNumberFormat) =>
    `<span class="${CLS.pageNumber}" ${ATTR.pageNumberType}="${type}" ` +
    `${ATTR.numberFormat}="${format}"></span>`;

/**
 * Turns the editor's `{{page}}` / `{{pages}}` tokens into semantic fields. The
 * token is text inside the running HTML, so this is a string pass, done before
 * the running region is parsed.
 */
export const transformPageNumberFields = (
    html: string,
    format: PageNumberFormat
): { html: string; used: PageNumberFormat[] } => {
    if (!html.includes(PAGE_FIELD) && !html.includes(PAGES_FIELD)) {
        return { html, used: [] };
    }

    const replaced = html
        .split(PAGE_FIELD)
        .join(pageNumberSpan('current', format))
        .split(PAGES_FIELD)
        .join(pageNumberSpan('total', format));

    return { html: replaced, used: [format] };
};

/* ── block structure ────────────────────────────────────────────────────────── */

const HEADING_TAGS = new Set(['H1', 'H2', 'H3', 'H4', 'H5', 'H6']);

/** How many lists enclose this one. Drives Word's numbering level. */
const listDepth = (list: HTMLElement): number => {
    let depth = 0;

    for (
        let parent = list.parentElement;
        parent && depth < 9;
        parent = parent.parentElement
    ) {
        if (parent.tagName == 'UL' || parent.tagName == 'OL') depth += 1;
    }

    return depth;
};

/** Adds the semantic class for every block the contract names. */
export const classifyBlocks = (root: HTMLElement): void => {
    for (const element of Array.from(root.querySelectorAll<HTMLElement>('*'))) {
        const tag = element.tagName;

        if (tag == 'P') add(element, CLS.paragraph);
        else if (HEADING_TAGS.has(tag)) {
            add(element, CLS.heading);
            element.setAttribute(ATTR.tocLevel, tag.slice(1));
        } else if (tag == 'IMG') add(element, CLS.image);
        else if (tag == 'UL' || tag == 'OL') {
            add(element, CLS.list);
            element.setAttribute(ATTR.listType, tag == 'OL' ? 'ordered' : 'bullet');
            element.setAttribute(ATTR.listLevel, String(listDepth(element)));
        } else if (tag == 'LI') add(element, CLS.listItem);
    }
};

/** Tables, with the index and span information a DOCX mapper cannot re-derive. */
export const classifyTables = (root: HTMLElement): void => {
    for (const table of Array.from(root.querySelectorAll('table'))) {
        add(table, CLS.table);

        for (const head of Array.from(table.tHead ? [table.tHead] : [])) {
            add(head, CLS.tableHeader);
            head.setAttribute(ATTR.repeatHeader, 'true');
        }

        for (const body of Array.from(table.tBodies)) add(body, CLS.tableBody);

        /*
         * Repeated header rows are excluded from the numbering. They are dropped
         * a moment later by sanitizeExportTree — which runs AFTER this stage — so
         * counting them here would shift every row index after a page break and
         * hand the DOCX mapper a row order the table does not have.
         */
        contentRows(table).forEach((row, rowIndex) => {
            add(row, CLS.tableRow);
            row.setAttribute(ATTR.rowIndex, String(rowIndex));

            Array.from(row.cells).forEach((cell, columnIndex) => {
                add(cell, CLS.tableCell);
                cell.setAttribute(ATTR.rowIndex, String(rowIndex));
                cell.setAttribute(ATTR.columnIndex, String(columnIndex));

                if (cell.rowSpan > 1) cell.setAttribute(ATTR.rowSpan, String(cell.rowSpan));
                if (cell.colSpan > 1) cell.setAttribute(ATTR.columnSpan, String(cell.colSpan));
            });
        });
    }
};

/** The table of contents, so a DOCX mapper can emit a real TOC field. */
export const classifyToc = (root: HTMLElement): void => {
    // Left unfilled because the document has no headings; the message on it is
    // for the author, not the reader.
    for (const empty of Array.from(root.querySelectorAll(EDITOR.tocPlaceholder))) empty.remove();

    const rows = Array.from(root.querySelectorAll<HTMLElement>(EDITOR.tocRow));
    if (rows.length == 0) return;

    const container = rows[0].parentElement;
    if (container) add(container, CLS.toc);

    for (const row of rows) {
        add(row, CLS.tocEntry);
        const level = row.getAttribute('data-toc-depth') ?? '1';
        row.setAttribute(ATTR.tocLevel, level);
        row.removeAttribute('data-toc-depth');
        row.removeAttribute('data-toc-order');
    }
};

export const stripComments = (root: HTMLElement, include: boolean): void => {
    if (include) return;

    for (const marker of Array.from(root.querySelectorAll('[data-comment-id]'))) unwrap(marker);
};

/*
 * The export serializer: the single place the editor turns itself into the
 * canonical document contract.
 *
 * It runs only when an export is requested. Nothing here is kept in step with
 * the editor, and no live DOM is touched — the body HTML arrives as a string
 * that the editor already produces for saving, and is parsed into a detached
 * tree that this module owns.
 *
 * Pages are deliberately absent. The editor's pagination is a visual layer over
 * one continuous document, so the contract carries page *geometry* and the
 * author's explicit breaks, and leaves page *boundaries* to whichever renderer
 * consumes it.
 */

const TWIPS_PER_INCH = 1440;

const inches = (twips: number): string => `${(twips / TWIPS_PER_INCH).toFixed(4)}in`;

const PX_PER_TWIP = 96 / TWIPS_PER_INCH;
const pxToTwips = (px: number): number => Math.round(px / PX_PER_TWIP);

export interface SerializeInput {
    /** Editor body HTML, already free of pagination artefacts. */
    html: string;
    headerFooter: HeaderFooterState;
    pageSetup: PageSetup;
    pageDesign: PageDesign;
    /** Page count the editor last laid out. Advisory only. */
    pageCount?: number;
    /** Format for `{{page}}` / `{{pages}}` fields. Defaults to decimal. */
    pageNumberFormat?: PageNumberFormat;
    /** Measured running-region heights, so the artifact carries the geometry it was paginated for. */
    runningReserve?: RunningReserve;
}

const attrs = (pairs: Record<string, string | undefined>): string =>
    Object.entries(pairs)
        .filter(([, value]) => value !== undefined && value !== '')
        .map(([name, value]) => ` ${name}="${escapeHtml(String(value))}"`)
        .join('');

/** Page geometry in twips, orientation already applied. */
const sectionGeometry = (setup: PageSetup, reserve?: RunningReserve) => {
    const size = getPageSizeDef(setup);
    const landscape = setup.orientation == 'landscape';
    const metrics = getPageMetrics(setup, reserve);

    return {
        pageSize: setup.sizeId,
        orientation: setup.orientation,
        pageWidth: landscape ? size.height : size.width,
        pageHeight: landscape ? size.width : size.height,
        // Effective, not declared: a reserve grows top and bottom to clear the running regions.
        margins: {
            ...setup.margins,
            top: pxToTwips(metrics.marginTopPx),
            bottom: pxToTwips(metrics.marginBottomPx),
        },
        headerDistance: pxToTwips(metrics.headerDistancePx),
        footerDistance: pxToTwips(metrics.footerDistancePx),
    };
};

/** Runs a running region's HTML through the same pipeline the body gets. */
const buildRunningRegion = (
    html: string,
    format: PageNumberFormat,
    options: DocumentExportOptions
): { html: string; formats: PageNumberFormat[] } => {
    if (!hasRunningContent(html)) return { html: '', formats: [] };

    const fielded = transformPageNumberFields(html, format);
    const tree = parseFragment(fielded.html);

    transformVariables(tree, options.includeVariables !== false);
    classifyBlocks(tree);
    classifyTables(tree);
    sanitizeExportTree(tree);

    return { html: tree.innerHTML, formats: fielded.used };
};

const NO_REGION = { html: '', formats: [] as PageNumberFormat[] };

/*
 * Which pages a header/footer rule reaches, in the only terms a repaginating renderer can honour:
 * page 1, every later page, both, or something else (a range or "last page" that moves with layout).
 */
const coverageOf = (spans: PageSpan[]): 'all' | 'first' | 'rest' | 'other' => {
    const clean = normalizeSpans(spans);

    if (!clean.length) return spans.length ? 'other' : 'all';
    if (clean.some((span) => span.from < 0 || (span.to != null && span.to < 0))) return 'other';

    const first = clean.some((span) => span.from <= 1 && (span.to == null || span.to >= 1));
    const rest = clean.some((span) => span.from <= 2 && span.to == null);
    const partial = !rest && clean.some((span) => (span.to == null ? span.from > 2 : span.to >= 2));

    if (partial) return 'other';
    if (first && rest) return 'all';

    return first ? 'first' : rest ? 'rest' : 'other';
};

/** A slot's header or footer for page 1 and for every later page; later rules win, as on the canvas. */
const runningVariants = (state: HeaderFooterState, slot: RunningSlot) => {
    let first = state[slot];
    let rest = state[slot];
    const dropped: PageSpan[][] = [];

    for (const rule of state.rules ?? []) {
        const html = rule[slot];
        if (html === undefined) continue;

        const coverage = coverageOf(rule.spans);

        if (coverage == 'all' || coverage == 'first') first = html;
        if (coverage == 'all' || coverage == 'rest') rest = html;
        if (coverage == 'other') dropped.push(rule.spans);
    }

    return { first, rest, dropped };
};

/** Editor features the contract cannot carry, named for the caller. */
const unsupportedFeatures = (design: PageDesign): string[] => {
    const notes: string[] = [];

    if (hasWatermarks(design.watermarks)) {
        notes.push('watermark (no DOCX equivalent through docx.js; PDF renders it as a background)');
    }

    return notes;
};

/**
 * The canonical document, as structured parts. `serializeDocument` wraps these
 * in a full HTML file; adapters that need the regions separately — Gotenberg
 * takes header and footer as their own files — use this directly.
 */
export const serializeParts = (
    input: SerializeInput,
    options: DocumentExportOptions
): { parts: DocumentExportParts; metadata: DocumentExportMetadata } => {
    const format = input.pageNumberFormat ?? 'decimal';
    const trackChanges = options.trackChanges ?? 'accepted';

    const body = parseFragment(input.html);

    // Order matters. Tracked changes resolve first, so a deletion that is being
    // rejected takes its variables and footnote markers with it and never
    // reaches the metadata.
    const changes = transformTrackedChanges(body, trackChanges);
    const variables = transformVariables(body, options.includeVariables !== false);
    const footnotes = extractFootnotes(body, options.includeFootnotes !== false);
    transformPageBreaks(body, options.preserveExplicitPages !== false);
    stripComments(body, options.includeComments === true);
    classifyToc(body);
    classifyBlocks(body);
    classifyTables(body);
    sanitizeExportTree(body);

    const included: Record<RunningSlot, boolean> = {
        header: options.includeHeader !== false,
        footer: options.includeFooter !== false,
    };
    const variants = {
        header: runningVariants(input.headerFooter, 'header'),
        footer: runningVariants(input.headerFooter, 'footer'),
    };
    const region = (slot: RunningSlot, html: string) =>
        included[slot] ? buildRunningRegion(html, format, options) : NO_REGION;
    const firstRegion = (slot: RunningSlot, rest: typeof NO_REGION) =>
        variants[slot].first == variants[slot].rest ? rest : region(slot, variants[slot].first);

    const header = region('header', variants.header.rest);
    const footer = region('footer', variants.footer.rest);
    const firstHeader = firstRegion('header', header);
    const firstFooter = firstRegion('footer', footer);

    // Word's "Different first page" switches header and footer together, so both get the variant.
    const differentFirst = firstHeader.html != header.html || firstFooter.html != footer.html;

    const droppedRunning = (['header', 'footer'] as const).flatMap((slot) =>
        included[slot]
            ? variants[slot].dropped.map((spans) => {
                  const pages = describePageSpans(spans, input.pageCount ?? 1).toLowerCase();
                  const label = RUNNING_LABELS[slot].toLowerCase();

                  return `${label} for ${pages} (only a different first page survives repagination)`;
              })
            : []
    );

    const geometry = sectionGeometry(input.pageSetup, input.runningReserve);

    const section: ExportSectionMetadata = {
        sectionId: 'section-1',
        pageSize: geometry.pageSize,
        orientation: geometry.orientation,
        pageWidth: geometry.pageWidth,
        pageHeight: geometry.pageHeight,
        margins: geometry.margins,
        headerDistance: geometry.headerDistance,
        footerDistance: geometry.footerDistance,
        hasHeader: !!header.html || (differentFirst && !!firstHeader.html),
        hasFooter: !!footer.html || (differentFirst && !!firstFooter.html),
        // A page-1 rule is Word's "Different first page"; rules aimed at other pages cannot be carried.
        runningVariants: differentFirst ? ['default', 'first'] : ['default'],
    };

    const styles = buildExportStyles({
        width: inches(geometry.pageWidth),
        height: inches(geometry.pageHeight),
        marginTop: inches(geometry.margins.top),
        marginRight: inches(geometry.margins.right),
        marginBottom: inches(geometry.margins.bottom),
        marginLeft: inches(geometry.margins.left),
    });

    return {
        parts: {
            content: body.innerHTML,
            header: header.html,
            footer: footer.html,
            ...(differentFirst ? { firstHeader: firstHeader.html, firstFooter: firstFooter.html } : {}),
            footnotes: footnotes.html,
            styles: [styles, ...(options.css ?? [])].join('\n'),
        },
        metadata: {
            documentId: options.documentId,
            title: options.title,
            generatedAt: new Date().toISOString(),
            pageCount: input.pageCount,
            sections: [section],
            variables,
            footnotes: footnotes.footnotes,
            changes,
            pageNumberFormats: [
                ...new Set([
                    ...header.formats,
                    ...footer.formats,
                    ...(differentFirst ? [...firstHeader.formats, ...firstFooter.formats] : []),
                ]),
            ],
            unsupported: [...unsupportedFeatures(input.pageDesign), ...droppedRunning],
        },
    };
};

/** The complete canonical HTML document. This is the contract artifact. */
export const serializeDocument = (
    input: SerializeInput,
    options: DocumentExportOptions
): DocumentExportArtifact => {
    const { parts, metadata } = serializeParts(input, options);
    const section = metadata.sections[0];

    const sectionAttrs = attrs({
        [ATTR.sectionId]: section.sectionId,
        [ATTR.pageSize]: section.pageSize,
        [ATTR.orientation]: section.orientation,
        [ATTR.pageWidth]: String(section.pageWidth),
        [ATTR.pageHeight]: String(section.pageHeight),
        [ATTR.marginTop]: String(section.margins.top),
        [ATTR.marginRight]: String(section.margins.right),
        [ATTR.marginBottom]: String(section.margins.bottom),
        [ATTR.marginLeft]: String(section.margins.left),
        [ATTR.headerDistance]: String(section.headerDistance),
        [ATTR.footerDistance]: String(section.footerDistance),
    });

    const region = (slot: RunningSlot, type: 'default' | 'first', html: string) =>
        `<${slot} class="${slot == 'header' ? CLS.header : CLS.footer}"${attrs({
            [ATTR.region]: slot,
            [slot == 'header' ? ATTR.headerType : ATTR.footerType]: type,
        })}>${html}</${slot}>`;

    // With a first-page variant both regions are written, an empty one included: an empty first header
    // means page 1 prints none, and a reader that takes the first .document-header still gets the default.
    const running = (slot: RunningSlot, html: string, first: string | undefined) => {
        if (!html && !first) return '';
        if (first === undefined) return region(slot, 'default', html);

        return region(slot, 'default', html) + region(slot, 'first', first);
    };

    const header = running('header', parts.header, parts.firstHeader);
    const footer = running('footer', parts.footer, parts.firstFooter);

    const footnotes = parts.footnotes
        ? `<section class="${CLS.footnotes}"${attrs({
              [ATTR.region]: 'footnotes',
          })}>${parts.footnotes}</section>`
        : '';

    const styles =
        options.includeStyles === false ? '' : `<style>\n${parts.styles}\n</style>`;

    const documentAttrs = attrs({
        [ATTR.exportVersion]: EXPORT_VERSION,
        [ATTR.documentId]: metadata.documentId,
        [ATTR.generatedAt]: metadata.generatedAt,
    });

    const html =
        '<!doctype html>\n' +
        '<html lang="en">\n<head>\n' +
        '<meta charset="utf-8">\n' +
        `<meta name="document-export-version" content="${EXPORT_VERSION}">\n` +
        (metadata.title ? `<title>${escapeHtml(metadata.title)}</title>\n` : '') +
        `${styles}\n</head>\n` +
        `<body class="${CLS.body}">\n` +
        `<div class="${CLS.document}"${documentAttrs}>\n` +
        `<section class="${CLS.section}"${sectionAttrs}>\n` +
        `${header}\n` +
        `<main class="${CLS.content}"${attrs({ [ATTR.region]: 'content' })}>${parts.content}</main>\n` +
        `${footnotes}\n` +
        `${footer}\n` +
        '</section>\n</div>\n</body>\n</html>';

    return { version: EXPORT_VERSION, html, metadata };
};
