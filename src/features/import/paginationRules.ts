// Reapplies Word paragraph pagination rules (keep-with-next, keep-lines,
// page-break-before) to imported HTML.

import { PAGE_BREAK_ATTR } from '../../export/word/importFromWord';

import { KEEP_ATTR, KEEP_LINES, KEEP_NEXT } from '../pagination/keepFormat';
import { HARD_BREAK_ATTR, hardBreakHtml } from '../pagination/PaginationEngine';
import { BREAK_ORIGIN_ATTR, PARAGRAPH_BREAK_ORIGIN } from '../pagination/blocks';

import { SECTION_START_ATTR } from './sectionBreaks';

import { applyParagraphGeometry } from './paragraphGeometry';
import { shortRulesAsLines } from './shortRules';
import type { AlignedParagraph } from './paragraphGeometry';
import { createParagraphFormatResolver } from './paragraphFormat';
import {
    PT_TO_PX,
    RENDERED_BLOCKS,
    align,
    cssLengthPx,
    keyOf,
    renderedText,
    textOf,
} from './paragraphAlignment';
import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

interface PageRules {
    keepNext: boolean;
    keepLines: boolean;
    pageBreakBefore: boolean;
}

const NO_RULES: PageRules = { keepNext: false, keepLines: false, pageBreakBefore: false };

/**
 * Marks an imported paragraph as a heading, at its Word outline level, as an id
 * of the form `kvmb-h2-7`. Word builds its TOC from `w:outlineLvl`, not from
 * paragraph style, and the level rides in an id because the content model drops
 * `data-` attributes from a paragraph but keeps `id`. Only for paragraphs with
 * no heading style of their own to carry the level instead.
 */
const OUTLINE_ID_PREFIX = 'kvmb-h';

/** `kvmb-h<level>-<n>`; the capture is the outline level. */
export const OUTLINE_ID_PATTERN = /^kvmb-h([1-6])-\d+$/;

export const outlineHeadingId = (level: number, index: number): string =>
    `${OUTLINE_ID_PREFIX}${level}-${index}`;

/** Word's own TOC range, and the deepest level worth offering. */
const MAX_OUTLINE_LEVEL = 3;

const readOutlineLevel = (pPr: Element | null, styleId: string | null): number | null => {
    const explicit = pPr
        ?.getElementsByTagNameNS(W_NS, 'outlineLvl')[0]
        ?.getAttributeNS(W_NS, 'val');

    if (explicit != null) {
        const level = Number(explicit) + 1; // w:val is 0-based
        return level >= 1 && level <= MAX_OUTLINE_LEVEL ? level : null;
    }

    const heading = /^Heading([1-9])$/i.exec(styleId ?? '');
    if (heading) {
        const level = Number(heading[1]);
        return level <= MAX_OUTLINE_LEVEL ? level : null;
    }

    return null;
};

const isSet = (parent: Element | null, localName: string): boolean | undefined => {
    const found = parent?.getElementsByTagNameNS(W_NS, localName)[0];
    if (!found) return undefined;

    const value = found.getAttributeNS(W_NS, 'val');

    return value == null || !(value == '0' || value == 'false' || value == 'off');
};

const readRules = (pPr: Element | null): Partial<PageRules> => ({
    keepNext: isSet(pPr, 'keepNext'),
    keepLines: isSet(pPr, 'keepLines'),
    pageBreakBefore: isSet(pPr, 'pageBreakBefore'),
});

const readStyleRules = (pkg: DocxPackage): Map<string, PageRules> => {
    const styles = pkg.xml('word/styles.xml');
    const resolved = new Map<string, PageRules>();

    if (!styles) return resolved;

    const own = new Map<string, { basedOn: string | null; rules: Partial<PageRules> }>();

    for (const style of Array.from(styles.getElementsByTagNameNS(W_NS, 'style'))) {
        const id = style.getAttributeNS(W_NS, 'styleId');
        if (!id || style.getAttributeNS(W_NS, 'type') == 'character') continue;

        own.set(id, {
            basedOn:
                style.getElementsByTagNameNS(W_NS, 'basedOn')[0]?.getAttributeNS(W_NS, 'val') ??
                null,
            rules: readRules(style.getElementsByTagNameNS(W_NS, 'pPr')[0] ?? null),
        });
    }

    const resolve = (id: string, seen: Set<string>): PageRules => {
        const cached = resolved.get(id);
        if (cached) return cached;

        const entry = own.get(id);
        if (!entry || seen.has(id)) return NO_RULES;

        seen.add(id);

        const base = entry.basedOn ? resolve(entry.basedOn, seen) : NO_RULES;
        const rules: PageRules = {
            keepNext: entry.rules.keepNext ?? base.keepNext,
            keepLines: entry.rules.keepLines ?? base.keepLines,
            pageBreakBefore: entry.rules.pageBreakBefore ?? base.pageBreakBefore,
        };

        resolved.set(id, rules);
        return rules;
    };

    for (const id of own.keys()) resolve(id, new Set());

    return resolved;
};

interface SourceParagraph {
    node: Element;
    key: string;
    rules: PageRules;
    blankMarkPt: number | null;
    exactLineHeight: boolean;
    /** Empty, with a hidden paragraph mark: Word reserves no height for it. */
    vanished: boolean;
    /** 1-based outline level, when this paragraph is a heading. See OUTLINE_LEVEL_ATTR. */
    outlineLevel: number | null;
}

const markRunProps = (pPr: Element | null): Element | undefined =>
    (pPr && Array.from(pPr.children).find((child) => child.localName == 'rPr')) || undefined;

const markSizePt = (pPr: Element | null): number | null => {
    const size = markRunProps(pPr)
        ?.getElementsByTagNameNS(W_NS, 'sz')[0]
        ?.getAttributeNS(W_NS, 'val');
    const halfPoints = Number.parseFloat(size ?? '');

    return Number.isFinite(halfPoints) && halfPoints > 0 ? halfPoints / 2 : null;
};

/**
 * An empty paragraph whose *mark* is hidden. Word lays out no line for it, but
 * docx-preview reads `w:pPr/w:rPr` for nothing (`case "rPr": break;`), so the
 * hidden mark never becomes `display:none` and `dropHiddenContent` cannot see
 * it — it arrives as a paragraph a full line tall that Word never drew.
 */
const hasVanishedMark = (pPr: Element | null): boolean =>
    isSet(markRunProps(pPr) ?? null, 'vanish') == true;

const hasExactLineHeight = (pPr: Element | null): boolean => {
    const rule = pPr
        ?.getElementsByTagNameNS(W_NS, 'spacing')[0]
        ?.getAttributeNS(W_NS, 'lineRule');

    return rule == 'exact' || rule == 'atLeast';
};

const readSourceParagraphs = (pkg: DocxPackage): SourceParagraph[] => {
    const doc = pkg.xml('word/document.xml');
    const body = doc?.getElementsByTagNameNS(W_NS, 'body')[0];

    if (!body) return [];

    const styleRules = readStyleRules(pkg);
    const paragraphs: SourceParagraph[] = [];

    const walk = (node: Element) => {
        for (const child of Array.from(node.children)) {
            if (child.localName == 'p') {
                const pPr = child.getElementsByTagNameNS(W_NS, 'pPr')[0] ?? null;
                const styleId = pPr
                    ?.getElementsByTagNameNS(W_NS, 'pStyle')[0]
                    ?.getAttributeNS(W_NS, 'val');

                const base = (styleId && styleRules.get(styleId)) || NO_RULES;
                const direct = readRules(pPr);
                const text = textOf(child);
                const outlineLevel = readOutlineLevel(pPr, styleId ?? null);

                paragraphs.push({
                    node: child,
                    key: keyOf(text),
                    rules: {
                        // A heading keeps with what it introduces. Word usually says
                        // so through the Heading styles, but a document can mark a
                        // heading with `w:outlineLvl` over any style at all — here,
                        // ListParagraph — and then no style in the chain carries
                        // `keepNext`. Outline level alone makes it a heading, so it
                        // alone is enough to hold it to the text below.
                        //
                        // Only where the heading says something. An empty paragraph
                        // that merely inherits an outline level is a spacer, and
                        // keeping it with its neighbours chains long runs of them
                        // into one unbreakable block that no page can hold — which
                        // the engine answers by moving the whole run to a page of
                        // its own, stranding a blank page behind it.
                        keepNext:
                            (direct.keepNext ?? base.keepNext) ||
                            (outlineLevel != null && !!text.trim()),
                        keepLines: direct.keepLines ?? base.keepLines,
                        pageBreakBefore: direct.pageBreakBefore ?? base.pageBreakBefore,
                    },
                    blankMarkPt: text.trim() ? null : markSizePt(pPr),
                    exactLineHeight: hasExactLineHeight(pPr),
                    vanished: !text.trim() && hasVanishedMark(pPr),
                    outlineLevel,
                });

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

const applyBlankHeight = (element: HTMLElement, markPt: number) => {
    const br = element.querySelector('br');
    if (!br) return;

    const style = element.style;
    const fontSize = cssLengthPx(style.fontSize);
    const lineHeight = fontSize == null ? null : cssLengthPx(style.lineHeight, fontSize);
    const markPx = markPt * PT_TO_PX;

    if (fontSize != null && Math.abs(markPx - fontSize) < 1) return;

    const ratio = fontSize && lineHeight ? lineHeight / fontSize : 1;

    const run = element.ownerDocument.createElement('span');

    run.setAttribute(
        'style',
        `font-size:${markPx.toFixed(2)}px;line-height:${(markPx * ratio).toFixed(2)}px`
    );

    br.replaceWith(run);
    run.appendChild(br);
};

export const applyPaginationRules = (html: string, pkg: DocxPackage): string => {
    const source = readSourceParagraphs(pkg);
    if (source.length == 0) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const rendered = Array.from(doc.body.querySelectorAll<HTMLElement>(RENDERED_BLOCKS));

    if (rendered.length == 0) return html;

    const keys = rendered.map((el) => keyOf(renderedText(el)));
    const breaks: HTMLElement[] = [];
    const geometry: AlignedParagraph[] = [];

    for (const [sourceIndex, renderedIndex] of align(source, keys)) {
        const paragraph = source[sourceIndex];
        const element = rendered[renderedIndex];

        const keep = [
            ...(paragraph.rules.keepNext ? [KEEP_NEXT] : []),
            ...(paragraph.rules.keepLines ? [KEEP_LINES] : []),
        ];

        // Word draws no line for a hidden paragraph mark, so neither may we, or
        // the block below sits a line lower than Word puts it and the page
        // breaks early. Dropped before any rule is written, since a rule on a
        // detached node reaches nothing — a break it owed moves to the next
        // block instead, which is where Word would have broken too.
        if (paragraph.vanished) {
            if (paragraph.rules.pageBreakBefore) {
                const heir = rendered[renderedIndex + 1];
                if (heir) breaks.push(heir);
            }

            element.remove();
            continue;
        }

        if (keep.length) element.setAttribute(KEEP_ATTR, keep.join(' '));

        // Only where the tag does not already say it: a Heading style arrives as
        // <h1>–<h6>, which carries its own level.
        if (paragraph.outlineLevel != null && !/^H[1-6]$/.test(element.tagName) && !element.id) {
            element.id = outlineHeadingId(paragraph.outlineLevel, renderedIndex);
        }

        if (paragraph.rules.pageBreakBefore) breaks.push(element);

        if (paragraph.blankMarkPt != null && !paragraph.exactLineHeight) {
            applyBlankHeight(element, paragraph.blankMarkPt);
        }

        geometry.push({ source: paragraph.node, element });
    }

    applyParagraphGeometry(geometry, createParagraphFormatResolver(pkg));
    shortRulesAsLines(geometry);

    for (const element of breaks) {
        let target: HTMLElement = element;

        while (
            target.parentElement &&
            target.parentElement != doc.body &&
            target.parentElement.firstElementChild == target
        ) {
            target = target.parentElement;
        }

        const previous = target.previousElementSibling;

        if (!previous) continue;

        // The paragraph starts a page whatever break precedes it, so that break is the setting's, not a typed one.
        if (previous.hasAttribute(HARD_BREAK_ATTR)) {
            if (!previous.hasAttribute(SECTION_START_ATTR)) {
                previous.setAttribute(BREAK_ORIGIN_ATTR, PARAGRAPH_BREAK_ORIGIN);
            }
            continue;
        }

        const breakElement = createHardBreak(doc);
        breakElement?.setAttribute(BREAK_ORIGIN_ATTR, PARAGRAPH_BREAK_ORIGIN);
        if (breakElement) target.parentNode?.insertBefore(breakElement, target);
    }

    return doc.body.innerHTML;
};

export const createHardBreak = (doc: Document): Element | null => {
    const template = doc.createElement('template');

    template.innerHTML = hardBreakHtml();

    return template.content.firstElementChild;
};

export const applyHardBreaks = (html: string): string => {
    if (html.indexOf(PAGE_BREAK_ATTR) < 0) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');

    for (const placeholder of Array.from(doc.body.querySelectorAll(`[${PAGE_BREAK_ATTR}]`))) {
        const breakElement = createHardBreak(doc);

        if (breakElement) placeholder.replaceWith(breakElement);
        else placeholder.remove();
    }

    return doc.body.innerHTML;
};
