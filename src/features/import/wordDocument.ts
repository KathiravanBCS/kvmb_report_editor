/*
 * Reads a .docx package and turns it back into editor HTML: the OOXML parts, the
 * numbering definitions, the header/footer regions, and the two list revivals
 * that put Word's literal and abstract numbering back into real list markup.
 *
 * Everything here works on the package or on an HTML string. Nothing touches the
 * live editor; importDocx.ts drives the order.
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { NumberingListType } from 'roosterjs-content-model-dom';

import {
    LIST_ID_ATTR,
    LIST_LEVEL_ATTR,
    MARKER_ATTR,
    convertDocxToHtml,
    wordBulletToUnicode,
} from '../../export/word/importFromWord';

import { PAGES_FIELD, PAGE_FIELD, createRunningRule, hasRunningContent } from '../header-footer/headerFooter';
import { createWatermarkRule } from '../page-design/pageDesign';
import type { WatermarkSet, WatermarkSetting } from '../page-design/pageDesign';
import { extractPageWatermark } from './pageWatermarks';
import type { PageSizeEmu } from './pageWatermarks';
import type { HeaderFooterState, RunningSlot } from '../header-footer/headerFooter';
import { EMPTY_TEXTBOX_HTML } from '../floating/model';
import type { FloatingContainer, FloatingObject } from '../floating/model';
import { emuToPx } from '../floating/units';
import { extractFloatingBoxes } from './floatingObjects';
import { plantRunSpacingInPart, resolveRunSpacing } from './runSpacing';
import { hasSectionRunning, importSectionRunning } from './sectionRunning';
import type { PendingSectionRunning } from './sectionRunning';
import { createParagraphFormatResolver } from './paragraphFormat';
import { applyPartParagraphGeometry } from './paragraphGeometry';
import { withoutAnchors } from './wordReferences';
import { MAX_LEVELS, OUTLINE_SCHEMES } from '../numbering/multilevelNumbering';
import { CONTINUES_ATTR, INSTANCE_ATTR } from '../numbering/listInstance';
import type {
    OutlineLevel,
    OutlineMarkerFormat,
    OutlineScheme,
} from '../numbering/multilevelNumbering';
import { DEFAULT_PAGE_SETUP, PAGE_SIZES, getPageMetrics } from '../pagination/pageGeometry';
import type {
    Margins,
    Orientation,
    PageSetup,
    PageSizeId,
    Twips,
} from '../pagination/pageGeometry';

/* Shared across the OOXML readers below. */
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const OUTLINE_ATTR = 'data-kvmb-outline';
const EDITING_INFO_ATTR = 'data-editing-info';
const OWNED_BY_LIST = ['margin-left', 'padding-left', 'text-indent'];

/*
 * Word package reader for DOCX imports.
 * Reads page geometry and section metadata.
 */

export interface DocxPackage {
    parts: Record<string, Uint8Array>;
    text(path: string): string | null;
    xml(path: string): Document | null;
}

export const readDocxPackage = async (file: Blob): Promise<DocxPackage> => {
    let parts: Record<string, Uint8Array>;

    try {
        parts = unzipSync(new Uint8Array(await file.arrayBuffer()));
    } catch {
        throw new Error(
            'This file could not be opened as a Word document. Save it as .docx in Word and try again.'
        );
    }

    if (!parts['word/document.xml']) {
        throw new Error(
            'This file is not a Word (.docx) document. Save it as .docx in Word and try again.'
        );
    }

    const text = (path: string) => (parts[path] ? strFromU8(parts[path]) : null);

    return {
        parts,
        text,
        xml(path) {
            const source = text(path);
            if (!source) return null;

            const parsed = new DOMParser().parseFromString(source, 'application/xml');
            return parsed.querySelector('parsererror') ? null : parsed;
        },
    };
};

const attr = (parent: Element | null, localName: string, attribute = 'val'): string | null => {
    const found = parent?.getElementsByTagNameNS(W_NS, localName)[0];
    return found?.getAttributeNS(W_NS, attribute) ?? null;
};

const twips = (value: string | null, fallback: Twips): Twips => {
    const parsed = Number.parseFloat(value ?? '');
    return Number.isFinite(parsed) ? Math.round(Math.abs(parsed)) : fallback;
};

const PAGE_SIZE_TOLERANCE_TWIPS = 20;

const matchPageSize = (
    widthTwips: Twips,
    heightTwips: Twips,
    orientation: Orientation
): { sizeId: PageSizeId; exact: boolean } => {
    const [width, height] =
        orientation == 'landscape' ? [heightTwips, widthTwips] : [widthTwips, heightTwips];

    let best: { id: PageSizeId; delta: number } | null = null;

    for (const size of PAGE_SIZES) {
        const delta = Math.abs(size.width - width) + Math.abs(size.height - height);

        if (
            Math.abs(size.width - width) <= PAGE_SIZE_TOLERANCE_TWIPS &&
            Math.abs(size.height - height) <= PAGE_SIZE_TOLERANCE_TWIPS &&
            (!best || delta < best.delta)
        ) {
            best = { id: size.id, delta };
        }
    }

    return best ? { sizeId: best.id, exact: best.delta == 0 } : { sizeId: 'custom', exact: false };
};

export interface DocxSection {
    pageSetup: PageSetup;
    widthTwips: Twips;
    heightTwips: Twips;
    columns: number;
    titlePage: boolean;
    headers: Record<string, string>;
    footers: Record<string, string>;
}

const relationshipTargets = (pkg: DocxPackage): Record<string, string> => {
    const rels = pkg.xml('word/_rels/document.xml.rels');
    const map: Record<string, string> = {};

    for (const rel of Array.from(rels?.getElementsByTagName('Relationship') ?? [])) {
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        if (id && target) map[id] = `word/${target.replace(/^\/?word\//, '')}`;
    }

    return map;
};

const readReferences = (
    sectPr: Element,
    localName: 'headerReference' | 'footerReference',
    targets: Record<string, string>
): Record<string, string> => {
    const out: Record<string, string> = {};

    for (const ref of Array.from(sectPr.getElementsByTagNameNS(W_NS, localName))) {
        const type = ref.getAttributeNS(W_NS, 'type') ?? 'default';
        const id = ref.getAttributeNS(
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            'id'
        );

        if (id && targets[id]) out[type] = targets[id];
    }

    return out;
};

const readSection = (sectPr: Element, targets: Record<string, string>): DocxSection => {
    const pgSz = sectPr.getElementsByTagNameNS(W_NS, 'pgSz')[0] ?? null;
    const pgMar = sectPr.getElementsByTagNameNS(W_NS, 'pgMar')[0] ?? null;

    const width = twips(pgSz?.getAttributeNS(W_NS, 'w') ?? null, 11906);
    const height = twips(pgSz?.getAttributeNS(W_NS, 'h') ?? null, 16838);

    const declared = pgSz?.getAttributeNS(W_NS, 'orient');
    const orientation: Orientation =
        declared == 'landscape' || (!declared && width > height) ? 'landscape' : 'portrait';

    const { sizeId } = matchPageSize(width, height, orientation);

    const margins: Margins = {
        top: twips(pgMar?.getAttributeNS(W_NS, 'top') ?? null, DEFAULT_PAGE_SETUP.margins.top),
        right: twips(pgMar?.getAttributeNS(W_NS, 'right') ?? null, DEFAULT_PAGE_SETUP.margins.right),
        bottom: twips(
            pgMar?.getAttributeNS(W_NS, 'bottom') ?? null,
            DEFAULT_PAGE_SETUP.margins.bottom
        ),
        left: twips(pgMar?.getAttributeNS(W_NS, 'left') ?? null, DEFAULT_PAGE_SETUP.margins.left),
    };

    const gutter = twips(pgMar?.getAttributeNS(W_NS, 'gutter') ?? null, 0);
    if (gutter > 0) margins.left += gutter;

    // Word states where the running regions sit; without these the editor would
    // fall back to its own third-of-the-margin placement and move them.
    const headerDistance = pgMar?.getAttributeNS(W_NS, 'header');
    const footerDistance = pgMar?.getAttributeNS(W_NS, 'footer');

    const [canonWidth, canonHeight] =
        orientation == 'landscape' ? [height, width] : [width, height];

    return {
        pageSetup: {
            sizeId,
            orientation,
            margins,
            ...(headerDistance ? { headerDistance: twips(headerDistance, 0) } : {}),
            ...(footerDistance ? { footerDistance: twips(footerDistance, 0) } : {}),
            ...(sizeId == 'custom'
                ? { customWidth: canonWidth, customHeight: canonHeight }
                : {}),
        },
        widthTwips: canonWidth,
        heightTwips: canonHeight,
        columns: Number.parseInt(attr(sectPr, 'cols', 'num') ?? '1', 10) || 1,
        titlePage: sectPr.getElementsByTagNameNS(W_NS, 'titlePg').length > 0,
        headers: readReferences(sectPr, 'headerReference', targets),
        footers: readReferences(sectPr, 'footerReference', targets),
    };
};

const sameGeometry = (a: DocxSection, b: DocxSection) =>
    a.pageSetup.sizeId == b.pageSetup.sizeId &&
    a.pageSetup.orientation == b.pageSetup.orientation &&
    a.pageSetup.margins.top == b.pageSetup.margins.top &&
    a.pageSetup.margins.right == b.pageSetup.margins.right &&
    a.pageSetup.margins.bottom == b.pageSetup.margins.bottom &&
    a.pageSetup.margins.left == b.pageSetup.margins.left;

interface DocxLayout {
    pageSetup: PageSetup;
    contentWidthPx: number;
    sections: DocxSection[];
    governing: DocxSection;
    warnings: string[];
}

export const readDocxLayout = (pkg: DocxPackage): DocxLayout => {
    const doc = pkg.xml('word/document.xml');
    const warnings: string[] = [];

    if (!doc) {
        return {
            pageSetup: { ...DEFAULT_PAGE_SETUP, margins: { ...DEFAULT_PAGE_SETUP.margins } },
            contentWidthPx: getPageMetrics(DEFAULT_PAGE_SETUP).contentWidthPx,
            sections: [],
            governing: {
                pageSetup: DEFAULT_PAGE_SETUP,
                widthTwips: 11906,
                heightTwips: 16838,
                columns: 1,
                titlePage: false,
                headers: {},
                footers: {},
            },
            warnings: ['The document’s page setup could not be read; editor defaults were used.'],
        };
    }

    const targets = relationshipTargets(pkg);
    const sections = Array.from(doc.getElementsByTagNameNS(W_NS, 'sectPr')).map((sectPr) =>
        readSection(sectPr, targets)
    );

    const governing = sections[sections.length - 1] ?? {
        pageSetup: { ...DEFAULT_PAGE_SETUP, margins: { ...DEFAULT_PAGE_SETUP.margins } },
        widthTwips: 11906,
        heightTwips: 16838,
        columns: 1,
        titlePage: false,
        headers: {},
        footers: {},
    };

    const differing = sections.filter((section) => !sameGeometry(section, governing));

    if (differing.length) {
        warnings.push(
            `This document has ${sections.length} sections with different page settings. ` +
                'The editor uses one page setup for the whole document, so the main section’s ' +
                'settings were applied and the other section breaks became page breaks.'
        );
    }

    if (sections.some((section) => section.columns > 1)) {
        warnings.push(
            'Multi-column layout is not supported; the text was imported as a single column.'
        );
    }

    // An on/off setting: present without a value it is on, and many writers state `false`.
    const evenAndOdd = pkg.xml('word/settings.xml')?.getElementsByTagNameNS(W_NS, 'evenAndOddHeaders')[0];
    if (evenAndOdd && !/^(0|false|off)$/.test(evenAndOdd.getAttributeNS(W_NS, 'val') ?? '')) {
        warnings.push(
            'Odd and even pages had different headers in Word; the odd-page header was used ' +
                'for every page.'
        );
    }

    return {
        pageSetup: governing.pageSetup,
        contentWidthPx: getPageMetrics(governing.pageSetup).contentWidthPx,
        sections,
        governing,
        warnings,
    };
};

// Reads Word numbering definitions into the editor's outline scheme model.
// This preserves the real numbering pattern, offsets, and list shape from DOCX files.

const TWIPS_PER_INCH = 1440;

const NUMBER_FORMATS: Record<string, number> = {
    decimal: NumberingListType.Decimal,
    decimalZero: NumberingListType.Decimal,
    lowerLetter: NumberingListType.LowerAlpha,
    upperLetter: NumberingListType.UpperAlpha,
    lowerRoman: NumberingListType.LowerRoman,
    upperRoman: NumberingListType.UpperRoman,
};

const child = (parent: Element, localName: string): Element | null =>
    parent.getElementsByTagNameNS(W_NS, localName)[0] ?? null;

/**
 * A DIRECT child, where a descendant search would find the wrong element.
 *
 * `w:style` holds both a `w:pPr` and a `w:rPr`, in that order, and the `w:pPr`
 * may carry a `w:rPr` of its own — so the first `w:rPr` anywhere under a style
 * can be the paragraph mark's rather than the style's own run properties.
 */
const ownChild = (parent: Element, localName: string): Element | null => {
    for (const node of Array.from(parent.children)) {
        if (node.localName == localName && node.namespaceURI == W_NS) return node;
    }

    return null;
};

const val = (parent: Element, localName: string): string | null =>
    child(parent, localName)?.getAttributeNS(W_NS, 'val') ?? null;

const int = (value: string | null): number | undefined => {
    const parsed = Number.parseInt(value ?? '', 10);
    return Number.isFinite(parsed) ? parsed : undefined;
};

const onOff = (element: Element): boolean => {
    const value = element.getAttributeNS(W_NS, 'val');
    return value == null || value == '1' || value == 'true' || value == 'on';
};

/**
 * A `w:ind`, with each attribute kept separately absent.
 *
 * Word resolves the two attributes INDEPENDENTLY — a paragraph that states only
 * `w:hanging` moves the marker while keeping the left edge the numbering gave
 * it — so a missing one cannot be defaulted here without losing that.
 */
interface Indent {
    left?: number;
    hanging?: number;
}

const readIndent = (element: Element | null): Indent | undefined => {
    const ind = element && child(element, 'ind');
    if (!ind) return undefined;

    const left = int(ind.getAttributeNS(W_NS, 'left') ?? ind.getAttributeNS(W_NS, 'start'));
    const hanging = int(ind.getAttributeNS(W_NS, 'hanging'));
    // `w:firstLine` is the same measurement the other way up, and a paragraph
    // that states `firstLine="0"` is cancelling an inherited hanging indent.
    const firstLine = int(ind.getAttributeNS(W_NS, 'firstLine'));

    const indent: Indent = {};

    if (left !== undefined) indent.left = left;
    if (hanging !== undefined) indent.hanging = hanging;
    else if (firstLine !== undefined) indent.hanging = -firstLine;

    return Object.keys(indent).length ? indent : undefined;
};

/**
 * The paragraph's indent laid over the numbering level's, attribute by
 * attribute.
 *
 * one sample's headings say `<w:ind w:hanging="769"/>` and nothing else. Read whole,
 * that is not an indent at all and the level's own was used instead, which put
 * the heading's "1." a fifth of an inch right of every "1.1" below it. Word puts
 * them in one column: it takes the hanging from the paragraph and the left edge
 * from the numbering.
 */
const mergeIndents = (base?: Indent, over?: Indent): Indent | undefined =>
    base || over ? { ...base, ...over } : undefined;

const round = (inches: number) => Math.round(inches * 1000) / 1000;

const geometryOf = (indent: Indent): Pick<OutlineLevel, 'indentAt' | 'textIndent'> => {
    if (indent.left === undefined) return {};

    const hanging = indent.hanging ?? 0;

    return {
        indentAt: round((indent.left - hanging) / TWIPS_PER_INCH),
        textIndent: round(indent.left / TWIPS_PER_INCH),
    };
};

const headingLevelOf = (styleId: string | null): number | undefined =>
    int(/^heading\s*(\d)$/i.exec(styleId ?? '')?.[1] ?? null);

const asLegal = (pattern: string) => pattern.replace(/%([1-9])(?::[daAiI])?/g, '%$1:d');

/**
 * Run properties as marker formatting, read from any element that holds a
 * `w:rPr` — a numbering level, a paragraph mark, or a paragraph style.
 */
const readMarkerFormat = (holder: Element): OutlineMarkerFormat | undefined => {
    const rPr = ownChild(holder, 'rPr');
    if (!rPr) return undefined;

    const marker: Partial<OutlineMarkerFormat> = {};
    const fonts = child(rPr, 'rFonts');
    const font = fonts?.getAttributeNS(W_NS, 'ascii') ?? fonts?.getAttributeNS(W_NS, 'hAnsi');

    if (font) marker.fontFamily = font;

    const halfPoints = int(val(rPr, 'sz'));
    if (halfPoints !== undefined) marker.fontSize = `${halfPoints / 2}pt`;

    const color = child(rPr, 'color')?.getAttributeNS(W_NS, 'val');
    if (color && color != 'auto') marker.textColor = `#${color}`;

    const bold = child(rPr, 'b');
    if (bold) marker.fontWeight = onOff(bold) ? 'bold' : 'normal';

    const italic = child(rPr, 'i');
    if (italic) marker.italic = onOff(italic);

    return Object.keys(marker).length ? (marker as OutlineMarkerFormat) : undefined;
};

/**
 * A bullet whose symbol-font glyph the editor draws as Unicode keeps Word's own glyph and font,
 * which the Word export writes back: Word sizes a bulleted line by the marker's font too.
 */
type ImportedBulletLevel = OutlineLevel & { wordBullet?: { text: string; font: string } };

const readLevel = (
    lvl: Element,
    directIndent: Indent | undefined,
    markBase: OutlineMarkerFormat | undefined
): OutlineLevel => {
    const format = val(lvl, 'numFmt');
    const text = val(lvl, 'lvlText') ?? '';
    const indent = mergeIndents(readIndent(lvl), directIndent);
    const geometry = indent ? geometryOf(indent) : {};

    /*
     * Word composes a marker's formatting from the PARAGRAPH MARK's run
     * properties with the level's own laid over the top — the level states only
     * what it changes. Reading the level alone therefore drops whatever it left
     * to the paragraph: the reference document's "1.1" says 15pt and not bold
     * but never names a typeface, so the number came through in the editor's
     * default font while Word draws it in Century like everything around it.
     */
    const own = readMarkerFormat(lvl);
    const marker =
        markBase || own ? ({ ...markBase, ...own } as OutlineMarkerFormat) : undefined;

    if (format == 'bullet') {
        const fonts = child(lvl, 'rFonts');
        const font =
            fonts?.getAttributeNS(W_NS, 'ascii') ??
            fonts?.getAttributeNS(W_NS, 'hAnsi') ??
            fonts?.getAttributeNS(W_NS, 'cs') ??
            '';

        const translated = wordBulletToUnicode(text.trim(), font);

        if (translated && marker) delete marker.fontFamily;

        const level: ImportedBulletLevel = {
            type: 'bullet',
            bullet: translated ?? text.trim() ?? '•',
            ...geometry,
            ...(marker && Object.keys(marker).length ? { marker } : {}),
            ...(translated && font ? { wordBullet: { text: text.trim(), font } } : {}),
        };

        return level;
    }

    const legal = child(lvl, 'isLgl') != null;

    return {
        type: 'number',
        numbering: NUMBER_FORMATS[format ?? 'decimal'] ?? NumberingListType.Decimal,
        pattern: legal ? asLegal(text) : text,
        startAt: int(val(lvl, 'start')),
        headingLevel: headingLevelOf(val(lvl, 'pStyle')),
        ...geometry,
        ...(marker ? { marker } : {}),
    };
};

const padLevels = (levels: OutlineLevel[]): OutlineLevel[] => {
    const padded = levels.slice(0, MAX_LEVELS);
    const last = padded[padded.length - 1] ?? { type: 'number', numbering: 1, pattern: '%1.' };

    while (padded.length < MAX_LEVELS) padded.push({ ...last });

    return padded;
};

/**
 * The value a numbering level's paragraphs most often carry, read off each
 * paragraph that uses that level and keyed `numId:ilvl`.
 *
 * A paragraph may override what the numbering definition says — its own `w:ind`
 * moves the level's indents, and its paragraph mark supplies the marker's base
 * formatting — and the definition is what the editor stores, so the override has
 * to be folded back into it. The most common value wins because the definition
 * can hold only one, and the odd paragraph edited by hand should not redefine
 * the level for every other.
 */
const modalOf = <T>(
    doc: Document,
    read: (pPr: Element) => T | undefined,
    signatureOfValue: (value: T) => string
): Map<string, T> => {
    const tallies = new Map<string, Map<string, { value: T; count: number }>>();

    for (const paragraph of Array.from(doc.getElementsByTagNameNS(W_NS, 'p'))) {
        const pPr = child(paragraph, 'pPr');
        const numPr = pPr && child(pPr, 'numPr');
        if (!pPr || !numPr) continue;

        const numId = val(numPr, 'numId');
        if (!numId || numId == '0') continue;

        const value = read(pPr);
        if (value === undefined) continue;

        const key = `${numId}:${val(numPr, 'ilvl') ?? '0'}`;
        const signature = signatureOfValue(value);

        if (!tallies.has(key)) tallies.set(key, new Map());
        const bucket = tallies.get(key)!;
        const entry = bucket.get(signature);

        if (entry) entry.count += 1;
        else bucket.set(signature, { value, count: 1 });
    }

    const modes = new Map<string, T>();

    for (const [key, bucket] of tallies) {
        let best: { value: T; count: number } | null = null;
        for (const entry of bucket.values()) {
            if (!best || entry.count > best.count) best = entry;
        }
        if (best) modes.set(key, best.value);
    }

    return modes;
};

const modalIndents = (doc: Document): Map<string, Indent> =>
    modalOf(doc, readIndent, (indent) => `${indent.left ?? ''}/${indent.hanging ?? ''}`);

/**
 * What each paragraph style contributes to a marker drawn on a paragraph that
 * uses it, with `w:basedOn` resolved so a style inherits its parent's run
 * properties.
 *
 * A heading rarely states its own size: one sample's "Executive Summary" is a bare
 * run with `w:b` on it, and the 20pt Century comes from the Heading1 style.
 * Word draws the number in that same 20pt Century, so a marker read without the
 * style comes out at the document's default size — which is the small "1." the
 * editor was showing beside a large heading.
 */
const readStyleFormats = (styles: Document | null): Map<string, OutlineMarkerFormat> => {
    const resolved = new Map<string, OutlineMarkerFormat>();
    if (!styles) return resolved;

    const elements = new Map<string, Element>();

    for (const style of Array.from(styles.getElementsByTagNameNS(W_NS, 'style'))) {
        const id = style.getAttributeNS(W_NS, 'styleId');

        if (id && style.getAttributeNS(W_NS, 'type') == 'paragraph') elements.set(id, style);
    }

    // `seen` guards a basedOn cycle, which a hand-edited styles.xml can carry
    // and which would otherwise recurse forever.
    const resolve = (id: string, seen: Set<string>): OutlineMarkerFormat => {
        const cached = resolved.get(id);
        if (cached) return cached;

        const style = elements.get(id);
        if (!style || seen.has(id)) return {};

        seen.add(id);

        const basedOn = val(style, 'basedOn');
        const format = {
            ...(basedOn ? resolve(basedOn, seen) : {}),
            ...readMarkerFormat(style),
        };

        resolved.set(id, format);

        return format;
    };

    for (const id of elements.keys()) resolve(id, new Set());

    return resolved;
};

/*
 * The formatting under each level's marker, before the level's own is laid over
 * it: the paragraph's STYLE first, then the paragraph mark, which is what a
 * `w:pPr`'s own `w:rPr` is. That is Word's order, and between them they carry
 * everything a level leaves unsaid.
 */
const modalMarkFormats = (
    doc: Document,
    styleFormats: Map<string, OutlineMarkerFormat>
): Map<string, OutlineMarkerFormat> =>
    modalOf(
        doc,
        (pPr) => {
            const format = {
                ...styleFormats.get(val(pPr, 'pStyle') ?? ''),
                ...readMarkerFormat(pPr),
            };

            return Object.keys(format).length ? format : undefined;
        },
        (format) => JSON.stringify(format)
    );

const signatureOf = (levels: OutlineLevel[]) =>
    JSON.stringify(
        levels.map((level) => [
            level.type,
            level.numbering ?? null,
            level.pattern ?? level.bullet ?? null,
            level.startAt ?? null,
            level.indentAt ?? null,
            level.textIndent ?? null,
            level.headingLevel ?? null,
            level.marker ?? null,
        ])
    );

const markerSignature = (levels: OutlineLevel[]) =>
    JSON.stringify(
        levels
            .slice(0, 3)
            .map((level) => [level.type, level.numbering ?? null, level.pattern ?? level.bullet])
    );

const galleryIdFor = (levels: OutlineLevel[]): string | undefined =>
    OUTLINE_SCHEMES.find((scheme) => markerSignature(scheme.levels) == markerSignature(levels))?.id;

interface WordNumbering {
    byNumId: Map<string, OutlineScheme>;
    schemes: OutlineScheme[];
    /**
     * Levels a numbering instance restarts, from w:startOverride.
     *
     * A restart belongs to the INSTANCE, not to the shared definition: two
     * numIds on one abstractNum may restart at different points, and writing the
     * override back into the scheme would make every list using it restart too.
     */
    restartsByNumId: Map<string, Map<number, number>>;
}

export const readWordNumbering = (pkg: DocxPackage): WordNumbering => {
    const numbering = pkg.xml('word/numbering.xml');
    const doc = pkg.xml('word/document.xml');
    const byNumId = new Map<string, OutlineScheme>();
    const restartsByNumId = new Map<string, Map<number, number>>();
    const schemes: OutlineScheme[] = [];

    if (!numbering || !doc) return { byNumId, schemes, restartsByNumId };

    const abstracts = new Map<string, Element>();
    for (const abstract of Array.from(numbering.getElementsByTagNameNS(W_NS, 'abstractNum'))) {
        const id = abstract.getAttributeNS(W_NS, 'abstractNumId');
        if (id) abstracts.set(id, abstract);
    }

    const indents = modalIndents(doc);
    const markFormats = modalMarkFormats(doc, readStyleFormats(pkg.xml('word/styles.xml')));
    const bySignature = new Map<string, OutlineScheme>();
    let generated = 0;

    for (const num of Array.from(numbering.getElementsByTagNameNS(W_NS, 'num'))) {
        const numId = num.getAttributeNS(W_NS, 'numId');
        const abstractId = val(num, 'abstractNumId');
        if (!numId || !abstractId) continue;

        const abstract = abstracts.get(abstractId);
        if (!abstract) continue;

        const overrides = new Map<string, Element>();
        for (const override of Array.from(num.getElementsByTagNameNS(W_NS, 'lvlOverride'))) {
            const ilvl = override.getAttributeNS(W_NS, 'ilvl');
            if (ilvl) overrides.set(ilvl, override);
        }

        const levels: OutlineLevel[] = [];
        const restarts = new Map<number, number>();

        for (const lvl of Array.from(abstract.getElementsByTagNameNS(W_NS, 'lvl'))) {
            const ilvl = lvl.getAttributeNS(W_NS, 'ilvl') ?? String(levels.length);
            const override = overrides.get(ilvl);
            const overridden = override && child(override, 'lvl');
            const level = readLevel(
                overridden ?? lvl,
                indents.get(`${numId}:${ilvl}`),
                markFormats.get(`${numId}:${ilvl}`)
            );

            // A start override restarts THIS instance only. Folding it into the
            // level would bake it into the shared definition, so every other
            // numId built from the same abstractNum would restart with it.
            const startOverride = override && int(val(override, 'startOverride'));
            if (startOverride !== undefined) restarts.set(Number(ilvl), startOverride);

            levels.push(level);
        }

        if (restarts.size) restartsByNumId.set(numId, restarts);

        if (!levels.length) continue;

        const padded = padLevels(levels);
        const signature = signatureOf(padded);
        const existing = bySignature.get(signature);

        /*
         * Two numIds that render identically SHARE a definition — that is what
         * keeps twelve appendix lists from filling the style gallery with twelve
         * identical entries, and it is correct: a definition answers "what does
         * level 2 look like?", which really is the same for both.
         *
         * They do NOT share a sequence. Which paragraphs count together is the
         * instance, carried separately as the numId, so collapsing here no
         * longer merges the twelve `a) b) c)` runs in one sample contract into one.
         */
        if (existing) {
            byNumId.set(numId, existing);
            continue;
        }

        const galleryId = galleryIdFor(padded);
        const scheme: OutlineScheme = {
            id: galleryId ?? `word-${(generated += 1)}`,
            label: galleryId ? (OUTLINE_SCHEMES.find((s) => s.id == galleryId)!.label) : 'Imported list',
            category: padded[0].type == 'bullet' ? 'bullet' : 'number',
            preview: padded
                .slice(0, 3)
                .map((level) => (level.type == 'bullet' ? (level.bullet ?? '•') : (level.pattern ?? '')))
                .join('   '),
            levels: padded,
        };

        bySignature.set(signature, scheme);
        schemes.push(scheme);
        byNumId.set(numId, scheme);
    }

    return { byNumId, schemes, restartsByNumId };
};

/**
 * Moves the outer list's level 0 onto the inner list, for an outline Word split
 * across two numbering definitions.
 *
 * `chainOutlineLists` retags the outer headings as level 0 of the inner list so
 * that "2." and "2.1" count together. What it cannot do is carry the DEFINITION
 * they were numbered by: level 0 of the inner list is the vestigial slot the
 * headings take over, and in the reference document it describes an empty
 * placeholder — quarter-inch indents and no formatting at all — while the
 * headings' own level draws "1." in 20pt bold Century, hung two tenths of an
 * inch into the left margin like every sub-level below it.
 *
 * So the headings arrived in the editor with a default-sized number in the
 * wrong column. Only what the level LOOKS like is adopted: the marker's
 * formatting and where it hangs. The pattern, format and start stay the inner
 * list's, because those feed the shared counter that the deeper levels print
 * through `%1`, and swapping them would renumber the whole outline.
 */
export const adoptChainedLevelZero = (
    numbering: WordNumbering,
    chain: { outer: string; inner: string } | null
): void => {
    if (!chain) return;

    const outer = numbering.byNumId.get(chain.outer)?.levels[0];
    const inner = numbering.byNumId.get(chain.inner);

    if (!outer || !inner) return;

    const adopted: OutlineLevel = {
        ...inner.levels[0],
        ...(outer.indentAt === undefined ? {} : { indentAt: outer.indentAt }),
        ...(outer.textIndent === undefined ? {} : { textIndent: outer.textIndent }),
        ...(outer.marker ? { marker: outer.marker } : {}),
    };

    /*
     * A new scheme rather than a write into the old one: definitions that render
     * alike are SHARED between numIds (see the signature check above), so
     * mutating this one would move the headings' geometry onto every unrelated
     * list built from the same definition. It takes an id of its own for the
     * same reason — it is no longer the definition the other numIds describe.
     */
    const merged: OutlineScheme = {
        ...inner,
        id: `${inner.id}-outline`,
        levels: inner.levels.map((level, depth) => (depth == 0 ? adopted : level)),
    };

    numbering.byNumId.set(chain.inner, merged);

    // The original stays listed: another numId may still be built from it.
    numbering.schemes.push(merged);
};

// Headers, footers and the page background live outside word/document.xml, so
// the body converter never sees them: each running region is its own part, and
// the background is one element on the document root.

/** Word fields the editor has a token for; every other field keeps its text. */
const FIELD_TOKENS: Record<string, string> = {
    PAGE: PAGE_FIELD,
    NUMPAGES: PAGES_FIELD,
};

const tokenFor = (instruction: string | null): string | undefined =>
    FIELD_TOKENS[instruction?.trim().split(/\s+/)[0]?.toUpperCase() ?? ''];

const runAncestor = (el: Element): Element | null => {
    let node: Element | null = el;
    while (node && node.localName != 'r') node = node.parentElement;
    return node;
};

const tokenRun = (part: Document, token: string, format: Element | null): Element => {
    const run = part.createElementNS(W_NS, 'w:r');

    if (format) run.appendChild(format.cloneNode(true));

    const text = part.createElementNS(W_NS, 'w:t');
    text.setAttribute('xml:space', 'preserve');
    text.textContent = token;
    run.appendChild(text);

    return run;
};

/**
 * The runs a complex field spans, plus its instruction and the formatting Word
 * cached for the result. Returns null for a field that never terminates.
 */
const complexField = (begin: Element) => {
    const first = runAncestor(begin);
    if (!first) return null;

    const runs = [first];
    let instruction = '';
    let format: Element | null = null;
    let separated = false;

    for (let node = first.nextElementSibling; node; node = node.nextElementSibling) {
        if (node.localName != 'r') continue;

        runs.push(node);

        const type = node
            .getElementsByTagNameNS(W_NS, 'fldChar')[0]
            ?.getAttributeNS(W_NS, 'fldCharType');

        if (type == 'end') return { runs, instruction, format };
        if (type == 'separate') {
            separated = true;
            continue;
        }

        if (separated) {
            format ??= node.getElementsByTagNameNS(W_NS, 'rPr')[0] ?? null;
        } else {
            for (const instr of Array.from(node.getElementsByTagNameNS(W_NS, 'instrText'))) {
                instruction += instr.textContent ?? '';
            }
        }
    }

    return null;
};

/**
 * Swap Word's page-number fields for the editor's tokens, in place. Fields the
 * editor has no token for are left alone, so their cached result still renders.
 */
const replaceFields = (part: Document): void => {
    for (const field of Array.from(part.getElementsByTagNameNS(W_NS, 'fldSimple'))) {
        const token = tokenFor(field.getAttributeNS(W_NS, 'instr'));
        const format = field.getElementsByTagNameNS(W_NS, 'rPr')[0] ?? null;

        if (token) field.replaceWith(tokenRun(part, token, format));
    }

    for (const fldChar of Array.from(part.getElementsByTagNameNS(W_NS, 'fldChar'))) {
        if (fldChar.getAttributeNS(W_NS, 'fldCharType') != 'begin') continue;

        const field = complexField(fldChar);
        const token = field && tokenFor(field.instruction);
        if (!field || !token) continue;

        field.runs[0].replaceWith(tokenRun(part, token, field.format));
        for (const run of field.runs.slice(1)) run.remove();
    }
};

const relsPathFor = (path: string) => path.replace(/^word\/(.+)$/, 'word/_rels/$1.rels');

const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** Relationships docx-preview resolves by type, not id: the document-wide parts. */
const DOCUMENT_WIDE_PART =
    /\/(styles|stylesWithEffects|numbering|theme|fontTable|settings|webSettings)$/;

/** The part's own relationships plus the document's styles, theme, numbering and fonts, which its .rels lacks. */
const partRelationships = (pkg: DocxPackage, path: string): Uint8Array | undefined => {
    const own = pkg.text(relsPathFor(path));
    const documentRels = pkg.xml('word/_rels/document.xml.rels');
    if (!own) return pkg.parts['word/_rels/document.xml.rels'];

    const merged = new DOMParser().parseFromString(own, 'application/xml');
    const root = merged.documentElement;

    for (const rel of Array.from(documentRels?.getElementsByTagNameNS(RELS_NS, 'Relationship') ?? [])) {
        if (!DOCUMENT_WIDE_PART.test(rel.getAttribute('Type') ?? '')) continue;

        const copy = merged.importNode(rel, true) as Element;
        copy.setAttribute('Id', `kvmbDocument${rel.getAttribute('Id')}`);
        root.appendChild(copy);
    }

    return strToU8(new XMLSerializer().serializeToString(merged));
};

/**
 * Arbitrary body XML run through the flattener as if it were the document
 * (`<w:hdr>` and `<w:body>` share a content model), with `path`'s own
 * relationships so an image or link inside a header still resolves.
 */
const convertPartBody = async (
    pkg: DocxPackage,
    path: string,
    attributes: string,
    body: string,
    layoutWidthPx: number
): Promise<string> => {
    const parts: Record<string, Uint8Array> = {
        ...pkg.parts,
        'word/document.xml': strToU8(
            `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
                `<w:document ${attributes}><w:body>${body}</w:body></w:document>`
        ),
    };

    const rels = partRelationships(pkg, path);
    if (rels) parts['word/_rels/document.xml.rels'] = rels;

    try {
        const { html } = await convertDocxToHtml(new Blob([zipSync(parts)]), { layoutWidthPx });
        return html;
    } catch {
        // An empty or unreadable running part is not worth failing the import over.
        return '';
    }
};

/** A running region's flow content, and the floating objects and page watermark lifted out of it. */
interface RunningRegionImport {
    html: string;
    objects: FloatingObject[];
    watermark: WatermarkSetting | null;
}

const runningHtml = async (
    pkg: DocxPackage,
    path: string,
    layoutWidthPx: number,
    container: FloatingContainer,
    sectionId: string,
    page: PageSizeEmu
): Promise<RunningRegionImport> => {
    const part = pkg.xml(path);
    const root = part?.documentElement;
    if (!part || !root) return { html: '', objects: [], watermark: null };

    replaceFields(part);
    plantRunSpacingInPart(part);

    const watermark = extractPageWatermark(part, pkg, path, page);

    /*
     * Before the part is serialized: each floating box is taken out of the XML
     * here, so the flattener never sees one. Left in, docx-preview would render
     * it as an ordinary paragraph in the flow — which is exactly what the old
     * "text boxes were imported as ordinary paragraphs" warning was apologising
     * for.
     */
    const boxes = extractFloatingBoxes(part, container, sectionId);

    const serializer = new XMLSerializer();
    const attributes = Array.from(root.attributes)
        .map((attr) => `${attr.name}="${attr.value.replace(/"/g, '&quot;')}"`)
        .join(' ');
    const body = Array.from(root.childNodes)
        .map((node) => serializer.serializeToString(node))
        .join('');

    // Word's line heights and spacing, which the flattener cannot carry; see paragraphGeometry.ts.
    const resolve = createParagraphFormatResolver(pkg);
    const html = applyPartParagraphGeometry(
        resolveRunSpacing(await convertPartBody(pkg, path, attributes, body, layoutWidthPx)),
        Array.from(root.getElementsByTagNameNS(W_NS, 'p')),
        resolve
    );

    /*
     * One conversion per box. A box's paragraphs are ordinary flow content once
     * they are out of the shape, so they go through the same flattener as the
     * region — the alternative, a parser of our own, would drift from it.
     * Regions carry one or two boxes, so the extra passes are affordable.
     */
    const objects: FloatingObject[] = [];

    for (const box of boxes) {
        const textHtml = resolveRunSpacing(
            await convertPartBody(
                pkg,
                path,
                attributes,
                box.paragraphs.map((node) => serializer.serializeToString(node)).join(''),
                // The box's own width, not the page's: its text wrapped inside it.
                Math.max(1, Math.round(emuToPx(box.object.width)))
            )
        );

        objects.push({
            ...box.object,
            textHtml: applyPartParagraphGeometry(textHtml, box.paragraphs, resolve) || EMPTY_TEXTBOX_HTML,
        });
    }

    return { html, objects, watermark };
};

/** The page in EMU, the way round it is printed. */
const pageSizeEmu = (section: DocxSection | null | undefined): PageSizeEmu => {
    const width = section?.widthTwips ?? 11906;
    const height = section?.heightTwips ?? 16838;
    const landscape = section?.pageSetup.orientation == 'landscape';

    return { width: (landscape ? height : width) * 635, height: (landscape ? width : height) * 635 };
};

/**
 * The section whose running parts are in force at the end of the document —
 * Word's own inheritance, where a section declaring none keeps the previous
 * section's. Its geometry is what places them, so the content and the distance
 * it sits at come from the same place.
 */
const declaringSection = (sections: DocxSection[], slot: RunningSlot): DocxSection | null => {
    let inherited: DocxSection | null = null;

    for (const section of sections) {
        const declared = slot == 'header' ? section.headers : section.footers;
        if (Object.keys(declared).length) inherited = section;
    }

    return inherited;
};

export interface RunningImport {
    headerFooter: HeaderFooterState;
    /** Word's floating text boxes, as the editor's own floating layer. */
    floatingObjects: FloatingObject[];
    background: string;
    /** Word's watermarks and page-sized pictures behind the text, as the editor's watermarks. */
    watermarks: WatermarkSet;
    /** Page edge to header/footer, from the section the running regions came from. */
    headerDistance?: Twips;
    footerDistance?: Twips;
    /** Header and footer rules per Word section, still to be given their pages once laid out; see sectionRunning.ts. */
    sectionRunning?: PendingSectionRunning;
    warnings: string[];
}

/**
 * Word's page background. It only paints when `displayBackgroundShape` is set,
 * so a colour without that flag is one Word itself does not show.
 */
export const readPageBackground = (pkg: DocxPackage): string => {
    const settings = pkg.xml('word/settings.xml');
    if (!settings?.getElementsByTagNameNS(W_NS, 'displayBackgroundShape').length) return '';

    const color = pkg
        .xml('word/document.xml')
        ?.getElementsByTagNameNS(W_NS, 'background')[0]
        ?.getAttributeNS(W_NS, 'color');

    return color && color != 'auto' ? `#${color}` : '';
};

export const importRunningRegions = async (
    pkg: DocxPackage,
    sections: DocxSection[],
    layoutWidthPx: number
): Promise<RunningImport> => {
    const warnings: string[] = [];
    const slots: RunningSlot[] = ['header', 'footer'];
    const html: HeaderFooterState = { header: '', footer: '' };
    const opening = sections.at(0);
    const floatingObjects: FloatingObject[] = [];
    const distances: Pick<RunningImport, 'headerDistance' | 'footerDistance'> = {};
    // Word keeps a watermark in the header (or footer); one per kind of page.
    let mainWatermark: WatermarkSetting | null = null;
    let firstWatermark: WatermarkSetting | null = null;

    // Sections that print different things: the document's own pair is the last section's, the rest are rules.
    if (hasSectionRunning(sections)) {
        const multi = await importSectionRunning(sections, (path, index, slot) =>
            runningHtml(pkg, path, layoutWidthPx, slot, `section-${index + 1}`, pageSizeEmu(sections[index]))
        );

        for (const slot of slots) {
            const section = declaringSection(sections, slot);

            if (slot == 'header') distances.headerDistance = section?.pageSetup.headerDistance;
            else distances.footerDistance = section?.pageSetup.footerDistance;
        }

        return {
            headerFooter: { header: multi.header, footer: multi.footer },
            floatingObjects: multi.objects,
            background: readPageBackground(pkg),
            watermarks: { rules: [] },
            sectionRunning: multi.pending,
            ...distances,
            warnings,
        };
    }

    for (const slot of slots) {
        const section = declaringSection(sections, slot);
        const references = (slot == 'header' ? section?.headers : section?.footers) ?? {};
        // A first-page part prints on a title page only (the rule below), never on the pages after it.
        const path = references.default ?? references.even;

        if (path) {
            const region = await runningHtml(
                pkg,
                path,
                layoutWidthPx,
                slot,
                // The editor runs one section; an imported object keeps the
                // association even though nothing can act on it yet.
                `section-${Math.max(1, sections.indexOf(section as DocxSection) + 1)}`,
                pageSizeEmu(section)
            );

            html[slot] = region.html;
            floatingObjects.push(...region.objects);
            mainWatermark ??= region.watermark;
        }

        if (slot == 'header') distances.headerDistance = section?.pageSetup.headerDistance;
        else distances.footerDistance = section?.pageSetup.footerDistance;
    }

    // Word's "Different first page": page 1 prints its own header and footer, or none at all.
    if (opening?.titlePage) {
        const rule = createRunningRule({ spans: [{ from: 1, to: 1 }] });

        for (const slot of slots) {
            const path = (slot == 'header' ? opening.headers : opening.footers).first;
            const region = path
                ? await runningHtml(pkg, path, layoutWidthPx, slot, 'section-1', pageSizeEmu(opening))
                : { html: '', objects: [], watermark: null };

            rule[slot] = hasRunningContent(region.html) || region.objects.length ? region.html : '';
            floatingObjects.push(...region.objects.map((object) => ({ ...object, runningRule: rule.id })));
            firstWatermark ??= region.watermark;
        }

        html.rules = [rule];
    }

    // With a different first page, the main watermark starts on page 2, as the main header does.
    const watermarks = [
        ...(mainWatermark
            ? [
                  createWatermarkRule({
                      ...mainWatermark,
                      spans: opening?.titlePage ? [{ from: 2, to: null }] : [],
                  }),
              ]
            : []),
        ...(firstWatermark ? [createWatermarkRule({ ...firstWatermark, spans: [{ from: 1, to: 1 }] })] : []),
    ];

    return {
        headerFooter: html,
        floatingObjects,
        background: readPageBackground(pkg),
        watermarks: { rules: watermarks },
        ...distances,
        warnings,
    };
};

// Rebuilds imported Word list paragraphs into real editor lists.
// This restores nested numbering and continuation behavior that the raw HTML conversion loses.

const editingInfo = (scheme?: OutlineScheme) =>
    JSON.stringify(
        scheme
            ? {
                  applyListStyleFromLevel: true,
                  kvmbOutline: scheme.id,
                  kvmbOutlineDef: scheme,
              }
            : { applyListStyleFromLevel: true }
    );

const dropDeclarations = (element: Element, properties: string[]) => {
    const style = (element as HTMLElement).style;
    for (const property of properties) style.removeProperty(property);
    if (!style.length) element.removeAttribute('style');
};

/**
 * Whether a text node paints nothing: whitespace, zero-width characters, or an
 * unresolved reference anchor. Any of them can stand in front of an item's real
 * first word, and none carries the colour that word is painted in — a paragraph
 * whose comment range opens on its first letter was reaching the anchor,
 * finding no colour on it, and giving up before reaching the text itself.
 */
const paintsNothing = (text: string): boolean =>
    !withoutAnchors(text).replace(/\p{Cf}/gu, '').trim();

/**
 * The colour actually painted on the item's first text. A marker Word leaves
 * uncoloured follows the text it labels, but the importer resolves that against
 * a white page — so a document written for a dark page keeps its white text and
 * gets a black marker nobody can see.
 */
const firstTextColor = (item: Element): string | null => {
    const walker = item.ownerDocument.createTreeWalker(item, NodeFilter.SHOW_TEXT);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (paintsNothing(node.textContent ?? '')) continue;

        for (let el = node.parentElement; el && el != item; el = el.parentElement) {
            const color = el.style?.color;
            if (color) return color;
        }

        return null;
    }

    return null;
};

interface Marker {
    text: string | null;
    style: string | null;
}

const takeMarker = (paragraph: Element): Marker | null => {
    const marker = paragraph.querySelector(`[${MARKER_ATTR}]`);
    if (!marker) return null;

    const text = (marker.textContent ?? '').trim();
    const style = marker.getAttribute(MARKER_ATTR);

    marker.remove();

    return { text: text || null, style: style || null };
};

interface Entry {
    element: Element;
    level: number;
    trailing: Element[];
}

const isContinuation = (element: Element) =>
    element.tagName.toLowerCase() == 'p' && !element.hasAttribute(LIST_ID_ATTR);

/** Whether a plain paragraph sits under the item's text; body text left of it ends the list fragment, as in Word. */
const reachesTextColumn = (element: Element, scheme: OutlineScheme | undefined, depth: number) => {
    if (!scheme) return true;

    const margin = (element as HTMLElement).style.marginLeft;
    const indentPx = margin.endsWith('px') ? Number.parseFloat(margin) : margin ? Number.NaN : 0;

    return !Number.isFinite(indentPx) || indentPx >= textColumnInches(scheme, depth) * 96 - 1;
};

interface OpenLevel {
    element: HTMLElement;
    items: number;
}

type LevelCounts = number[];

/**
 * Where a level begins.
 *
 * The instance's own restart wins over the definition's start: w:startOverride
 * says "this list begins at 5" while w:start says "lists of this kind begin at
 * 5", and only the first is specific to the sequence being built.
 */
const startOf = (
    scheme: OutlineScheme | undefined,
    depth: number,
    restarts?: Map<number, number>
) =>
    restarts?.get(depth) ??
    scheme?.levels[Math.min(depth, scheme.levels.length - 1)]?.startAt ??
    1;

/* Mirrors outlineGeometry in numbering/multilevelNumbering.ts: where a level puts its text, in inches from the margin. */
const LEVEL_STEP_INCHES = 0.25;

const textColumnInches = (scheme: OutlineScheme, depth: number): number => {
    const level = scheme.levels[Math.min(depth, scheme.levels.length - 1)];
    const marker = level?.indentAt ?? LEVEL_STEP_INCHES * (depth + 1);

    return level?.textIndent ?? marker + LEVEL_STEP_INCHES;
};

/** A continuation paragraph inside a list item keeps Word's own indent, restated against the item's text column. */
const keepWordIndent = (paragraph: HTMLElement, scheme: OutlineScheme | undefined, depth: number) => {
    const own = paragraph.style.marginLeft;

    dropDeclarations(paragraph, ['margin-left', 'padding-left']);
    if (!scheme) return;

    const ownPx = own.endsWith('px') ? Number.parseFloat(own) : own ? Number.NaN : 0;
    if (!Number.isFinite(ownPx)) return;

    const offset = Math.round((ownPx - textColumnInches(scheme, depth) * 96) * 100) / 100;
    if (offset != 0) paragraph.style.marginLeft = `${offset}px`;
};

/**
 * A list for imported Word paragraphs. Word puts no space around a list: its
 * paragraphs carry their own spacing, so the browser's 1em list margins are pinned
 * to zero here rather than in the stylesheet, which would change lists people make.
 */
const createWordList = (doc: Document): HTMLOListElement => {
    const list = doc.createElement('ol');
    list.style.marginTop = '0px';
    list.style.marginBottom = '0px';
    return list;
};

const buildList = (
    entries: Entry[],
    scheme: OutlineScheme | undefined,
    doc: Document,
    counts: LevelCounts,
    instance: string,
    resumed: boolean,
    restarts?: Map<number, number>
) => {
    const first = entries[0].element;
    const root = createWordList(doc);

    root.setAttribute(EDITING_INFO_ATTR, editingInfo(scheme));
    if (scheme) root.setAttribute(OUTLINE_ATTR, scheme.id);

    // The logical sequence this fragment belongs to, and whether it starts that
    // sequence or resumes it. Word splits one outline across many fragments, so
    // this is the only thing that can tell a continuation from a fresh list.
    root.setAttribute(INSTANCE_ATTR, instance);
    if (resumed) root.setAttribute(CONTINUES_ATTR, '');

    first.parentNode?.insertBefore(root, first);

    const stack: OpenLevel[] = [{ element: root, items: 0 }];

    /*
     * Where a level that is being REOPENED has to resume.
     *
     * A run ends whenever anything that is not a list item interrupts it — a
     * table, a plain paragraph, a list with a different numId — and the document
     * then continues the same outline in a fresh <ol>. Those later runs share the
     * `counts` of the earlier ones (reviveLists keeps one LevelCounts per numId),
     * so an ancestor level must reopen at the number it had reached, NOT at its
     * start value.
     *
     * `counts[depth]` is the number the level last ISSUED, so an ancestor that is
     * merely being reopened around a deeper item resumes at exactly that; a level
     * that has never issued anything starts where the scheme says. Reading the
     * start value here instead was why "3.1.1, 3.1.2" was followed by "1.1.3"
     * after a table, and why "3.2 Application of CUP method" rendered as "1.2".
     */
    const resume = (depth: number) => counts[depth] || startOf(scheme, depth, restarts);

    for (const { element, level, trailing } of entries) {
        const depth = Math.max(0, level);

        while (stack.length > depth + 1) stack.pop();

        while (stack.length < depth + 1) {
            const nested = createWordList(doc);
            nested.setAttribute(EDITING_INFO_ATTR, editingInfo());
            nested.setAttribute('start', String(resume(stack.length)));
            stack[stack.length - 1].element.appendChild(nested);
            stack.push({ element: nested, items: 0 });
        }

        const open = stack[depth];

        if (open.items == 0) {
            counts[depth] = counts[depth] ? counts[depth] + 1 : startOf(scheme, depth, restarts);
            open.element.setAttribute('start', String(counts[depth]));
        } else {
            counts[depth] = (counts[depth] || startOf(scheme, depth, restarts) - 1) + 1;
        }

        open.items += 1;

        for (let deeper = depth + 1; deeper < counts.length; deeper++) counts[deeper] = 0;

        const marker = takeMarker(element);
        const item = doc.createElement('li');

        if (marker?.style) item.setAttribute('style', marker.style);

        // The number is painted in the item's font: Word's composed format (readLevel), not the paragraph style's.
        const composed = scheme?.levels[Math.min(depth, scheme.levels.length - 1)]?.marker;
        if (composed?.fontFamily) item.style.fontFamily = composed.fontFamily;
        if (composed?.fontSize) item.style.fontSize = composed.fontSize;

        /*
         * Word's rendered marker is deliberately NOT written to the item.
         *
         * It used to be pinned here as `list-style-type: "3.1.3 "`, which is why
         * imported lists were dead: a literal string cannot renumber, so
         * inserting a line above an item left every marker below it stale, and
         * the same string could appear twice in one document. The number is now
         * derived at render time from the instance counter seeded just above,
         * which reproduces the same markers on import and keeps them live
         * afterwards.
         *
         * The marker is still removed from the text — takeMarker() drops the
         * span — so the text never carries a literal number of its own.
         */

        element.removeAttribute(LIST_ID_ATTR);
        element.removeAttribute(LIST_LEVEL_ATTR);
        dropDeclarations(element, OWNED_BY_LIST);

        if (element.tagName.toLowerCase() == 'p') element.setAttribute('role', 'presentation');

        item.appendChild(element);

        for (const paragraph of trailing) {
            keepWordIndent(paragraph as HTMLElement, scheme, depth);
            paragraph.setAttribute('role', 'presentation');
            item.appendChild(paragraph);
        }

        pinRunsAgainstMarker(item);

        // A marker follows its text's colour unless its level states one of its own (an orange check mark in grey text).
        const painted = firstTextColor(item);
        const markerColor = composed?.textColor;

        if (painted && markerColor && pinTextColor(item, painted)) item.style.setProperty('color', markerColor);
        else if (painted) item.style.setProperty('color', painted);

        open.element.appendChild(item);
    }
};

/**
 * Pins each run of the item's text to `color` where it declares none, so the item's own colour can belong to
 * its marker. False, with nothing changed, when some text sits straight in the item with no run to carry it.
 */
const pinTextColor = (item: HTMLElement, color: string): boolean => {
    const bare: HTMLElement[] = [];
    const walker = item.ownerDocument.createTreeWalker(item, NodeFilter.SHOW_TEXT);

    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
        if (!text.textContent?.trim() || !text.parentElement) continue;

        let declared = false;
        for (let node: HTMLElement | null = text.parentElement; node && node != item; node = node.parentElement) {
            if (node.style.getPropertyValue('color')) declared = true;
        }

        if (declared) continue;
        if (text.parentElement == item) return false;

        bare.push(text.parentElement);
    }

    for (const element of bare) element.style.setProperty('color', color);

    return true;
};

/** Marker formatting the item carries that its text would otherwise inherit. Word formats each run on its own. */
const MARKER_ONLY = ['font-weight', 'font-style'] as const;
const SETS_OWN: Record<(typeof MARKER_ONLY)[number], string[]> = {
    'font-weight': ['B', 'STRONG', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'],
    'font-style': ['I', 'EM'],
};

/**
 * Pins the item's text to the weight and style it had before it moved into the item, so a bold
 * number ("V.") does not turn a plain paragraph of the item bold. A run that set neither was normal.
 */
const pinRunsAgainstMarker = (item: HTMLElement) => {
    for (const property of MARKER_ONLY) {
        if (!item.style.getPropertyValue(property)) continue;

        const walker = item.ownerDocument.createTreeWalker(item, NodeFilter.SHOW_TEXT);
        for (let text = walker.nextNode(); text; text = walker.nextNode()) {
            if (!text.textContent?.trim()) continue;

            let declared = false;
            for (let node = text.parentElement; node && node != item; node = node.parentElement) {
                if (node.style.getPropertyValue(property) || SETS_OWN[property].includes(node.tagName)) declared = true;
            }

            if (!declared && text.parentElement && text.parentElement != item) {
                text.parentElement.style.setProperty(property, 'normal');
            }
        }
    }
};

export const reviveLists = (
    html: string,
    schemes: Map<string, OutlineScheme>,
    restarts: Map<string, Map<number, number>> = new Map()
): string => {
    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const items = Array.from(doc.body.querySelectorAll(`[${LIST_ID_ATTR}]`));

    if (!items.length) return html;

    const runs: { numId: string; entries: Entry[] }[] = [];
    const parents = new Set(items.map((item) => item.parentElement).filter(Boolean) as Element[]);

    for (const parent of parents) {
        const children = Array.from(parent.children);
        let run: { numId: string; entries: Entry[] } | null = null;
        let pending: Element[] = [];

        for (const element of children) {
            const numId = element.getAttribute(LIST_ID_ATTR);

            if (numId == null) {
                const last = run?.entries[run.entries.length - 1];

                if (
                    run &&
                    isContinuation(element) &&
                    reachesTextColumn(element, schemes.get(run.numId), Math.max(0, last?.level ?? 0))
                ) {
                    pending.push(element);
                } else {
                    run = null;
                    pending = [];
                }
                continue;
            }

            const level = Number.parseInt(element.getAttribute(LIST_LEVEL_ATTR) ?? '0', 10) || 0;

            if (run && run.numId == numId) {
                run.entries[run.entries.length - 1].trailing.push(...pending);
                run.entries.push({ element, level, trailing: [] });
            } else {
                run = { numId, entries: [{ element, level, trailing: [] }] };
                runs.push(run);
            }

            pending = [];
        }
    }

    /*
     * Runs are collected per parent, and `parents` is a Set, so a document whose
     * list items live under more than one parent can produce them out of order.
     * The counters are shared across runs of the same numId, so a run numbered
     * before one that precedes it in the document would take the wrong number —
     * sort by where each run actually starts.
     */
    runs.sort((a, b) => {
        const first = a.entries[0].element;
        const second = b.entries[0].element;
        if (first == second) return 0;

        return first.compareDocumentPosition(second) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1;
    });

    /*
     * One counter per INSTANCE, not per scheme.
     *
     * The numId is the instance: fragments sharing it are one sequence and count
     * on from each other across whatever interrupted them — a table, a picture, a
     * plain paragraph — while fragments with different numIds stay independent
     * even when they render identically. one sample contract has twelve separate `a) b) c)`
     * appendix lists that share one definition and must never share a counter.
     */
    const counters = new Map<string, LevelCounts>();

    for (const run of runs) {
        const started = counters.has(run.numId);
        const counts = counters.get(run.numId) ?? [];

        buildList(
            run.entries,
            schemes.get(run.numId),
            doc,
            counts,
            run.numId,
            started,
            restarts.get(run.numId)
        );
        counters.set(run.numId, counts);
    }

    return doc.body.innerHTML;
};

// Word documents often carry their outline numbering as typed text rather than
// as real numbering, so nothing renumbers when an item is added. A run of
// paragraphs sharing one prefix — 1.1.1, 1.1.2, 1.1.3 — becomes a real list
// whose marker counts, and the typed digits are removed from the text.

/** Manual indentation that faked the list layout; the list supplies its own. */

// JS s already covers the non-breaking space Word's tab arrives as.
const NUMBERED = /^(\d+(?:\.\d+)+)\.?(?=\s|$)/;

/** A shortest run worth converting. One paragraph is not evidence of a list. */
const MIN_RUN = 2;

const BLOCKS = 'p, h1, h2, h3, h4, h5, h6';

interface Numbered {
    element: Element;
    /** The typed number, split into its parts: "1.1.2" → [1, 1, 2]. */
    parts: number[];
    /** Characters the number and its trailing tab occupy, from the text start. */
    length: number;
}

const leadingText = (element: Element): string => element.textContent ?? '';

const readNumber = (element: Element): Numbered | null => {
    const text = leadingText(element);
    const match = NUMBERED.exec(text);
    if (!match) return null;

    // Word separates the number from the text with a tab, which arrives as a
    // non-breaking space; take it with the number so the text starts clean.
    const trailing = /^\s+/.exec(text.slice(match[0].length))?.[0] ?? '';
    if (!trailing && text.length > match[0].length) return null;

    return {
        element,
        parts: match[1].split('.').map(Number),
        length: match[0].length + trailing.length,
    };
};

/** Removes `count` characters from the start of the element's text. */
const stripLeading = (element: Element, count: number): void => {
    const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    let left = count;

    for (let node = walker.nextNode(); node && left > 0; node = walker.nextNode()) {
        const text = node.textContent ?? '';
        const take = Math.min(text.length, left);

        node.textContent = text.slice(take);
        left -= take;
    }

    // Spans emptied by the strip would still occupy a caret position.
    for (const span of Array.from(element.querySelectorAll('span'))) {
        if (!span.childNodes.length) span.remove();
    }
};

const CSS_PX_PER_INCH = 96;

/** Inches from a CSS `px` declaration, or undefined when it is absent. */
const inchesOf = (declaration: string): number | undefined => {
    const px = Number.parseFloat(declaration);

    return Number.isFinite(px) ? px / CSS_PX_PER_INCH : undefined;
};

/**
 * The column Word hung this run's numbers in, read off the paragraph itself.
 *
 * `geometryOf` above reads the same two measurements from `w:ind`, but typed
 * numbering has no numbering definition to read — the indent survives only as
 * the paragraph's own CSS, where docx-preview wrote `w:ind` as a `margin-left`
 * with a negative `text-indent`: the text sits at the margin and the number
 * hangs back from it. wrapRun then drops both, because a list owns its
 * geometry, so they are taken into the scheme first. Without them the marker
 * falls back to the editor's own quarter-inch steps, which crowd "1.1.4" hard
 * against its own text instead of standing it in Word's column.
 */
const typedGeometryOf = (element: Element): Pick<OutlineLevel, 'indentAt' | 'textIndent'> => {
    const { marginLeft, textIndent } = (element as HTMLElement).style;

    const text = inchesOf(marginLeft);
    if (text == undefined) return {};

    const hanging = inchesOf(textIndent) ?? 0;

    return { indentAt: round(Math.max(0, text + hanging)), textIndent: round(text) };
};

/**
 * A one-level scheme whose marker prints the shared prefix and then counts, so
 * `1.1.1, 1.1.2` keeps reading as it did while the last part becomes live.
 *
 * `sequence` is the logical list this run belongs to, not the run itself: the
 * fragments of one interrupted outline share an id because they are one list.
 */
const schemeFor = (
    prefix: number[],
    startAt: number,
    geometry: Pick<OutlineLevel, 'indentAt' | 'textIndent'>,
    sequence: string
): OutlineScheme => {
    const label = prefix.join('.');

    return {
        id: `literal-${label}-${sequence}`,
        label: `Imported numbering ${label}`,
        category: 'number',
        preview: `${label}.${startAt}`,
        levels: [
            {
                type: 'number',
                numbering: NumberingListType.Decimal,
                pattern: `${label}.%1`,
                startAt,
                ...geometry,
            },
        ],
    };
};

const samePrefix = (a: number[], b: number[]) =>
    a.length == b.length &&
    a.length > 1 &&
    a.slice(0, -1).every((part, index) => part == b[index]);

/**
 * Consecutive siblings sharing a prefix, whose last part ascends. Anything that
 * breaks the run — other content, a jump in the sequence — ends it, so only
 * paragraphs that really read as one list are taken.
 */
const runsOf = (numbered: (Numbered | null)[]): Numbered[][] => {
    const runs: Numbered[][] = [];
    let current: Numbered[] = [];

    const flush = () => {
        if (current.length >= MIN_RUN) runs.push(current);
        current = [];
    };

    for (const entry of numbered) {
        if (!entry) {
            flush();
            continue;
        }

        const previous = current[current.length - 1];
        const follows =
            previous &&
            // Only siblings can be wrapped without moving content across the tree.
            previous.element.parentNode == entry.element.parentNode &&
            samePrefix(previous.parts, entry.parts) &&
            entry.parts[entry.parts.length - 1] > previous.parts[previous.parts.length - 1];

        if (!follows) flush();
        current.push(entry);
    }

    flush();
    return runs;
};

/** The logical list a run belongs to, and whether it opens or resumes it. */
interface Sequence {
    instance: string;
    resumed: boolean;
}

const lastPart = (entry: Numbered) => entry.parts[entry.parts.length - 1];

/**
 * Which runs are fragments of one typed outline.
 *
 * A run ends wherever anything interrupts it, so Word's "1.1.1 … 1.1.5" arrives
 * as two runs the moment a lettered sub-list sits between 1.1.3 and 1.1.4. They
 * are still one list: numbering them independently is what made 1.1.3 be
 * followed by 1.1.7, because each fragment's own start value was added on top
 * of a counter that had already run through the fragment before it.
 *
 * Two runs are joined only on the evidence that they were typed as one — the
 * same prefix, and a first number exactly one past where the previous run
 * stopped. A "1.1.x" run that starts over at 1, or one belonging to a different
 * section, opens a sequence of its own and cannot inherit a stale counter.
 */
const sequencesOf = (runs: Numbered[][]): Sequence[] => {
    const sequences: Sequence[] = [];
    let index = 0;

    runs.forEach((run, position) => {
        const previous = runs[position - 1];
        const resumes =
            !!previous &&
            samePrefix(previous[previous.length - 1].parts, run[0].parts) &&
            lastPart(run[0]) == lastPart(previous[previous.length - 1]) + 1;

        if (!resumes) index += 1;

        sequences.push({ instance: `literal-seq-${index}`, resumed: resumes });
    });

    return sequences;
};

const wrapRun = (run: Numbered[], sequence: Sequence): void => {
    const doc = run[0].element.ownerDocument;
    const parent = run[0].element.parentNode;
    if (!parent) return;

    const prefix = run[0].parts.slice(0, -1);
    const scheme = schemeFor(
        prefix,
        lastPart(run[0]),
        // Read before the loop below strips the declarations off the paragraphs.
        typedGeometryOf(run[0].element),
        sequence.instance
    );

    const list = createWordList(doc);
    list.setAttribute(EDITING_INFO_ATTR, JSON.stringify({
        applyListStyleFromLevel: true,
        kvmbOutline: scheme.id,
        kvmbOutlineDef: scheme,
    }));
    list.setAttribute(OUTLINE_ATTR, scheme.id);
    list.setAttribute('start', String(scheme.levels[0].startAt ?? 1));

    // The sequence these items count in, exactly as a real Word list records it:
    // fragments carrying one instance share one counter, and a fragment that
    // resumes says so, so its own start value is a resume point rather than a
    // second beginning.
    list.setAttribute(INSTANCE_ATTR, sequence.instance);
    if (sequence.resumed) list.setAttribute(CONTINUES_ATTR, '');

    parent.insertBefore(list, run[0].element);

    for (const entry of run) {
        stripLeading(entry.element, entry.length);

        const style = (entry.element as HTMLElement).style;
        for (const property of OWNED_BY_LIST) style.removeProperty(property);
        entry.element.setAttribute('role', 'presentation');

        const item = doc.createElement('li');
        item.appendChild(entry.element);
        list.appendChild(item);

        // Word paints a typed number in the colour of the text it was typed
        // into; the <li> is what the marker inherits from, and left alone it is
        // black — invisible on this document's dark pages. Same reason, and the
        // same remedy, as the real-list path in buildList.
        const painted = firstTextColor(item);
        if (painted) item.style.setProperty('color', painted);
    }
};

/**
 * Rewrites typed outline numbering into real lists. Returns the HTML unchanged
 * when the document has none, and the number of runs converted so the import
 * can say what it did.
 */
export const reviveLiteralNumbering = (html: string): { html: string; converted: number } => {
    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');

    // Paragraphs already inside a list carry real numbering and are left alone.
    const blocks = Array.from(doc.body.querySelectorAll(BLOCKS)).filter(
        (element) => !element.closest('li')
    );

    const runs = runsOf(blocks.map(readNumber));
    if (!runs.length) return { html, converted: 0 };

    const sequences = sequencesOf(runs);

    runs.forEach((run, index) => wrapRun(run, sequences[index]));

    return { html: doc.body.innerHTML, converted: runs.length };
};
