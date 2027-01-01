// Assemble Word export request; backend converts editor model (page setup, header/footer) to .docx
import { saveAs } from 'file-saver';

import { generateDocx as generateDocxInBrowser } from '../word/generateDocx';
import type { DocxExportMode, GenerateDocx, GenerateDocxOptions, GenerateDocxWatermark } from '../word/types';

import { PAGES_FIELD, PAGE_FIELD, runningOnPage } from '../../features/header-footer/headerFooter';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import { alignNumberBlocks, numberOnPage, sideOf, withoutPageNumber } from '../../features/page-numbers/pageNumbering';
import type { PageNumbering } from '../../features/page-numbers/pageNumbering';
import { renderFloatingLayer } from '../../features/floating/serialize';
import type { FloatingObject } from '../../features/floating/model';
import {
    hasPageBorder,
    hasWatermark,
    pageBorderEdges,
    resolvePageRule,
    resolvePageWatermarks,
    watermarkImageWidthPx,
    watermarkTextBoxPx,
} from '../../features/page-design/pageDesign';
import type { PageDesign, WatermarkRule, WatermarkSetting } from '../../features/page-design/pageDesign';
import { getPageMetrics, getPageSizeDef } from '../../features/pagination/pageGeometry';
import type { PageMetrics } from '../../features/pagination/pageGeometry';
import { prepareRunExport } from '../../features/materialize/exportPages';
import { dropUnhonouredKeeps } from './editorKeepRules';
import type { PreparedExport } from '../../features/materialize/exportPages';
import type { PageRun } from '../../features/materialize/pageRuns';
import type { MaterializedPage } from '../../features/materialize';
import type { Page } from '../../features/pagination/pageModel';
import type { Footnote } from '../../features/references/model';
import type { PageSetup, Twips } from '../../features/pagination/pageGeometry';

// Editor resolves {{page}}/{{pages}} for display; the converter turns these into
// live Word PAGE and NUMPAGES fields that repaginate with the document.
const CONVERTER_PAGE_FIELD = '{{kvmb_page_number}}';
const CONVERTER_PAGES_FIELD = '{{kvmb_total_pages}}';

const escapeHtml = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const TWIPS_PER_INCH = 1440;
const PX_PER_TWIP = 96 / TWIPS_PER_INCH;

const twipsToIn = (twips: Twips): string => `${(twips / TWIPS_PER_INCH).toFixed(4)}in`;

// Straight from the metrics, so Word puts the running regions exactly where the
// editor draws them — including the distance an imported document brought with it.
const pxToIn = (px: number): string => `${(px / PX_PER_TWIP / TWIPS_PER_INCH).toFixed(4)}in`;

// Word supports A4 and Letter as named sizes; everything else goes over as an
// explicit width/height, so Legal, A3 and custom pages keep their real size.
const namedPageSize = (setup: PageSetup): 'A4' | 'LETTER' =>
    setup.sizeId == 'letter' ? 'LETTER' : 'A4';

/** Page dimensions in twips, with orientation already applied. */
const pageDimensions = (setup: PageSetup): { width: Twips; height: Twips } => {
    const size = getPageSizeDef(setup);

    return setup.orientation == 'landscape'
        ? { width: size.height, height: size.width }
        : { width: size.width, height: size.height };
};

// The editor's typography lives on `.kvmb-ae-content`, which never reaches the
// server. These all inherit, so text the author never restyled gets a real size
// here rather than Word's own default.
const DOCUMENT_DEFAULTS_CSS =
    '.page{font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;line-height:1.4;color:#000000}';

const BORDER_DISPLAY = {
    document: 'allPages',
    firstPage: 'firstPage',
    exceptFirst: 'notFirstPage',
} as const;

const pageBordersOption = (design: PageDesign): GenerateDocxOptions['pageBorders'] => {
    const { border } = design;
    if (!hasPageBorder(border)) return undefined;

    return {
        style: border.style,
        color: border.color,
        width: border.width,
        offset: border.offset,
        edges: pageBorderEdges(border),
        display: BORDER_DISPLAY[border.applyTo],
        offsetFrom: border.measureFrom,
    };
};

const pxToPt = (px: number): number => Math.round(px * 75) / 100;

// The dialog stores a CSS stack; Word takes one family name.
const leadFamily = (stack: string): string => stack.split(',')[0].replace(/["']/g, '').trim();

// Word embeds only PNG, JPEG, GIF and BMP. A data URI is judged by its bytes (these are
// the base64 openings of their signatures), since a picked file's type comes from its name.
const WORD_PICTURE_BYTES = /^data:[^,]*;base64,(iVBORw0KGgo|\/9j\/|R0lGOD|Qk)/;
const WORD_PICTURE_PATH = /\.(png|jpe?g|gif|bmp)([?#]|$)/i;
const MAX_REDRAWN_PX = 2000;

/** The picture as one Word can embed, redrawn as PNG by the browser if need be; null if unreadable. */
const wordPicture = async (src: string): Promise<string | null> => {
    const inline = src.startsWith('data:');
    if (inline ? WORD_PICTURE_BYTES.test(src) : WORD_PICTURE_PATH.test(src)) return src;

    try {
        const image = new Image();
        image.crossOrigin = 'anonymous';
        image.src = src;
        await image.decode();

        const width = image.naturalWidth || MAX_REDRAWN_PX;
        const height = image.naturalHeight || width;
        const scale = Math.min(1, MAX_REDRAWN_PX / Math.max(width, height));
        const canvas = document.createElement('canvas');

        canvas.width = Math.max(1, Math.round(width * scale));
        canvas.height = Math.max(1, Math.round(height * scale));
        canvas.getContext('2d')?.drawImage(image, 0, 0, canvas.width, canvas.height);

        return canvas.toDataURL('image/png');
    } catch {
        // A remote picture the browser may not read can still be fetched by the converter.
        return inline ? null : src;
    }
};

/** The picture's width over its height, or null when the browser cannot read it. */
const pictureAspect = async (src: string): Promise<number | null> => {
    try {
        const image = new Image();
        image.src = src;
        await image.decode();

        return image.naturalWidth > 0 && image.naturalHeight > 0
            ? image.naturalWidth / image.naturalHeight
            : null;
    } catch {
        return null;
    }
};

/*
 * The width Word's centred, proportional picture watermark needs to match the editor's position.
 * Word has no fill, stretch or tile for a watermark: fill overhangs the page edges, a stretch keeps
 * the picture's proportions and a tile prints once, so those two are named for the author.
 */
const pictureWidthPx = async (watermark: WatermarkSetting, metrics: PageMetrics, notes: Set<string>) => {
    if (watermark.fit == 'center' || watermark.fit == 'tile') {
        if (watermark.fit == 'tile') notes.add('a tiled watermark picture (it prints once, centred)');
        return watermarkImageWidthPx(watermark, metrics);
    }

    if (watermark.fit == 'stretch') notes.add('a stretched watermark picture (it keeps its proportions)');

    const { pageWidthPx: width, pageHeightPx: height } = metrics;
    const aspect = (await pictureAspect(watermark.imageUrl)) ?? width / height;
    const wider = aspect >= width / height;
    // Fill meets the page on its shorter side and overhangs the other; fit meets the longer side.
    const matchHeight = watermark.fit == 'fill' ? wider : !wider;

    return matchHeight ? height * aspect : width;
};

/**
 * A watermark, sized as the editor draws it, or null when its picture cannot be read. The
 * converter writes it as Word's own watermark in the page's header, so Word can edit it.
 */
const watermarkOption = async (
    watermark: WatermarkSetting,
    metrics: PageMetrics,
    notes: Set<string>
): Promise<GenerateDocxWatermark | null> => {
    if (watermark.kind == 'image') {
        const imageUrl = await wordPicture(watermark.imageUrl);
        if (!imageUrl) return null;

        if (watermark.transparency > 0) notes.add('watermark picture transparency');

        return {
            kind: 'image',
            imageUrl,
            washout: watermark.washout,
            widthPt: pxToPt(await pictureWidthPx(watermark, metrics, notes)),
        };
    }

    const box = watermarkTextBoxPx(watermark, metrics);

    return {
        kind: 'text',
        text: watermark.text.trim(),
        fontFamily: leadFamily(watermark.fontFamily),
        color: watermark.color,
        semitransparent: watermark.semitransparent,
        layout: watermark.layout,
        widthPt: pxToPt(box.width),
        heightPt: pxToPt(box.height),
    };
};

/** Each watermark once, and the index into them each page carries as `data-watermark`. */
const pageWatermarks = async (rules: (WatermarkRule | null)[], metrics: PageMetrics) => {
    const used = [...new Set(rules.filter((rule): rule is WatermarkRule => rule != null))];
    const notes = new Set<string>();
    const options = await Promise.all(used.map((rule) => watermarkOption(rule, metrics, notes)));
    const kept = used.filter((_, index) => options[index] != null);

    return {
        watermarks: options.filter((option): option is GenerateDocxWatermark => option != null),
        indexes: rules.map((rule) => (rule ? kept.indexOf(rule) : -1)),
        unreadable: kept.length < used.length,
        notes: [...notes],
    };
};

const watermarkAttr = (index: number | undefined): string =>
    index != undefined && index >= 0 ? ` data-watermark="${index}"` : '';

const toConverterFields = (html: string) =>
    html
        .split(PAGE_FIELD)
        .join(CONVERTER_PAGE_FIELD)
        .split(PAGES_FIELD)
        .join(CONVERTER_PAGES_FIELD);

/**
 * The header or footer that prints on one page, with its floating layer appended as
 * `div[data-kvmb-floating]` markers the converter turns into Word drawings. Footnotes are Word's
 * own (see `footnoteDefinitions`), never footer rows.
 */
/** Which page's side the number is set for: the page's own, or the odd or even page every section carries. */
type NumberVariant = 'printed' | 'odd' | 'even';

/** The running region's markup as Word gets it: the page's number left to a field, or taken out where none prints. */
const numberedHtml = (
    html: string,
    numbering: PageNumbering | undefined,
    pageIndex: number,
    pageCount: number,
    variant: NumberVariant
): string => {
    const value = numberOnPage(numbering, pageIndex, pageCount);

    if (value === null) return withoutPageNumber(html);
    if (!numbering || numbering.sides == 'none' || !html.includes(PAGE_FIELD)) return html;

    const parity = variant == 'printed' ? value : variant == 'odd' ? 1 : 2;

    return alignNumberBlocks(html, sideOf(numbering.sides, parity));
};

const runningMarkup = (
    slot: RunningSlot,
    headerFooter: HeaderFooterState,
    floatingObjects: readonly FloatingObject[],
    pageIndex: number,
    pageCount: number,
    variant: NumberVariant = 'printed'
) => {
    const { html, rule } = runningOnPage(headerFooter, slot, pageIndex, pageCount);
    const layer = renderFloatingLayer(floatingObjects, slot, rule);
    const body = html.trim()
        ? toConverterFields(numberedHtml(html, headerFooter.numbering, pageIndex, pageCount, variant))
        : '';

    return body || layer ? `<div class="${slot}">${body}${layer}</div>` : '';
};

/** A header and a footer, as markup. */
interface RunningPair {
    header: string;
    footer: string;
}

/**
 * What prints in a page's margins: a Word section can vary it only on its first page. Numbering that
 * puts odd and even pages on opposite sides adds the even pages' own pair, so a section reads the same
 * on every page and Word alternates it.
 */
interface PageRunning extends RunningPair {
    watermark: number;
    even?: RunningPair;
    /** What the page itself prints, which a section's different first page carries. */
    printed?: RunningPair;
}

const sameRunning = (a: PageRunning, b: PageRunning) =>
    a.header == b.header &&
    a.footer == b.footer &&
    a.watermark == b.watermark &&
    a.even?.header == b.even?.header &&
    a.even?.footer == b.even?.footer;

/** A run of pages Word lays out as one section, and its running regions. */
export interface WordSection extends PageRun {
    running: PageRunning;
    /** The section's first page, when it prints something else: Word's "Different first page". */
    first: PageRunning | null;
}

/**
 * The fewest Word sections that reproduce every page's running regions. A page's regions open a
 * new section only when they change, and a section's first page may differ from the rest of it.
 * Page boundaries inside a section are left to Word, which finds them from the same geometry.
 */
export const wordSections = (pages: readonly PageRunning[]): WordSection[] => {
    const sections: WordSection[] = [];

    for (let from = 0; from < pages.length; ) {
        const first = pages[from];
        const running = pages[from + 1] ?? first;
        let to = from + 1;

        while (to < pages.length && sameRunning(pages[to], running)) to += 1;

        sections.push({ from, to: to - 1, running, first: sameRunning(first, running) ? null : first });
        from = to;
    }

    return sections;
};

const variantRunning = (variant: 'first' | 'even', slot: RunningSlot, markup: string) =>
    markup
        ? markup.replace(`<div class="${slot}">`, `<div class="${slot}" data-running="${variant}">`)
        : `<div class="${slot}" data-running="${variant}"></div>`;

/** The page numbering a section's page div asks of Word: where its count restarts and how it is written. */
const numberingAttrs = (numbering: PageNumbering | undefined, section: PageRun): string => {
    if (!numbering) return '';

    const at = numbering.from - 1;
    const restarts = at >= section.from && at <= section.to;
    const start = numbering.start - (at - section.from);

    return (
        (restarts && (start != 1 || section.from != 0) ? ` data-page-number-start="${start}"` : '') +
        (numbering.style != 'decimal' ? ` data-page-number-format="${numbering.style}"` : '')
    );
};

/**
 * Every note's text, keyed by the id its references carry, as one block after
 * the pages.
 *
 * The converter reads it into real Word footnotes and removes it before walking
 * the pages, so it never becomes body content. It sits outside every `div.page`
 * for the same reason: a page div is what the converter turns into a Word
 * section.
 *
 * Ordered by sequence so Word's numbering — which counts references in document
 * order — lands on the same note the editor showed.
 */
const footnoteDefinitions = (footnotesByPage: Footnote[][]): string => {
    const notes = footnotesByPage
        .flat()
        .slice()
        .sort((a, b) => a.sequence - b.sequence);

    if (notes.length == 0) return '';

    return (
        '<div class="document-footnotes">' +
        notes
            .map(
                (note) =>
                    `<div class="document-footnote" data-footnote-id="${escapeHtml(note.id)}">` +
                    `${escapeHtml(note.text)}</div>`
            )
            .join('') +
        '</div>'
    );
};

/**
 * The editor's footnote index, which is bookkeeping rather than body content.
 *
 * `<section class="footnotes">` holds every note's text so it round-trips
 * through a save and reload. On screen and in the PDF it is invisible —
 * styles/report-editor.css clips it to a single pixel — and the notes the reader sees
 * are drawn per page from the page model.
 *
 * Word has no such stylesheet. The converter met an ordinary `<ol>` at the end
 * of the document and made an ordinary numbered list of it, so every note in the
 * document turned up a second time, stacked on the last page. It goes here,
 * before the converter ever sees it; `footnoteDefinitions` sends the same text
 * in the shape the converter turns into real Word footnotes.
 */
const FOOTNOTE_INDEX_SELECTOR = 'section.footnotes, .footnotes[data-footnotes]';

const withoutFootnoteIndex = (html: string): string => {
    // Cheap guard: almost every page has no index to strip, and parsing each
    // page of a long document would cost more than the export itself.
    if (!html.includes('footnotes')) return html;

    const holder = document.createElement('div');
    holder.innerHTML = html;

    const sections = Array.from(holder.querySelectorAll(FOOTNOTE_INDEX_SELECTOR));
    if (sections.length == 0) return html;

    for (const section of sections) section.remove();

    return holder.innerHTML;
};

/**
 * One `div.page` holding the whole body.
 *
 * The converter makes a Word section per page div, so a single page means Word
 * repaginates the document itself and the document's header/footer repeats on
 * every page; page rules need the pages, see buildPaginatedExportHtml.
 */
export const buildExportHtml = (
    bodyHtml: string,
    headerFooter: HeaderFooterState,
    floatingObjects: readonly FloatingObject[] = [],
    watermarkIndex?: number
): string => {
    const own = { header: headerFooter.header, footer: headerFooter.footer };

    const numbered = numberingAttrs(headerFooter.numbering, { from: 0, to: 0 });

    return (
        `<div class="page"${watermarkAttr(watermarkIndex)}${numbered}>${runningMarkup('header', own, floatingObjects, 0, 1)}` +
        `${withoutFootnoteIndex(bodyHtml)}${runningMarkup('footer', own, floatingObjects, 0, 1)}</div>`
    );
};

/**
 * One `div.page` per Word section (see wordSections), each holding that run of pages' body,
 * whole, with the section's header and footer and, when its first page differs, that page's own.
 *
 * The converter turns every page div into a Word section with SectionType.NEXT_PAGE; inside one,
 * Word paginates. The page breaks Word then finds are the editor's own because the content goes
 * over with the geometry the editor laid it out by, and the author's page breaks go over as
 * Word's. Only a section boundary is a forced break, and it falls where the editor's pages do.
 */
export const buildSectionExportHtml = ({
    sections,
    pages,
    footnotesByPage,
    numbering,
}: {
    sections: readonly WordSection[];
    /** One materialized page per section, from prepareRunExport. */
    pages: readonly MaterializedPage[];
    footnotesByPage: Footnote[][];
    numbering?: PageNumbering;
}): string =>
    sections
        .map((section, index) => {
            const { running, first } = section;
            const printed = first && (first.printed ?? first);

            return (
                `<div class="page" data-page="${section.from + 1}"${watermarkAttr(running.watermark)}` +
                `${first && first.watermark >= 0 ? ` data-first-watermark="${first.watermark}"` : ''}` +
                `${numberingAttrs(numbering, section)}>` +
                running.header +
                running.footer +
                (running.even
                    ? variantRunning('even', 'header', running.even.header) +
                      variantRunning('even', 'footer', running.even.footer)
                    : '') +
                (printed
                    ? variantRunning('first', 'header', printed.header) + variantRunning('first', 'footer', printed.footer)
                    : '') +
                withoutFootnoteIndex(pages[index].element.innerHTML) +
                '</div>'
            );
        })
        .join('') + footnoteDefinitions(footnotesByPage);

/**
 * Page setup and design → the converter's options. Geometry goes over
 * explicitly rather than as a preset, so Word cannot infer any of it wrongly.
 */
const buildExportOptions = (
    setup: PageSetup,
    design: PageDesign,
    fileName: string,
    /** The canvas's own metrics, running-region reserve included. */
    effective?: PageMetrics,
    exportMode: DocxExportMode = 'standard'
): GenerateDocxOptions => {
    const { width, height } = pageDimensions(setup);
    const metrics = effective ?? getPageMetrics(setup);
    const pageBorders = pageBordersOption(design);

    return {
        fileName,
        exportMode,
        pageSize: namedPageSize(setup),
        orientation: setup.orientation,
        pageWidth: twipsToIn(width),
        pageHeight: twipsToIn(height),
        // Top and bottom carry the running-region reserve; only they can grow.
        margins: {
            top: pxToIn(metrics.marginTopPx),
            right: twipsToIn(setup.margins.right),
            bottom: pxToIn(metrics.marginBottomPx),
            left: twipsToIn(setup.margins.left),
        },
        headerDistance: pxToIn(metrics.headerDistancePx),
        footerDistance: pxToIn(metrics.footerDistancePx),
        // Must match DEFAULT_SEGMENT_FORMAT: anything the author never restyled
        // carries no inline font, so the document default is what Word renders.
        defaultFont: 'Calibri',
        defaultFontSizePt: 11,
        compact: false, // Editor styles are inline; converter must preserve them, not apply Word compaction
        paraSpacingAfterPt: 0,
        // The report templates' own look would repaint this document's tables and
        // float its header images; an editor document comes out as authored.
        templateTheme: false,
        ...(design.background ? { pageBackground: design.background } : {}),
        ...(pageBorders ? { pageBorders } : {}),
        includeWarnings: true,
    };
};

interface ExportWordArgs {
    /** Converts the assembled request to a .docx; the in-browser converter by default. */
    generateDocx?: GenerateDocx;
    /** Editor HTML, already free of pagination artefacts. */
    html: string;
    headerFooter: HeaderFooterState;
    /** The floating layer, sent as markers the converter turns into anchors. */
    floatingObjects?: readonly FloatingObject[];
    pageSetup: PageSetup;
    pageDesign: PageDesign;
    /** Stylesheets to resolve class-based styling against. */
    css?: string[];
    fileName?: string;
    /**
     * The live content and its settled page model. Given them, the request carries one page div
     * per Word section (see wordSections), materialized from the same model as the PDF. Without
     * them the whole body goes over as one page and its header and footer print on every page.
     */
    layout?: { content: HTMLElement; pages: readonly Page[] } | null;
    metrics?: PageMetrics;
    footnotesByPage?: Footnote[][];
    /** Defaults to `standard`. See DocxExportMode. */
    exportMode?: DocxExportMode;
    /** False builds the file without saving it to the user's machine. Defaults to true. */
    download?: boolean;
}

interface ExportWordResult {
    /** Page decoration Word has no equivalent for, named for the author. */
    notes: string[];
    /** The sections as materialized, with whatever could not be cut exactly; null when unpaginated. */
    fidelity: PreparedExport | null;
    /** The generated file and the name it was saved under. */
    blob: Blob;
    fileName: string;
}

/** What the editor can draw but a .docx cannot carry. */
const unsupportedDesign = (marks: { unreadable: boolean; notes: string[] }): string[] => [
    ...(marks.unreadable ? ['a watermark picture that could not be read'] : []),
    ...marks.notes,
];

export const exportWord = async ({
    generateDocx = generateDocxInBrowser,
    html,
    headerFooter,
    floatingObjects = [],
    pageSetup,
    pageDesign,
    css,
    fileName = 'document.docx',
    layout,
    metrics,
    footnotesByPage,
    exportMode = 'standard',
    download = true,
}: ExportWordArgs): Promise<ExportWordResult> => {
    const paged = layout && layout.pages.length > 0 ? layout.pages : null;
    // Unpaginated, Word lays out the pages itself, so only a whole-document watermark can follow.
    const marks = await pageWatermarks(
        paged
            ? resolvePageWatermarks(pageDesign.watermarks, paged.length)
            : [
                  resolvePageRule(
                      pageDesign.watermarks.rules,
                      (rule) => hasWatermark(rule) && !rule.spans.length,
                      0,
                      1
                  ),
              ],
        metrics ?? getPageMetrics(pageSetup)
    );

    const options: GenerateDocxOptions = {
        ...buildExportOptions(pageSetup, pageDesign, fileName, metrics, exportMode),
        ...(marks.watermarks.length ? { watermarks: marks.watermarks } : {}),
    };

    const opposite = headerFooter.numbering?.sides != undefined && headerFooter.numbering.sides != 'none';
    const sections =
        layout && paged
            ? wordSections(
                  paged.map((_, index) => {
                      const markup = (variant: NumberVariant): RunningPair => ({
                          header: runningMarkup('header', headerFooter, floatingObjects, index, paged.length, variant),
                          footer: runningMarkup('footer', headerFooter, floatingObjects, index, paged.length, variant),
                      });
                      const printed = markup('printed');

                      return {
                          ...(opposite ? markup('odd') : printed),
                          watermark: marks.indexes[index] ?? -1,
                          printed,
                          ...(opposite ? { even: markup('even') } : {}),
                      };
                  })
              )
            : null;

    const prepared =
        layout && sections
            ? prepareRunExport({
                  content: layout.content,
                  pages: layout.pages,
                  runs: sections,
                  adjustClone: (copies) => dropUnhonouredKeeps(copies, layout.content, layout.pages),
              })
            : null;

    const paginated =
        sections && prepared
            ? buildSectionExportHtml({
                  sections,
                  pages: prepared.pages,
                  footnotesByPage: footnotesByPage ?? [],
                  numbering: headerFooter.numbering,
              })
            : null;

    const blob = await generateDocx({
        html: paginated ?? buildExportHtml(html, headerFooter, floatingObjects, marks.indexes[0]),
        // Host sheets go last so they can override the editor's own defaults.
        css: [DOCUMENT_DEFAULTS_CSS, ...(css ?? [])],
        options,
    });

    const savedAs = options.fileName ?? fileName;
    if (download) saveAs(blob, savedAs);

    return { notes: unsupportedDesign(marks), fidelity: prepared, blob, fileName: savedAs };
};
