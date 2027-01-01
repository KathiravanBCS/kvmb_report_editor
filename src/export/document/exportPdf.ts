// The document a PDF is rendered from.
import editorCss from '../../styles/report-editor.css?inline';

import {
    RUNNING_SLOTS,
    hasRunningContent,
    runningHtmls,
    runningOnPage,
} from '../../features/header-footer/headerFooter';
import { resolvePageFields } from '../../features/page-numbers/pageNumbering';
import { renderFloatingLayer } from '../../features/floating/serialize';
import { hasObjectsIn } from '../../features/floating/model';
import type { FloatingObject } from '../../features/floating/model';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import {
    cssImageUrl,
    hasPageBorder,
    hasWatermark,
    pageBorderEdges,
    pageBorderInset,
    pageBorderAppliesTo,
    watermarkFontSizePx,
    watermarkPictureLayout,
    watermarkPictureOpacity,
} from '../../features/page-design/pageDesign';
import type { PageDesign, WatermarkSetting } from '../../features/page-design/pageDesign';
import type { PageMetrics } from '../../features/pagination/pageGeometry';
import type { Footnote } from '../../features/references/model';
import {
    buildFontFaceCss,
    collectFontFamilies,
    fontUrlsFor,
    unembeddableFamilies,
} from '../../features/fonts/fontEmbedding';
import type { MaterializedPage } from '../../features/materialize';

/** Opacity the canvas paints a faded watermark at; mirrored for print. */
const SEMITRANSPARENT_ALPHA = 0.35;

const escapeHtml = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const px = (value: number): string => `${Math.round(value * 1000) / 1000}px`;

/** CSS declarations from a record, skipping anything unset. */
const styleAttr = (declarations: Record<string, string | number | undefined>): string => {
    const body = Object.entries(declarations)
        .filter(([, value]) => value !== undefined && value !== '')
        .map(([property, value]) => `${property}:${value}`)
        .join(';');

    return body ? ` style="${escapeHtml(body)}"` : '';
};

const isInlinable = (url: string): boolean =>
    !!url && !url.startsWith('data:') && !url.startsWith('#');

const toDataUri = async (url: string): Promise<string | null> => {
    try {
        const response = await fetch(url);
        if (!response.ok) return null;

        const blob = await response.blob();

        return await new Promise<string | null>((resolve) => {
            const reader = new FileReader();
            reader.onloadend = () => resolve(typeof reader.result == 'string' ? reader.result : null);
            reader.onerror = () => resolve(null);
            reader.readAsDataURL(blob);
        });
    } catch {
        return null;
    }
};

/**
 * Every image the document references, as a data URI — the renderer has no route back to this app,
 * so an unresolved URL would go silently missing.
 */
export const inlineAssets = async (urls: string[]): Promise<Map<string, string>> => {
    const wanted = [...new Set(urls.filter(isInlinable))];
    const resolved = await Promise.all(wanted.map(toDataUri));

    const map = new Map<string, string>();
    wanted.forEach((url, index) => {
        const dataUri = resolved[index];
        if (dataUri) map.set(url, dataUri);
    });

    return map;
};

/** The body box: the page less its top and bottom margins. */
const bodyHeightPx = (metrics: PageMetrics): number =>
    metrics.pageHeightPx - metrics.marginTopPx - metrics.marginBottomPx;

const rewriteImages = (clone: HTMLElement, assets: Map<string, string>): void => {
    for (const image of Array.from(clone.querySelectorAll('img'))) {
        const source = image.getAttribute('src') ?? '';
        const inlined = assets.get(source);
        if (inlined) image.setAttribute('src', inlined);

        image.removeAttribute('srcset');
    }
};

/** One `background-image` rule per distinct picture, so a watermark on every page embeds it once. */
class PictureSheet {
    private readonly classes = new Map<string, string>();

    classFor(source: string): string {
        const existing = this.classes.get(source);
        if (existing) return existing;

        const name = `kvmb-ae-wm-picture-${this.classes.size}`;
        this.classes.set(source, name);
        return name;
    }

    css(): string {
        return Array.from(this.classes)
            .map(([source, name]) => `.${name}{background-image:${cssImageUrl(source)}}`)
            .join('\n');
    }
}

const watermarkMarkup = (
    watermark: WatermarkSetting | null,
    metrics: PageMetrics,
    assets: Map<string, string>,
    pictures: PictureSheet
): string => {
    if (!watermark || !hasWatermark(watermark)) return '';

    const picture = watermark.kind == 'image';
    const faded = picture ? watermark.washout : watermark.semitransparent;
    const opacity = (faded ? SEMITRANSPARENT_ALPHA : 1) * (picture ? watermarkPictureOpacity(watermark) : 1);
    const layer = `<div class="kvmb-ae-watermark"${styleAttr({ opacity })}>`;

    if (!picture) {
        const inner = styleAttr({
            'font-family': watermark.fontFamily,
            'font-size': px(watermarkFontSizePx(watermark, metrics)),
            color: watermark.color,
            transform: watermark.layout == 'diagonal' ? 'rotate(-45deg)' : undefined,
        });

        return `${layer}<span class="kvmb-ae-watermark-text"${inner}>${escapeHtml(watermark.text)}</span></div>`;
    }

    const image = pictures.classFor(assets.get(watermark.imageUrl) ?? watermark.imageUrl);
    const washout = watermark.washout ? ' kvmb-ae-watermark-washout' : '';
    const layout = watermarkPictureLayout(watermark);

    return `${layer}<div class="kvmb-ae-watermark-picture${washout} ${image}"${styleAttr({
        'background-repeat': String(layout.backgroundRepeat),
        'background-position': String(layout.backgroundPosition),
        'background-size': String(layout.backgroundSize),
    })}></div></div>`;
};

const borderMarkup = (design: PageDesign, metrics: PageMetrics, pageIndex: number): string => {
    const { border } = design;
    if (!hasPageBorder(border) || !pageBorderAppliesTo(border, pageIndex)) return '';

    const edges = pageBorderEdges(border);
    const inset = pageBorderInset(border, metrics);
    const line = `${border.width}pt ${border.style} ${border.color}`;

    return `<div class="kvmb-ae-page-border"${styleAttr({
        top: px(inset.top),
        right: px(inset.right),
        bottom: px(inset.bottom),
        left: px(inset.left),
        'border-top': edges.top ? line : undefined,
        'border-right': edges.right ? line : undefined,
        'border-bottom': edges.bottom ? line : undefined,
        'border-left': edges.left ? line : undefined,
        'box-shadow': border.setting == 'shadow' ? `3px 3px 0 ${border.color}` : undefined,
    })}></div>`;
};

/** Kept in step with the canvas band in PageLayers.tsx, note structure included. */
const footnoteBandMarkup = (footnotes: Footnote[]): string => {
    if (footnotes.length == 0) return '';

    const items = footnotes
        .map(
            (footnote) =>
                '<p class="kvmb-ae-footnote-item">' +
                `<sup class="kvmb-ae-footnote-number">${footnote.sequence}</sup>` +
                `${escapeHtml(footnote.text)}</p>`
        )
        .join('');

    return (
        '<div class="kvmb-ae-footnote-band"><div class="kvmb-ae-footnote-rule"></div>' +
        `${items}</div>`
    );
};

// Metric-compatible stand-ins for the Office fonts the renderer may not have.
const LOCAL_FONT_CSS = `
@font-face { font-family: 'Calibri'; src: local('Carlito'), local('Calibri'); }
@font-face { font-family: 'Cambria'; src: local('Caladea'), local('Cambria'); }
@font-face { font-family: 'Arial'; src: local('Liberation Sans'), local('Arial'); }
@font-face { font-family: 'Times New Roman'; src: local('Liberation Serif'), local('Times New Roman'); }
@font-face { font-family: 'Courier New'; src: local('Liberation Mono'), local('Courier New'); }
`.trim();

/** A sheet's own header or footer, where the canvas draws it, with that page's fields filled in. */
const runningMarkup = (
    slot: RunningSlot,
    headerFooter: HeaderFooterState,
    floatingObjects: readonly FloatingObject[],
    metrics: PageMetrics,
    assets: Map<string, string>,
    pageIndex: number,
    pageCount: number
): string => {
    const { html, rule } = runningOnPage(headerFooter, slot, pageIndex, pageCount);
    if (!hasRunningContent(html) && !hasObjectsIn(floatingObjects, slot, rule)) return '';

    let body =
        resolvePageFields(html, headerFooter.numbering, pageIndex, pageCount) +
        renderFloatingLayer(floatingObjects, slot, rule);

    for (const [url, dataUri] of assets) {
        body = body.split(`"${url}"`).join(`"${dataUri}"`).split(`'${url}'`).join(`'${dataUri}'`);
    }

    return `<div class="kvmb-ae-running kvmb-ae-running-${slot}"${styleAttr({
        left: px(metrics.marginLeftPx),
        right: px(metrics.marginRightPx),
        ...(slot == 'header'
            ? { top: px(metrics.headerDistancePx) }
            : { bottom: px(metrics.footerDistancePx) }),
    })}>${body}</div>`;
};

/**
 * Image URLs referenced by the running regions' markup — the floating layer included, since a box
 * may hold a picture and the renderer cannot fetch one.
 */
const runningImageUrls = (
    headerFooter: HeaderFooterState,
    floatingObjects: readonly FloatingObject[]
): string[] =>
    [...runningHtmls(headerFooter), ...floatingObjects.map((object) => object.textHtml)].flatMap((html) =>
        [...html.matchAll(/<img[^>]+src=["']([^"']+)["']/gi)].map((match) => match[1])
    );

/** The paginated path's arguments: pages instead of a content element. */
export interface BuildPagedPdfDocumentArgs {
    pages: MaterializedPage[];
    metrics: PageMetrics;
    headerFooter: HeaderFooterState;
    floatingObjects?: readonly FloatingObject[];
    design: PageDesign;
    watermarks: (WatermarkSetting | null)[];
    footnotesByPage: Footnote[][];
    css?: string[];
    title?: string;
    landscape?: boolean;
}

/** Page geometry the renderer needs alongside the document. Each sheet draws its own margins. */
export interface PdfPageOptions {
    pageWidthPx: number;
    pageHeightPx: number;
    landscape: boolean;
}

/** Everything one render needs: the document, whose every sheet is a whole page, and the page. */
export interface PdfDocument {
    html: string;
    page: PdfPageOptions;
    blockers: string[];
    fontWarnings: string[];
}

// Print overrides.
const PRINT_CSS = `
${LOCAL_FONT_CSS}

html, body {
    margin: 0;
    padding: 0;
    background: transparent;
}

* { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }

/* A printed page is the sheet; it needs no edge, shadow or gutter of its own. */
.kvmb-ae-sheet { border: 0 !important; box-shadow: none !important; }
.kvmb-ae-gap-mask, .kvmb-ae-gutter, .kvmb-ae-guides { display: none !important; }

/* Running regions are chrome on screen and content on paper. */
.kvmb-ae-running { user-select: auto; }

.kvmb-ae-doc { position: relative; overflow: hidden; }

/*
 * Only the content layer of a flowed document is lifted out of flow. A
 * materialized page carries the same class — it *is* the content — and taking
 * that box out of flow would collapse it to the height of its text, so the page
 * would paint its background and border around the words rather than around the
 * sheet.
 */
.kvmb-ae-doc > .kvmb-ae-content { position: absolute; left: 0; right: 0; top: 0; }
`;

// Print rules for a materialized document. A sheet is a whole page, stacked as the canvas stacks
// it: page colour, watermark, body, then border and running regions.
const pagedCss = (metrics: PageMetrics): string => `
.kvmb-ae-pdf-sheet {
    box-sizing: border-box;
    position: relative;
    isolation: isolate;
    width: ${px(metrics.pageWidthPx)};
    height: ${px(metrics.pageHeightPx)};
    padding-top: ${px(metrics.marginTopPx)};
    overflow: hidden;
    break-after: page;
    page-break-after: always;
}

/* The last sheet must not push an empty page out behind it. */
.kvmb-ae-pdf-sheet:last-child { break-after: auto; page-break-after: auto; }

.kvmb-ae-pdf-sheet > .page {
    box-sizing: border-box;
    position: relative;
    z-index: 2;
    width: ${px(metrics.pageWidthPx)};
    height: ${px(bodyHeightPx(metrics))};
    padding: 0 ${px(metrics.marginRightPx)} 0 ${px(metrics.marginLeftPx)};
    overflow: hidden;
}

.kvmb-ae-pdf-sheet > .kvmb-ae-page-border,
.kvmb-ae-pdf-sheet > .kvmb-ae-running { z-index: 3; }
`;

/** A standalone HTML document built from already-materialized pages. */
export const buildPagedPdfDocument = async ({
    pages,
    metrics,
    headerFooter,
    floatingObjects = [],
    design,
    watermarks,
    footnotesByPage,
    css = [],
    title = 'Document',
    landscape = false,
}: BuildPagedPdfDocumentArgs): Promise<PdfDocument> => {

    const holder = pages[0]?.element.ownerDocument.createElement('div');
    if (!holder) throw new Error('Cannot build a PDF from zero pages.');

    const sheets = pages.map((page) => page.element.cloneNode(true) as HTMLElement);
    for (const sheet of sheets) holder.appendChild(sheet);

    const families = collectFontFamilies(holder, [
        editorCss,
        ...css,
        ...runningHtmls(headerFooter),
        ...floatingObjects.map((object) => object.textHtml),
    ]);

    const assets = await inlineAssets([
        ...Array.from(holder.querySelectorAll('img')).map((image) => image.getAttribute('src') ?? ''),
        ...watermarks.map((watermark) => watermark?.imageUrl ?? ''),
        ...runningImageUrls(headerFooter, floatingObjects),
        ...fontUrlsFor(families),
    ]);

    rewriteImages(holder, assets);

    const fontFaceCss = buildFontFaceCss(families, assets);
    const missingFonts = unembeddableFamilies(families);

    const pictureSheet = new PictureSheet();

    const body = sheets
        .map((sheet, index) => {
            const notes = footnotesByPage[index] ?? [];

            if (notes.length > 0) {
                sheet.insertAdjacentHTML(
                    'beforeend',
                    `<div class="kvmb-ae-footer-stack"${styleAttr({
                        left: px(metrics.marginLeftPx),
                        right: px(metrics.marginRightPx),
                        bottom: '0px',
                    })}>${footnoteBandMarkup(notes)}</div>`
                );
            }

            return (
                `<div class="kvmb-ae-pdf-sheet"${styleAttr({
                    'background-color': design.background || undefined,
                })}>` +
                watermarkMarkup(watermarks[index] ?? null, metrics, assets, pictureSheet) +
                sheet.outerHTML +
                borderMarkup(design, metrics, index) +
                RUNNING_SLOTS.map((slot) =>
                    runningMarkup(
                        slot,
                        headerFooter,
                        floatingObjects,
                        metrics,
                        assets,
                        index,
                        sheets.length
                    )
                ).join('') +
                '</div>'
            );
        })
        .join('');

    const stylesheets = [
        fontFaceCss,
        editorCss,
        PRINT_CSS,
        pagedCss(metrics),
        ...css,
        pictureSheet.css(),
    ]
        .filter((sheet) => sheet !== '')
        .map((sheet) => `<style>${sheet}</style>`)
        .join('\n');

    const html =
        '<!doctype html><html><head><meta charset="utf-8">' +
        `<title>${escapeHtml(title)}</title>${stylesheets}</head><body>` +
        body +
        '</body></html>';

    return {
        html,
        blockers: [],
        fontWarnings: missingFonts,
        page: {
            pageWidthPx: metrics.pageWidthPx,
            pageHeightPx: metrics.pageHeightPx,
            landscape,
        },
    };
};

