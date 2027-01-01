/*
 * The whole document as one downloadable file, paginated: a `.page` per page,
 * each carrying its own header, content, footnotes and footer.
 *
 * This is the readable artifact, not the Word converter payload. Both are now
 * paginated (see buildPaginatedExportHtml), but they split differently: Word
 * takes flow content, so a block goes to the page it starts on and never
 * repeats; here a block is clipped onto every page it crosses, which is what
 * the reader sees on screen.
 *
 * Content is not re-laid-out. The live editor DOM has already been paginated, so
 * each block's position is read once and reproduced absolutely inside the page
 * whose body box it falls in. A block straddling a boundary is placed on both
 * pages and clipped by each, which is exactly what the reader sees on screen.
 */
import { hasRunningContent, runningHtmls, runningOnPage } from '../../features/header-footer/headerFooter';
import { resolvePageFields } from '../../features/page-numbers/pageNumbering';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import { renderFloatingLayer } from '../../features/floating/serialize';
import type { FloatingObject } from '../../features/floating/model';
import { inlineAssets } from './exportPdf';
import { inlineBlockImages, measurePlacedBlocks } from '../../features/pagination/pageSplit';
import { COLUMN_CSS } from '../../features/page-layout/columnFormat';
import type { PlacedBlock } from '../../features/pagination/pageSplit';
import { getContentTop } from '../../features/pagination/pageGeometry';
import type { PageMetrics } from '../../features/pagination/pageGeometry';
import type { Footnote } from '../../features/references/model';

const px = (value: number): string => `${Math.round(value * 100) / 100}px`;

const escapeHtml = (value: string): string =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const runningMarkup = (
    headerFooter: HeaderFooterState,
    slot: RunningSlot,
    pageIndex: number,
    pageCount: number,
    assets: Map<string, string>,
    floatingObjects: readonly FloatingObject[]
): string => {
    // The page's own header or footer, drawn from the model, so a region holding nothing but a
    // floating box is still a region this file has to carry.
    const { html, rule } = runningOnPage(headerFooter, slot, pageIndex, pageCount);
    const layer = renderFloatingLayer(floatingObjects, slot, rule);

    if (!hasRunningContent(html) && !layer) return '';

    let body = resolvePageFields(html, headerFooter.numbering, pageIndex, pageCount);

    for (const [url, dataUri] of assets) {
        body = body.split(`"${url}"`).join(`"${dataUri}"`).split(`'${url}'`).join(`'${dataUri}'`);
    }

    return `<div class="page-${slot}">${body}${layer}</div>`;
};

const footnotesMarkup = (footnotes: Footnote[]): string => {
    if (footnotes.length == 0) return '';

    const items = footnotes
        .map(
            (footnote) =>
                '<p class="page-footnote">' +
                `<sup class="page-footnote-number">${footnote.sequence}</sup>` +
                `${escapeHtml(footnote.text)}</p>`
        )
        .join('');

    return `<div class="page-footnotes"><div class="page-footnote-rule"></div>${items}</div>`;
};

const buildStyles = (metrics: PageMetrics, bodyHeight: number): string =>
    [
        `@page{size:${px(metrics.pageWidthPx)} ${px(metrics.pageHeightPx)};margin:0}`,
        'html,body{margin:0;padding:0;background:#f4f4f5}',
        '.document{margin:0 auto;width:' + px(metrics.pageWidthPx) + '}',
        '.page{position:relative;box-sizing:border-box;overflow:hidden;background:#fff;' +
            `width:${px(metrics.pageWidthPx)};height:${px(metrics.pageHeightPx)};` +
            `margin:0 auto ${px(metrics.gapPx)};box-shadow:0 1px 4px rgba(0,0,0,.25)}`,
        '.page:last-child{margin-bottom:0}',
        COLUMN_CSS,
        `.page-header{position:absolute;top:${px(metrics.headerDistancePx)};` +
            `left:${px(metrics.marginLeftPx)};right:${px(metrics.marginRightPx)}}`,
        `.page-footer{position:absolute;bottom:${px(metrics.footerDistancePx)};` +
            `left:${px(metrics.marginLeftPx)};right:${px(metrics.marginRightPx)}}`,
        // The body box. Overflow is clipped so a block straddling the boundary
        // shows only the part that belongs to this page.
        `.page-content{position:absolute;overflow:hidden;top:${px(metrics.marginTopPx)};` +
            `left:${px(metrics.marginLeftPx)};width:${px(metrics.contentWidthPx)};` +
            `height:${px(bodyHeight)}}`,
        // Positioned, not flowed: the position each block already has is exact,
        // and reproducing it avoids margin collapsing changing the layout.
        '.page-block{position:absolute;left:0;width:100%;margin:0}',
        `.page-footnotes{position:absolute;left:${px(metrics.marginLeftPx)};` +
            `right:${px(metrics.marginRightPx)};` +
            `bottom:${px(metrics.marginBottomPx - metrics.footerDistancePx + 4)};` +
            'font-size:9pt;line-height:1.3}',
        '.page-footnote-rule{border-top:1px solid #000;width:33%;margin:0 0 4px}',
        '.page-footnote{margin:0 0 2px}',
        '.page-footnote-number{vertical-align:super;font-size:.8em;margin-right:3px}',
        'table{border-collapse:collapse}',
        'hr{height:0;border-right:0;border-bottom:0;border-left:0;background:none}',
        'img{max-width:100%}',
        // A body picture set "In front of text": out of the line, its margins the offset from its anchor.
        'img[data-kvmb-wrap="front"]{position:absolute;max-width:none;z-index:2}',
        '@media print{html,body{background:#fff}' +
            '.page{margin:0;box-shadow:none;break-after:page;page-break-after:always}' +
            '.page:last-child{break-after:auto;page-break-after:auto}}',
        // Matches DEFAULT_SEGMENT_FORMAT: text the author never restyled carries
        // no inline font, so the document default is what shows here.
        '.page{font-family:Calibri,Arial,Helvetica,sans-serif;font-size:11pt;' +
            'line-height:1.4;color:#000}',
    ].join('\n');

export interface CompleteHtmlArgs {
    /** The live, paginated content element. Cloned; never mutated. */
    content: HTMLElement;
    metrics: PageMetrics;
    pageCount: number;
    headerFooter: HeaderFooterState;
    floatingObjects?: readonly FloatingObject[];
    /** Footnotes per page, in the order the band lists them. */
    footnotesByPage: Footnote[][];
    title?: string;
}

/**
 * A standalone, paginated HTML document. Async because every image is inlined
 * as a data URI first — the file has to render on its own once downloaded.
 */
export const buildCompleteHtml = async ({
    content,
    metrics,
    pageCount,
    headerFooter,
    floatingObjects = [],
    footnotesByPage,
    title = 'Document',
}: CompleteHtmlArgs): Promise<string> => {
    const total = Math.max(1, pageCount);

    const assets = await inlineAssets([
        ...Array.from(content.querySelectorAll('img')).map(
            (image) => image.getAttribute('src') ?? ''
        ),
        ...[...runningHtmls(headerFooter), ...floatingObjects.map((object) => object.textHtml)].flatMap(
            (html) =>
            [...html.matchAll(/<img[^>]+src=["']([^"']+)["']/gi)].map((match) => match[1])
        ),
    ]);

    const blocks: PlacedBlock[] = measurePlacedBlocks(content);
    for (const block of blocks) inlineBlockImages(block.element, assets);
    const bodyHeight = metrics.usableHeightPx;

    const pages: string[] = [];

    for (let index = 0; index < total; index += 1) {
        const boxTop = getContentTop(index, metrics);
        const boxBottom = boxTop + bodyHeight;

        const placed = blocks
            .filter((block) => block.top < boxBottom && block.top + block.height > boxTop)
            .map(
                (block) =>
                    `<div class="page-block" style="top:${px(block.top - boxTop)}">${block.element.outerHTML}</div>`
            )
            .join('');

        pages.push(
            `<div class="page" data-page-number="${index + 1}">` +
                runningMarkup(headerFooter, 'header', index, total, assets, floatingObjects) +
                `<div class="page-content">${placed}</div>` +
                footnotesMarkup(footnotesByPage[index] ?? []) +
                runningMarkup(headerFooter, 'footer', index, total, assets, floatingObjects) +
                '</div>'
        );
    }

    /*
     * The spacer offsets live in custom properties on the content root, and the
     * line-band spacers inside a block still resolve against them. Carrying the
     * root's style attribute onto the wrapper keeps those blocks laid out here
     * exactly as they are on the canvas.
     */
    const rootStyle = content.getAttribute('style') ?? '';
    const vars = rootStyle
        .split(';')
        .filter((declaration) => declaration.trim().startsWith('--'))
        .join(';');

    return (
        '<!doctype html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n' +
        `<title>${escapeHtml(title)}</title>\n` +
        `<style>\n${buildStyles(metrics, bodyHeight)}\n</style>\n</head>\n<body>\n` +
        `<div class="document"${vars ? ` style="${escapeHtml(vars)}"` : ''}>\n` +
        `${pages.join('\n')}\n</div>\n</body>\n</html>`
    );
};
