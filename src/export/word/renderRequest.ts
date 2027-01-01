/*
 * GenerateDocxRequest to .docx bytes, over any DOM. The browser and Node entry points differ only in
 * the document they parse into and the image loader they hand over.
 */
import { CSSEngine, cssLengthToTwips, parseHtml, renderDocx } from './engine/html-to-docx.js';
import type { LoadedImageBytes, MarginBox } from './engine/html-to-docx.js';
import { sanitizeForWord } from './sanitize';
import type { ConversionWarning } from './sanitize';
import type { GenerateDocxOptions, GenerateDocxRequest } from './types';

export interface RenderEnvironment {
    /** An inert document (no browsing context), so parsing the markup loads and runs nothing. */
    document: Document;
    loadImage(src: string): Promise<LoadedImageBytes | null>;
}

export interface RenderedDocx {
    bytes: Uint8Array;
    warnings: ConversionWarning[];
}

const pageSizeKey = ({ pageSize, orientation }: GenerateDocxOptions): string =>
    `${pageSize?.toLowerCase() == 'letter' ? 'letter' : 'a4'}_${orientation == 'landscape' ? 'landscape' : 'portrait'}`;

const pageSizeTwips = ({ pageWidth, pageHeight }: GenerateDocxOptions) => {
    const width = pageWidth ? cssLengthToTwips(pageWidth) : null;
    const height = pageHeight ? cssLengthToTwips(pageHeight) : null;

    return width && height && width > 0 && height > 0 ? { width, height } : null;
};

const marginsOf = ({ margins, marginPreset = 'normal' }: GenerateDocxOptions): string | MarginBox =>
    margins && Object.values(margins).some(Boolean) ? { ...margins, preset: marginPreset } : marginPreset;

export const renderDocxRequest = async (
    { html, css = [], options = {} }: GenerateDocxRequest,
    { document, loadImage }: RenderEnvironment
): Promise<RenderedDocx> => {
    if (!html.trim()) throw new Error('There is no content to export.');

    const engine = new CSSEngine();
    const root = parseHtml(html, document);
    const warnings: ConversionWarning[] = [];

    for (const style of Array.from(root.querySelectorAll('style'))) engine.addSheet(style.textContent ?? '');
    for (const sheet of css) engine.addSheet(sheet);

    sanitizeForWord(root, warnings);

    // The engine has the CSS already; left in the tree, it would print as body text.
    for (const element of Array.from(root.querySelectorAll('style, title'))) element.remove();

    // Word has no <wbr>, and one inside {{client_name}} would split the placeholder over two runs,
    // where mail-merge tools no longer find it.
    for (const element of Array.from(root.querySelectorAll('wbr'))) element.remove();
    root.normalize();

    const bytes = await renderDocx(root, engine, {
        defaultFont: options.defaultFont ?? 'Calibri',
        defaultFontSizePt: options.defaultFontSizePt ?? 11,
        pageSize: pageSizeKey(options),
        pageSizeTwips: pageSizeTwips(options),
        margins: marginsOf(options),
        pageClass: options.pageClass ?? 'page',
        pageNumberStart: options.pageNumberStart ?? 1,
        exportMode: options.exportMode ?? 'standard',
        compact: options.compact ?? false,
        paraSpacingAfterPt: options.paraSpacingAfterPt ?? 0,
        flatMargins: options.flatMargins ?? false,
        headerDistance: options.headerDistance ?? null,
        footerDistance: options.footerDistance ?? null,
        pageBorders: options.pageBorders ?? null,
        pageBackground: options.pageBackground ?? null,
        watermarks: options.watermarks ?? [],
        templateTheme: options.templateTheme ?? false,
        loadImage,
    });

    return { bytes, warnings };
};
