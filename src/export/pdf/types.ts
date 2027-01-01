import type { PdfPageOptions } from '../document/exportPdf';

/** A complete HTML document whose every sheet is one page, and the page box it was laid out for. */
export interface PdfRequest {
    html: string;
    page: PdfPageOptions;
    fileName?: string;
}

/** Turns a request into a PDF file. */
export type RenderPdf = (request: PdfRequest) => Promise<Blob>;
