/*
 * Node-only helpers: build .docx files on a server and put Gotenberg behind your own route.
 * Needs the optional peers `jsdom` and `undici`.
 */
import { JSDOM } from 'jsdom';

import { convertHtmlToPdf } from '../../export/pdf/gotenberg';
import type { GotenbergOptions } from '../../export/pdf/gotenberg';
import type { PdfRequest } from '../../export/pdf/types';
import { DOCX_MIME, PDF_MIME } from '../../utils/files';
import { renderDocxRequest } from '../../export/word/renderRequest';
import type { ConversionWarning } from '../../export/word/sanitize';
import type { GenerateDocxRequest } from '../../export/word/types';
import { sanitizeEditorHtml } from './htmlSanitizer';
import { ImageResolver } from './imageResolver';
import type { ImageResolverLimits } from './imageResolver';

export { convertHtmlToPdf, convertOfficeToPdf } from '../../export/pdf/gotenberg';
export type { GotenbergOptions } from '../../export/pdf/gotenberg';
export type { PdfRequest } from '../../export/pdf/types';
export type { GenerateDocxRequest } from '../../export/word/types';
export { sanitizeEditorHtml } from './htmlSanitizer';

export interface DocxFile {
    bytes: Uint8Array;
    warnings: (ConversionWarning | { type: 'IMAGES_SKIPPED'; detail: string })[];
}

/** HTML to .docx in Node. Remote pictures are fetched with private addresses blocked and size, time and count capped. */
export const generateDocxFile = async (
    request: GenerateDocxRequest,
    imageLimits: Partial<ImageResolverLimits> = {}
): Promise<DocxFile> => {
    const images = new ImageResolver();
    const pending = images.createRequest(imageLimits);

    const { bytes, warnings } = await renderDocxRequest(request, {
        document: new JSDOM('<!doctype html><body></body>').window.document,
        loadImage: (src) => images.load(src, pending),
    });

    return {
        bytes,
        warnings: pending.skipped
            ? [...warnings, { type: 'IMAGES_SKIPPED', detail: `${pending.skipped} remote image(s) not loaded` }]
            : warnings,
    };
};

/** An editor document to PDF, with scripts and remote references removed before Gotenberg sees it. */
export const renderPdfFile = (request: PdfRequest, gotenberg: GotenbergOptions): Promise<Blob> =>
    convertHtmlToPdf({ ...request, html: sanitizeEditorHtml(request.html).html }, gotenberg);

export interface ExportHandlerOptions {
    gotenberg: GotenbergOptions;
    /** Largest request body accepted, in bytes. Defaults to 50 MB: pictures travel inside the document. */
    maxBodyBytes?: number;
    /** Return false to refuse a request with 401. The handler has no access control of its own. */
    authorize?(request: Request): boolean | Promise<boolean>;
}

const failure = (status: number, error: string) => Response.json({ error }, { status });

const isPositive = (value: unknown): value is number => typeof value == 'number' && Number.isFinite(value) && value > 0;

const readBody = async (request: Request, limit: number): Promise<string | null> => {
    if (Number(request.headers.get('content-length') ?? 0) > limit) return null;
    if (!request.body) return '';

    const chunks: Uint8Array[] = [];
    let size = 0;

    for await (const chunk of request.body as unknown as AsyncIterable<Uint8Array>) {
        size += chunk.length;
        if (size > limit) return null;
        chunks.push(chunk);
    }

    return Buffer.concat(chunks).toString('utf8');
};

/**
 * A web-standard `Request => Response` handler for Next.js, Hono, Bun and the like.
 * `POST …/pdf` takes a PdfRequest, `POST …/docx` a GenerateDocxRequest.
 */
export const createExportHandler =
    ({ gotenberg, maxBodyBytes = 50 * 1024 * 1024, authorize }: ExportHandlerOptions) =>
    async (request: Request): Promise<Response> => {
        if (request.method != 'POST') return failure(405, 'Use POST.');
        if (authorize && !(await authorize(request))) return failure(401, 'Not allowed.');

        const kind = new URL(request.url).pathname.split('/').filter(Boolean).pop();
        if (kind != 'pdf' && kind != 'docx') return failure(404, 'Unknown export.');

        const text = await readBody(request, maxBodyBytes);
        if (text === null) return failure(413, 'The document is too large.');

        let body: Partial<PdfRequest & GenerateDocxRequest>;
        try {
            body = JSON.parse(text);
        } catch {
            return failure(400, 'The request is not valid JSON.');
        }

        if (!body || typeof body.html != 'string' || !body.html.trim()) return failure(400, '`html` is required.');

        try {
            if (kind == 'docx') {
                const { bytes } = await generateDocxFile({ html: body.html, css: body.css, options: body.options });
                return new Response(bytes as BodyInit, { headers: { 'content-type': DOCX_MIME } });
            }

            const { page } = body;
            if (!page || !isPositive(page.pageWidthPx) || !isPositive(page.pageHeightPx)) {
                return failure(400, '`page.pageWidthPx` and `page.pageHeightPx` are required.');
            }

            const pdf = await renderPdfFile({ html: body.html, page }, gotenberg);
            return new Response(pdf, { headers: { 'content-type': PDF_MIME } });
        } catch (error) {
            return failure(502, error instanceof Error ? error.message : 'The export failed.');
        }
    };
