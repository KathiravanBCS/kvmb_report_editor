/*
 * PDF through Gotenberg (https://gotenberg.dev), a headless Chromium and LibreOffice in a container.
 * Plain fetch and FormData, so it runs in Node and in the browser alike.
 */
import { PDF_MIME } from '../../utils/files';
import type { PdfRequest, RenderPdf } from './types';

export interface GotenbergOptions {
    /** Base URL of the Gotenberg service, e.g. `http://localhost:3000`. */
    url: string;
    /** Sent with every request, e.g. an Authorization header for a service behind basic auth. */
    headers?: Record<string, string>;
    timeoutMs?: number;
    fetch?: typeof fetch;
}

const PX_PER_INCH = 96;
const inches = (px: number): string => (px / PX_PER_INCH).toFixed(4);

const post = async (route: string, form: FormData, options: GotenbergOptions): Promise<Blob> => {
    const { url, headers, timeoutMs = 60_000, fetch: send = fetch } = options;
    let response: Response;

    try {
        response = await send(`${url.replace(/\/+$/, '')}${route}`, {
            method: 'POST',
            body: form,
            headers,
            signal: AbortSignal.timeout(timeoutMs),
        });
    } catch (error) {
        const reason = error instanceof Error ? error.message : String(error);
        throw new Error(`Gotenberg could not be reached: ${reason}`);
    }

    if (!response.ok) {
        const detail = (await response.text().catch(() => '')).trim().slice(0, 300);
        throw new Error(`Gotenberg refused the document (HTTP ${response.status})${detail ? `: ${detail}` : ''}`);
    }

    return new Blob([await response.arrayBuffer()], { type: PDF_MIME });
};

/** A paginated editor document to PDF. Every sheet draws its own margins, so the page has none. */
export const convertHtmlToPdf = (request: PdfRequest, options: GotenbergOptions): Promise<Blob> => {
    const { html, page } = request;
    const form = new FormData();

    form.append('files', new Blob([html], { type: 'text/html' }), 'index.html');

    const fields: Record<string, string> = {
        paperWidth: inches(page.pageWidthPx),
        paperHeight: inches(page.pageHeightPx),
        marginTop: '0',
        marginBottom: '0',
        marginLeft: '0',
        marginRight: '0',
        // The box already has the orientation applied.
        landscape: 'false',
        printBackground: 'true',
        emulatedMediaType: 'screen',
        waitDelay: '500ms',
    };
    for (const [name, value] of Object.entries(fields)) form.append(name, value);

    return post('/forms/chromium/convert/html', form, options);
};

/** An Office file (.docx, .xlsx) to PDF through Gotenberg's LibreOffice route. */
export const convertOfficeToPdf = (file: Blob, fileName: string, options: GotenbergOptions): Promise<Blob> => {
    const form = new FormData();
    form.append('files', file, fileName);

    return post('/forms/libreoffice/convert', form, options);
};

/**
 * A renderer that talks to Gotenberg directly. Gotenberg sends no CORS headers of its own, so in a
 * browser this needs a same-origin proxy in front of it; see `createServerRenderer` for the usual setup.
 */
export const createGotenbergRenderer =
    (options: GotenbergOptions): RenderPdf =>
    (request) =>
        convertHtmlToPdf(request, options);

export interface ServerRendererOptions {
    /** Extra request headers, e.g. a bearer token; a function is asked for them on every request. */
    headers?: Record<string, string> | (() => Record<string, string> | Promise<Record<string, string>>);
    credentials?: RequestCredentials;
}

/** A renderer that posts the document as JSON to your own route (see `createExportHandler` in `/server`). */
export const createServerRenderer =
    (url: string, { headers, credentials }: ServerRendererOptions = {}): RenderPdf =>
    async (request) => {
        const response = await fetch(url, {
            method: 'POST',
            credentials,
            headers: { 'content-type': 'application/json', ...(typeof headers == 'function' ? await headers() : headers) },
            body: JSON.stringify(request),
        });

        if (!response.ok) {
            const body = (await response.json().catch(() => null)) as { error?: string } | null;
            throw new Error(body?.error ?? `The PDF service answered with HTTP ${response.status}.`);
        }

        return response.blob();
    };
