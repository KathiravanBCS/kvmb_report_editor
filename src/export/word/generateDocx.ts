/** HTML to .docx in the browser; no server involved. */
import { DOCX_MIME } from '../../utils/files';
import type { LoadedImageBytes } from './engine/html-to-docx.js';
import type { GenerateDocx } from './types';

/** What Word can embed as it is; anything else the browser can draw is redrawn as PNG. */
const WORD_MIME = /^image\/(png|jpe?g|gif|bmp)$/;
const MAX_REDRAWN_PX = 2400;

const redrawAsPng = async (blob: Blob): Promise<Blob | null> => {
    const url = URL.createObjectURL(blob);

    try {
        const image = new Image();
        image.src = url;
        await image.decode();

        const width = image.naturalWidth || 800;
        const height = image.naturalHeight || width;
        const scale = Math.min(1, MAX_REDRAWN_PX / Math.max(width, height));
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(width * scale));
        canvas.height = Math.max(1, Math.round(height * scale));
        canvas.getContext('2d')?.drawImage(image, 0, 0, canvas.width, canvas.height);

        return await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    } catch {
        return null;
    } finally {
        URL.revokeObjectURL(url);
    }
};

const loadImage = async (src: string): Promise<LoadedImageBytes | null> => {
    try {
        const response = await fetch(src);
        if (!response.ok) return null;

        const original = await response.blob();
        const usable = WORD_MIME.test(original.type) ? original : await redrawAsPng(original);

        return usable ? { data: new Uint8Array(await usable.arrayBuffer()), mime: usable.type } : null;
    } catch {
        // A picture the browser may not read (CORS) is left out rather than failing the document.
        return null;
    }
};

export const generateDocx: GenerateDocx = async (request) => {
    // Large, and only needed once someone exports.
    const { renderDocxRequest } = await import('./renderRequest');
    const cache = new Map<string, Promise<LoadedImageBytes | null>>();

    const { bytes } = await renderDocxRequest(request, {
        document: document.implementation.createHTMLDocument(''),
        loadImage: (src) => {
            const loading = cache.get(src) ?? loadImage(src);
            cache.set(src, loading);
            return loading;
        },
    });

    return new Blob([bytes as BlobPart], { type: DOCX_MIME });
};
