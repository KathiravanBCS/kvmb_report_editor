/** Longest side, in px, a picture keeps: ~200 dpi across an A4 sheet. */
export const MAX_PICTURE_EDGE = 2000;
export const MAX_PAGE_PICTURE_EDGE = 2400;

/** Pictures already lighter than this, and within the edge limit, are left alone. */
const SKIP_BELOW_BYTES = 250_000;
const JPEG_QUALITY = 0.85;
/** Formats that must keep their bytes: vectors and animations do not survive a canvas. */
const UNTOUCHED_TYPES = ['image/svg+xml', 'image/gif'];

const hasTransparency = (ctx: CanvasRenderingContext2D, width: number, height: number): boolean => {
    const { data } = ctx.getImageData(0, 0, width, height);

    for (let i = 3; i < data.length; i += 4) {
        if (data[i] < 255) return true;
    }

    return false;
};

const canvasToBlob = (canvas: HTMLCanvasElement, type: string, quality?: number): Promise<Blob | null> =>
    new Promise((resolve) => canvas.toBlob(resolve, type, quality));

/**
 * Shrinks a picked picture to a size that suits a printed page: scales it down to maxEdge and
 * re-encodes it (JPEG, or PNG when it has transparency). Returns the original when it is
 * already light, cannot be decoded, or would not get smaller.
 */
export const compressImage = async (file: File, maxEdge = MAX_PICTURE_EDGE): Promise<File> => {
    if (!file.type.startsWith('image/') || UNTOUCHED_TYPES.includes(file.type)) return file;

    let bitmap: ImageBitmap;
    try {
        bitmap = await createImageBitmap(file);
    } catch {
        return file;
    }

    try {
        const scale = Math.min(1, maxEdge / Math.max(bitmap.width, bitmap.height));
        if (scale == 1 && file.size <= SKIP_BELOW_BYTES) return file;

        const width = Math.max(1, Math.round(bitmap.width * scale));
        const height = Math.max(1, Math.round(bitmap.height * scale));
        const canvas = document.createElement('canvas');
        canvas.width = width;
        canvas.height = height;

        const ctx = canvas.getContext('2d');
        if (!ctx) return file;

        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(bitmap, 0, 0, width, height);

        const keepsAlpha = file.type != 'image/jpeg' && hasTransparency(ctx, width, height);
        const type = keepsAlpha ? 'image/png' : 'image/jpeg';

        if (!keepsAlpha) {
            // JPEG has no alpha: flatten onto white so a transparent edge does not turn black.
            ctx.globalCompositeOperation = 'destination-over';
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, width, height);
        }

        const blob = await canvasToBlob(canvas, type, JPEG_QUALITY);
        if (!blob || blob.size >= file.size) return file;

        const extension = keepsAlpha ? 'png' : 'jpg';
        const name = file.name.replace(/\.[^./\\]+$/, '') || 'image';

        return new File([blob], `${name}.${extension}`, { type, lastModified: file.lastModified });
    } finally {
        bitmap.close();
    }
};
