/*
 * Word often stores a pasted picture, a letterhead logo above all, as a Windows metafile (EMF)
 * that does nothing but draw one bitmap. Browsers cannot show an EMF, but the bitmap inside is
 * ordinary pixels, so it is lifted out here and written back into the package as a PNG before the
 * document is rendered. A metafile that draws anything else (lines, paths, text) is vector art and
 * stays as it was, for the importer's existing "blank area" fallback and note.
 */
import { strFromU8, strToU8 } from 'fflate';

import type { DocxPackage } from './wordDocument';

// Metafile records (MS-EMF 2.3).
const EMR_EOF = 14;
const EMR_BITBLT = 76;
const EMR_STRETCHBLT = 77;
const EMR_STRETCHDIBITS = 81;

/** Records that put something on the page other than a bitmap. One of these means vector art. */
const DRAWING_RECORDS = new Set([
    2, 3, 4, 5, 6, 7, 8, 42, 43, 44, 45, 46, 47, 54, 55, 56, 57, 62, 63, 64, 83, 84, 85, 86, 87, 88, 89, 90, 91,
    92, 93,
]);

const BI_RGB = 0;
const BI_BITFIELDS = 3;
const BI_JPEG = 4;
const BI_PNG = 5;

/** The longer side of a converted picture, in pixels. A 1000-dpi scan of a logo gains nothing from its size. */
const MAX_SIDE_PX = 2000;

interface Bitmap {
    width: number;
    height: number;
    /** RGBA, top row first. */
    pixels: Uint8ClampedArray;
}

interface Encoded {
    mime: string;
    bytes: Uint8Array;
}

interface BlitRecord {
    infoOffset: number;
    infoSize: number;
    bitsOffset: number;
    bitsSize: number;
    sourceX: number;
    sourceY: number;
    sourceWidth: number;
    sourceHeight: number;
}

const maskShift = (mask: number): { shift: number; max: number } => {
    if (!mask) return { shift: 0, max: 0 };

    let shift = 0;
    while (!((mask >>> shift) & 1)) shift++;

    let bits = 0;
    while (shift + bits < 32 && (mask >>> (shift + bits)) & 1) bits++;

    return { shift, max: 2 ** bits - 1 };
};

/** A device-independent bitmap (BITMAPINFO plus its bits) as RGBA, or an embedded JPEG/PNG as it is. */
const decodeDib = (info: DataView, bits: Uint8Array): Bitmap | Encoded | null => {
    const headerSize = info.getUint32(0, true);
    if (headerSize < 40) return null;

    const width = info.getInt32(4, true);
    const rawHeight = info.getInt32(8, true);
    const bitCount = info.getUint16(14, true);
    const compression = info.getUint32(16, true);
    const colorsUsed = info.getUint32(32, true);
    const height = Math.abs(rawHeight);
    const bottomUp = rawHeight > 0;

    if (compression == BI_JPEG) return { mime: 'image/jpeg', bytes: bits };
    if (compression == BI_PNG) return { mime: 'image/png', bytes: bits };
    if (width <= 0 || height <= 0 || width * height > 120_000_000) return null;
    if (compression != BI_RGB && compression != BI_BITFIELDS) return null;
    if (![1, 4, 8, 16, 24, 32].includes(bitCount)) return null;

    // The bits must really hold the pixels the header claims before anything that size is allocated.
    const stride = Math.floor((width * bitCount + 31) / 32) * 4;
    if (bits.byteLength < stride * height) return null;

    const pixels = new Uint8ClampedArray(width * height * 4);
    const view = new DataView(bits.buffer, bits.byteOffset, bits.byteLength);

    // A palette sits right after the header; bit fields are three masks in its place.
    const paletteAt = headerSize;
    const palette: number[][] = [];
    let masks = [0, 0, 0, 0];

    if (bitCount <= 8) {
        const count = colorsUsed || 2 ** bitCount;
        for (let i = 0; i < count && paletteAt + i * 4 + 3 < info.byteLength; i++) {
            palette.push([info.getUint8(paletteAt + i * 4 + 2), info.getUint8(paletteAt + i * 4 + 1), info.getUint8(paletteAt + i * 4)]);
        }
    } else if (compression == BI_BITFIELDS) {
        masks = [0, 4, 8, 12].map((o) => (paletteAt + o + 3 < info.byteLength ? info.getUint32(paletteAt + o, true) : 0));
        if (headerSize >= 56) masks[3] = info.getUint32(52, true);
    } else if (bitCount == 16) {
        masks = [0x7c00, 0x03e0, 0x001f, 0];
    } else if (bitCount == 32) {
        masks = [0x00ff0000, 0x0000ff00, 0x000000ff, 0];
    }

    const [red, green, blue, alpha] = masks.map(maskShift);
    let anyAlpha = false;

    for (let y = 0; y < height; y++) {
        const row = (bottomUp ? height - 1 - y : y) * stride;

        for (let x = 0; x < width; x++) {
            const out = (y * width + x) * 4;
            let r = 0;
            let g = 0;
            let b = 0;
            let a = 255;

            if (bitCount == 24) {
                const at = row + x * 3;
                b = bits[at];
                g = bits[at + 1];
                r = bits[at + 2];
            } else if (bitCount == 32) {
                const value = view.getUint32(row + x * 4, true);
                const channel = (m: { shift: number; max: number }) => (m.max ? Math.round((((value >>> m.shift) & m.max) / m.max) * 255) : 0);
                r = channel(red);
                g = channel(green);
                b = channel(blue);
                if (alpha.max) {
                    a = channel(alpha);
                    if (a) anyAlpha = true;
                }
            } else if (bitCount == 16) {
                const value = view.getUint16(row + x * 2, true);
                const channel = (m: { shift: number; max: number }) => (m.max ? Math.round((((value >>> m.shift) & m.max) / m.max) * 255) : 0);
                r = channel(red);
                g = channel(green);
                b = channel(blue);
            } else if (bitCount == 8 || bitCount == 4 || bitCount == 1) {
                const perByte = 8 / bitCount;
                const byte = bits[row + Math.floor(x / perByte)];
                const index = (byte >> (8 - bitCount * ((x % perByte) + 1))) & (2 ** bitCount - 1);
                [r, g, b] = palette[index] ?? [0, 0, 0];
            } else {
                return null;
            }

            pixels[out] = r;
            pixels[out + 1] = g;
            pixels[out + 2] = b;
            pixels[out + 3] = a;
        }
    }

    // A 32-bit bitmap with an alpha channel that is all zero has none: it is opaque.
    if (bitCount == 32 && alpha.max && !anyAlpha) for (let i = 3; i < pixels.length; i += 4) pixels[i] = 255;

    return { width, height, pixels };
};

/** The one bitmap a metafile draws, or null when it draws anything else. */
const bitmapOf = (emf: Uint8Array): Bitmap | Encoded | null => {
    if (emf.byteLength < 88) return null;

    const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
    if (view.getUint32(0, true) != 1 || view.getUint32(40, true) != 0x464d4520 /* " EMF" */) return null;

    let blit: (BlitRecord & { at: number }) | null = null;

    for (let at = 0; at + 8 <= emf.byteLength; ) {
        const type = view.getUint32(at, true);
        const size = view.getUint32(at + 4, true);
        if (size < 8 || at + size > emf.byteLength) break;
        if (type == EMR_EOF) break;

        if (DRAWING_RECORDS.has(type)) return null;

        if (type == EMR_STRETCHDIBITS || type == EMR_BITBLT || type == EMR_STRETCHBLT) {
            if (blit) return null;

            if (type == EMR_STRETCHDIBITS) {
                blit = {
                    at,
                    sourceX: view.getInt32(at + 32, true),
                    sourceY: view.getInt32(at + 36, true),
                    sourceWidth: view.getInt32(at + 40, true),
                    sourceHeight: view.getInt32(at + 44, true),
                    infoOffset: view.getUint32(at + 48, true),
                    infoSize: view.getUint32(at + 52, true),
                    bitsOffset: view.getUint32(at + 56, true),
                    bitsSize: view.getUint32(at + 60, true),
                };
            } else {
                blit = {
                    at,
                    sourceX: view.getInt32(at + 44, true),
                    sourceY: view.getInt32(at + 48, true),
                    sourceWidth: type == EMR_STRETCHBLT ? view.getInt32(at + 100, true) : view.getInt32(at + 32, true),
                    sourceHeight: type == EMR_STRETCHBLT ? view.getInt32(at + 104, true) : view.getInt32(at + 36, true),
                    infoOffset: view.getUint32(at + 84, true),
                    infoSize: view.getUint32(at + 88, true),
                    bitsOffset: view.getUint32(at + 92, true),
                    bitsSize: view.getUint32(at + 96, true),
                };
            }
        }

        at += size;
    }

    if (!blit || !blit.infoOffset || !blit.bitsOffset) return null;

    const infoStart = emf.byteOffset + blit.at + blit.infoOffset;
    const bitsStart = blit.at + blit.bitsOffset;
    if (bitsStart + blit.bitsSize > emf.byteLength || blit.at + blit.infoOffset + blit.infoSize > emf.byteLength) return null;

    const decoded = decodeDib(new DataView(emf.buffer, infoStart, blit.infoSize), emf.subarray(bitsStart, bitsStart + blit.bitsSize));
    if (!decoded || !('pixels' in decoded)) return decoded;

    // Only the part of the bitmap the metafile shows.
    const { sourceX: x, sourceY: y, sourceWidth: w, sourceHeight: h } = blit;
    const cropped = w > 0 && h > 0 && x >= 0 && y >= 0 && x + w <= decoded.width && y + h <= decoded.height && (w < decoded.width || h < decoded.height);
    if (!cropped) return decoded;

    const pixels = new Uint8ClampedArray(w * h * 4);
    for (let row = 0; row < h; row++) {
        pixels.set(decoded.pixels.subarray(((y + row) * decoded.width + x) * 4, ((y + row) * decoded.width + x + w) * 4), row * w * 4);
    }

    return { width: w, height: h, pixels };
};

/** RGBA pixels as a PNG, scaled down when larger than MAX_SIDE_PX. */
const toPng = async (bitmap: Bitmap): Promise<Uint8Array | null> => {
    const full = document.createElement('canvas');
    full.width = bitmap.width;
    full.height = bitmap.height;
    const context = full.getContext('2d');
    if (!context) return null;

    context.putImageData(new ImageData(new Uint8ClampedArray(bitmap.pixels), bitmap.width, bitmap.height), 0, 0);

    const scale = Math.min(1, MAX_SIDE_PX / Math.max(bitmap.width, bitmap.height));
    let target = full;

    if (scale < 1) {
        target = document.createElement('canvas');
        target.width = Math.max(1, Math.round(bitmap.width * scale));
        target.height = Math.max(1, Math.round(bitmap.height * scale));
        const scaled = target.getContext('2d');
        if (!scaled) return null;

        scaled.imageSmoothingEnabled = true;
        scaled.imageSmoothingQuality = 'high';
        scaled.drawImage(full, 0, 0, target.width, target.height);
    }

    const blob = await new Promise<Blob | null>((resolve) => target.toBlob(resolve, 'image/png'));

    return blob ? new Uint8Array(await blob.arrayBuffer()) : null;
};

const METAFILE_PART = /^word\/media\/(.+)\.emf$/i;

/**
 * Replaces every EMF that only draws a bitmap with a PNG, in the package itself: the media part,
 * the relationships that point at it and the content types. Returns how many were converted.
 * Run it before anything renders the package, so headers, footers and the body all see PNGs.
 */
export const convertBitmapMetafiles = async (pkg: DocxPackage): Promise<number> => {
    const renamed = new Map<string, string>();

    for (const path of Object.keys(pkg.parts)) {
        const match = METAFILE_PART.exec(path);
        if (!match) continue;

        try {
            const found = bitmapOf(pkg.parts[path]);
            if (!found) continue;

            const encoded: Encoded | null = 'pixels' in found ? await toPng(found).then((bytes) => (bytes ? { mime: 'image/png', bytes } : null)) : found;
            if (!encoded) continue;

            const extension = encoded.mime == 'image/jpeg' ? 'jpg' : 'png';
            const target = `word/media/${match[1]}-from-emf.${extension}`;
            pkg.parts[target] = encoded.bytes;
            delete pkg.parts[path];
            renamed.set(path.slice('word/'.length), target.slice('word/'.length));
        } catch {
            // A metafile this cannot read stays a metafile.
        }
    }

    if (!renamed.size) return 0;

    for (const name of Object.keys(pkg.parts)) {
        if (!/^word\/_rels\/.+\.rels$/i.test(name)) continue;

        let xml = strFromU8(pkg.parts[name]);
        for (const [from, to] of renamed) xml = xml.split(`"${from}"`).join(`"${to}"`);
        pkg.parts[name] = strToU8(xml);
    }

    const types = pkg.parts['[Content_Types].xml'];
    if (types) {
        let xml = strFromU8(types);
        for (const [extension, mime] of [['png', 'image/png'], ['jpg', 'image/jpeg']] as const) {
            const used = [...renamed.values()].some((t) => t.endsWith(`.${extension}`));
            if (used && !new RegExp(`Extension="${extension}"`, 'i').test(xml)) {
                xml = xml.replace('</Types>', `<Default Extension="${extension}" ContentType="${mime}"/></Types>`);
            }
        }
        pkg.parts['[Content_Types].xml'] = strToU8(xml);
    }

    return renamed.size;
};
