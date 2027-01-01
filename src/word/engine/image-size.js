/**
 * Intrinsic pixel size of encoded image bytes, read from the file header.
 *
 * Replaces the frontend's `createImageBitmap`, which does not exist in Node.
 * This is not cosmetic: `imgToImageRun` uses the intrinsic size to contain-fit
 * the image inside its CSS box without distortion. With no sizer the CSS box is
 * used verbatim and every non-matching aspect ratio is stretched — so dropping
 * this would visibly change output rather than merely degrade it.
 *
 * Returns null when the dimensions cannot be determined, which is exactly what
 * the browser path did on a decode failure.
 */
function png(b) {
    // 8-byte signature, then IHDR whose width/height are big-endian u32 at 16/20.
    if (b.length < 24)
        return null;
    if (b.readUInt32BE(0) !== 0x89504e47)
        return null;
    return { width: b.readUInt32BE(16), height: b.readUInt32BE(20) };
}
function gif(b) {
    // 'GIF87a'/'GIF89a' then the logical screen descriptor, little-endian u16.
    if (b.length < 10)
        return null;
    if (b.toString('ascii', 0, 3) !== 'GIF')
        return null;
    return { width: b.readUInt16LE(6), height: b.readUInt16LE(8) };
}
function bmp(b) {
    if (b.length < 26)
        return null;
    if (b.toString('ascii', 0, 2) !== 'BM')
        return null;
    // Height is signed: a negative value means a top-down bitmap.
    return { width: b.readInt32LE(18), height: Math.abs(b.readInt32LE(22)) };
}
function jpeg(b) {
    if (b.length < 4 || b.readUInt16BE(0) !== 0xffd8)
        return null;
    let off = 2;
    while (off + 9 < b.length) {
        if (b[off] !== 0xff) {
            off++; // resync past padding rather than giving up
            continue;
        }
        const marker = b[off + 1];
        // Standalone markers carry no length payload.
        if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
            off += 2;
            continue;
        }
        const len = b.readUInt16BE(off + 2);
        // SOF0..SOF15, excluding DHT(c4), JPG(c8) and DAC(cc) which are not frames.
        const isSOF = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
        if (isSOF) {
            return { height: b.readUInt16BE(off + 5), width: b.readUInt16BE(off + 7) };
        }
        if (len <= 0)
            return null;
        off += 2 + len;
    }
    return null;
}
function webp(b) {
    if (b.length < 30)
        return null;
    if (b.toString('ascii', 0, 4) !== 'RIFF' || b.toString('ascii', 8, 12) !== 'WEBP')
        return null;
    const fourCC = b.toString('ascii', 12, 16);
    if (fourCC === 'VP8X') {
        return {
            width: 1 + (b.readUIntLE(24, 3) & 0xffffff),
            height: 1 + (b.readUIntLE(27, 3) & 0xffffff),
        };
    }
    if (fourCC === 'VP8L') {
        const bits = b.readUInt32LE(21);
        return { width: 1 + (bits & 0x3fff), height: 1 + ((bits >> 14) & 0x3fff) };
    }
    if (fourCC === 'VP8 ') {
        return { width: b.readUInt16LE(26) & 0x3fff, height: b.readUInt16LE(28) & 0x3fff };
    }
    return null;
}
/** The few Buffer readers the probes use, over any Uint8Array, so this runs in a browser too. */
function reader(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const at = (i) => bytes[i];
    return new Proxy({
        length: bytes.length,
        readUInt32BE: (i) => view.getUint32(i), readUInt32LE: (i) => view.getUint32(i, true), readInt32LE: (i) => view.getInt32(i, true),
        readUInt16BE: (i) => view.getUint16(i), readUInt16LE: (i) => view.getUint16(i, true),
        readUIntLE: (i) => at(i) | (at(i + 1) << 8) | (at(i + 2) << 16),
        toString: (_, from, to) => String.fromCharCode(...bytes.subarray(from, to)),
    }, { get: (target, key) => (typeof key === 'string' && /^\d+$/.test(key) ? bytes[Number(key)] : target[key]) });
}
export function intrinsicSizeOf(bytes) {
    const data = reader(bytes);
    for (const probe of [png, jpeg, gif, bmp, webp]) {
        try {
            const size = probe(data);
            if (size && size.width > 0 && size.height > 0)
                return size;
        }
        catch {
            // A truncated or malformed header must not abort the whole conversion —
            // fall through to the next probe, then to null, as the browser did.
        }
    }
    return null;
}
