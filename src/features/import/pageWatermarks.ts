// A header's page watermark: Word's own (Design ▸ Watermark, written as VML) or a page-sized
// picture anchored behind the text. Lifted out of the part so it becomes the editor's watermark
// rather than header content.
import { FONTS } from '../../core/editor.constants';
import { EMPTY_WATERMARK } from '../page-design/pageDesign';
import type { WatermarkSetting } from '../page-design/pageDesign';
import { ancestorNamed, removableFor, vmlLengthToEmu, vmlStyle } from './floatingObjects';
import type { DocxPackage } from './wordDocument';

const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const V_NS = 'urn:schemas-microsoft-com:vml';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A picture covering at least this share of the page both ways is the page's, not the header's. */
const PAGE_SHARE = 0.5;

const MIME: Record<string, string> = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    bmp: 'image/bmp',
    webp: 'image/webp',
    svg: 'image/svg+xml',
};

const NAMED_COLORS: Record<string, string> = {
    silver: '#c0c0c0',
    gray: '#808080',
    grey: '#808080',
    black: '#000000',
    white: '#ffffff',
    red: '#ff0000',
    maroon: '#800000',
    blue: '#0000ff',
    navy: '#000080',
    green: '#008000',
    yellow: '#ffff00',
    orange: '#ffa500',
};

export interface PageSizeEmu {
    width: number;
    height: number;
}

const first = (parent: Element, ns: string, name: string): Element | null =>
    parent.getElementsByTagNameNS(ns, name)[0] ?? null;

const base64 = (bytes: Uint8Array): string => {
    let binary = '';

    for (let index = 0; index < bytes.length; index += 0x8000) {
        binary += String.fromCharCode(...bytes.subarray(index, index + 0x8000));
    }

    return btoa(binary);
};

/** A picture the part points at, as a data URI; null for one a browser cannot show (EMF, WMF). */
const pictureUri = (pkg: DocxPackage, partPath: string, id: string | null): string | null => {
    if (!id) return null;

    const rels = pkg.xml(partPath.replace(/^word\/(.+)$/, 'word/_rels/$1.rels'));
    const target = Array.from(rels?.getElementsByTagName('Relationship') ?? [])
        .find((relationship) => relationship.getAttribute('Id') == id)
        ?.getAttribute('Target');
    if (!target) return null;

    const segments: string[] = [];
    for (const segment of (target.startsWith('/') ? target.slice(1) : `word/${target}`).split('/')) {
        if (segment == '..') segments.pop();
        else if (segment && segment != '.') segments.push(segment);
    }

    const path = segments.join('/');
    const mime = MIME[path.split('.').pop()?.toLowerCase() ?? ''];
    const bytes = pkg.parts[path];

    return mime && bytes ? `data:${mime};base64,${base64(bytes)}` : null;
};

const scaleOf = (widthEmu: number, page: PageSizeEmu): number =>
    Math.max(1, Math.round((widthEmu / page.width) * 100));

const colorOf = (value: string | null): string => {
    const hex = /#?([0-9a-f]{6})/i.exec(value ?? '')?.[1];
    if (hex) return `#${hex.toLowerCase()}`;

    return NAMED_COLORS[(value ?? '').trim().toLowerCase()] ?? EMPTY_WATERMARK.color;
};

/** VML opacity is a fraction ('.5') or 16.16 fixed point ('32768f'). */
const opacityOf = (value: string | null): number => {
    if (!value) return 1;

    const amount = Number.parseFloat(value);
    if (!Number.isFinite(amount)) return 1;

    return value.trim().endsWith('f') ? amount / 65536 : amount;
};

/** The editor's own stack for a family it offers, so the dialog shows it selected. */
const fontStackOf = (family: string): string => {
    const name = family.replace(/["']/g, '').split(',')[0].trim();
    if (!name) return EMPTY_WATERMARK.fontFamily;

    const known = FONTS.find(
        (font) => font.family.split(',')[0].replace(/["']/g, '').trim().toLowerCase() == name.toLowerCase()
    );

    return known?.family ?? `'${name}', sans-serif`;
};

const readWordWatermark = (
    shape: Element,
    pkg: DocxPackage,
    partPath: string,
    page: PageSizeEmu
): WatermarkSetting | null => {
    const id = shape.getAttribute('id') ?? '';
    const style = vmlStyle(shape);

    if (id.startsWith('PowerPlusWaterMarkObject')) {
        const path = first(shape, V_NS, 'textpath');
        const text = path?.getAttribute('string')?.trim();
        if (!path || !text) return null;

        return {
            ...EMPTY_WATERMARK,
            kind: 'text',
            text,
            fontFamily: fontStackOf(vmlStyle(path)['font-family'] ?? ''),
            color: colorOf(shape.getAttribute('fillcolor')),
            semitransparent: opacityOf(first(shape, V_NS, 'fill')?.getAttribute('opacity') ?? null) < 1,
            layout: Number.parseFloat(style.rotation ?? '0') ? 'diagonal' : 'horizontal',
        };
    }

    if (id.startsWith('WordPictureWatermark')) {
        const image = first(shape, V_NS, 'imagedata');
        const source = image && pictureUri(pkg, partPath, image.getAttributeNS(R_NS, 'id'));
        if (!image || !source) return null;

        return {
            ...EMPTY_WATERMARK,
            kind: 'image',
            imageUrl: source,
            imageScale: scaleOf(vmlLengthToEmu(style.width), page),
            washout: image.hasAttribute('gain') || image.hasAttribute('blacklevel'),
        };
    }

    return null;
};

/** A picture anchored behind the text that covers most of the page. */
const readPagePicture = (
    anchor: Element,
    pkg: DocxPackage,
    partPath: string,
    page: PageSizeEmu
): WatermarkSetting | null => {
    const picture = first(anchor, PIC_NS, 'pic');
    const extent = first(anchor, WP_NS, 'extent');
    if (anchor.getAttribute('behindDoc') != '1' || !picture || !extent) return null;

    const width = Number.parseInt(extent.getAttribute('cx') ?? '0', 10);
    const height = Number.parseInt(extent.getAttribute('cy') ?? '0', 10);
    if (width < page.width * PAGE_SHARE || height < page.height * PAGE_SHARE) return null;

    const blip = first(picture, A_NS, 'blip');
    const source = blip && pictureUri(pkg, partPath, blip.getAttributeNS(R_NS, 'embed'));
    if (!blip || !source) return null;

    // Picture transparency is an alpha in thousandths of a percent; Washout is a lum recolour.
    const alpha = Number.parseInt(first(blip, A_NS, 'alphaModFix')?.getAttribute('amt') ?? '', 10);

    return {
        ...EMPTY_WATERMARK,
        kind: 'image',
        imageUrl: source,
        imageScale: scaleOf(width, page),
        transparency: Number.isFinite(alpha) ? Math.max(0, Math.min(100, Math.round(100 - alpha / 1000))) : 0,
        washout: !!first(blip, A_NS, 'lum'),
    };
};

/**
 * The part's page watermark, removed from it, or null. Word's own watermark wins over a page
 * picture; a shape only in an `mc:Fallback` copies one already considered.
 */
export const extractPageWatermark = (
    part: Document,
    pkg: DocxPackage,
    partPath: string,
    page: PageSizeEmu
): WatermarkSetting | null => {
    const candidates: [Element, () => WatermarkSetting | null][] = [
        ...Array.from(part.getElementsByTagNameNS(V_NS, 'shape'))
            .filter((shape) => !ancestorNamed(shape, 'Fallback'))
            .map((shape): [Element, () => WatermarkSetting | null] => [
                ancestorNamed(shape, 'pict') ?? shape,
                () => readWordWatermark(shape, pkg, partPath, page),
            ]),
        ...Array.from(part.getElementsByTagNameNS(WP_NS, 'anchor')).map(
            (anchor): [Element, () => WatermarkSetting | null] => [
                ancestorNamed(anchor, 'drawing') ?? anchor,
                () => readPagePicture(anchor, pkg, partPath, page),
            ]
        ),
    ];

    for (const [holder, read] of candidates) {
        const watermark = read();
        if (!watermark) continue;

        const removable = removableFor(holder);
        removable.parentNode?.removeChild(removable);
        return watermark;
    }

    return null;
};
