/*
 * A picture Word anchors "In front of text" (`wp:anchor`, wrapNone, not behind the text) arrives from the
 * render as an ordinary picture in the line, its offset dropped. Here it is read from the package and put
 * back as the editor's own in-front body picture (floating/bodyPicture.ts): the same `<img>`, taken out of
 * the line, its margins the offset from where it was anchored.
 */
import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const EMU_PER_PX = 9525;

/** Horizontal offsets measured from the anchor's own column or character, which is where the picture sits inline. */
const H_FROM_ANCHOR = new Set(['column', 'margin', 'leftMargin', 'character']);

/** Vertical offsets measured from the anchor's own paragraph or line. Page and margin ones need the page layout. */
const V_FROM_ANCHOR = new Set(['paragraph', 'line']);

export const TWIPS_PER_PX = 15;

/** The page, in px, the horizontal offsets that count from its edges are turned into column offsets with. */
export interface PageGeometry {
    leftMarginPx: number;
    contentWidthPx: number;
}

export interface FrontPicture {
    leftPx: number;
    topPx: number;
}

const child = (parent: Element, ns: string, name: string): Element | null =>
    Array.from(parent.children).find((el) => el.localName == name && el.namespaceURI == ns) ?? null;

/** Whether the inline or anchor is a picture itself, not a shape whose text box happens to hold one. */
const isPicture = (holder: Element): boolean => {
    const graphic = child(holder, A_NS, 'graphic');
    const data = graphic && child(graphic, A_NS, 'graphicData');

    return !!data && !!child(data, PIC_NS, 'pic');
};

const emuOf = (position: Element): number | null => {
    const emu = Number(child(position, WP_NS, 'posOffset')?.textContent);
    return Number.isFinite(emu) ? Math.round(emu / EMU_PER_PX) : null;
};

/** Offset from the anchor's column, or null when Word measures it from something this cannot resolve. */
const leftOf = (position: Element | null, page: PageGeometry): number | null => {
    if (!position) return null;

    const from = position.getAttribute('relativeFrom') ?? '';
    const offset = emuOf(position);
    if (offset == null) return null;

    if (H_FROM_ANCHOR.has(from)) return offset;
    if (from == 'page') return offset - page.leftMarginPx;
    if (from == 'rightMargin') return page.contentWidthPx + offset;

    return null;
};

const topOf = (position: Element | null): number | null =>
    position && V_FROM_ANCHOR.has(position.getAttribute('relativeFrom') ?? '') ? emuOf(position) : null;

export interface FrontPictures {
    /** One entry per picture in the body, in document order: the offset of an in-front anchor, null for any other. */
    pictures: (FrontPicture | null)[];
    /** In-front anchors Word positions from something the editor cannot resolve, left in the line. */
    unplaced: number;
}

/** The pictures of the body, in document order, which is the order the render yields them in. */
export const readFrontPictures = (pkg: DocxPackage, page: PageGeometry): FrontPictures => {
    const doc = pkg.xml('word/document.xml');
    const result: FrontPictures = { pictures: [], unplaced: 0 };
    if (!doc) return result;

    for (const drawing of Array.from(doc.getElementsByTagNameNS(W_NS, 'drawing'))) {
        const holder = Array.from(drawing.children).find((el) => el.namespaceURI == WP_NS);
        if (!holder || !isPicture(holder)) continue;

        const inFront =
            holder.localName == 'anchor' &&
            holder.getAttribute('behindDoc') != '1' &&
            !!child(holder, WP_NS, 'wrapNone');

        const leftPx = inFront ? leftOf(child(holder, WP_NS, 'positionH'), page) : null;
        const topPx = inFront ? topOf(child(holder, WP_NS, 'positionV')) : null;
        const placed = leftPx != null && topPx != null;

        if (inFront && !placed) result.unplaced += 1;
        result.pictures.push(placed ? { leftPx, topPx } : null);
    }

    return result;
};

/**
 * Sets each in-front picture on its image in the rendered body. Matched by order, so nothing is changed
 * when the render holds a different number of pictures than the file does.
 */
export const applyFrontPictures = (root: Element, pictures: (FrontPicture | null)[]): number => {
    if (!pictures.some(Boolean)) return 0;

    const images = Array.from(root.querySelectorAll<HTMLImageElement>('img'));
    if (images.length != pictures.length) return 0;

    let applied = 0;

    images.forEach((image, index) => {
        const front = pictures[index];
        if (!front) return;

        // The render positions the picture relative to its own box; the editor's offset replaces that.
        for (const property of ['position', 'left', 'top', 'right', 'bottom', 'vertical-align', 'float']) {
            image.style.removeProperty(property);
        }

        image.setAttribute('data-kvmb-wrap', 'front');
        image.style.marginLeft = `${front.leftPx}px`;
        image.style.marginTop = `${front.topPx}px`;
        applied += 1;
    });

    return applied;
};
