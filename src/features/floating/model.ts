// Floating objects: content positioned against the page rather than carried by the text flow.
import type { Emu } from './units';
import { emuToPx, pxToEmu } from './units';

/** Which of a section's three writable regions owns the object. */
export type FloatingContainer = 'body' | 'header' | 'footer';

/** What the offsets are measured from. */
export type FloatingRelativeTo = 'page' | 'margin' | 'paragraph';

/** How surrounding text treats the object. */
export type FloatingWrapMode = 'none' | 'square' | 'topAndBottom' | 'behind' | 'inFront';

/** Where the text sits inside the box when it is shorter than the box is tall. */
export type FloatingVerticalAlign = 'top' | 'center' | 'bottom';

export interface FloatingBorder {
    color: string;
    width: number;
    style: 'solid' | 'dashed' | 'dotted';
}

export interface FloatingTextBoxStyle {
    fill: string;
    border: FloatingBorder;
    insets: { top: Emu; right: Emu; bottom: Emu; left: Emu };
    verticalAlign: FloatingVerticalAlign;
}

export interface FloatingTextBox {
    id: string;
    type: 'textBox';
    containerType: FloatingContainer;
    sectionId: string;
    anchorId: string | null;
    relativeTo: FloatingRelativeTo;
    x: Emu;
    y: Emu;
    width: Emu;
    height: Emu;
    rotation: number;
    zIndex: number;
    wrapMode: FloatingWrapMode;
    textHtml: string;
    style: FloatingTextBoxStyle;
    locked: boolean;
    kind?: 'text' | 'picture';
    /** The page rule whose own header or footer holds the object; absent for the document's. */
    runningRule?: string;
}

export type FloatingObject = FloatingTextBox;

export const DEFAULT_SECTION_ID = 'section-1';

/** Word's own default text-box insets: 0.1in left/right, 0.05in top/bottom. */
export const DEFAULT_INSETS = { top: 45720, right: 91440, bottom: 45720, left: 91440 };

export const DEFAULT_TEXTBOX_STYLE: FloatingTextBoxStyle = {
    fill: '',
    border: { color: '', width: 0.75, style: 'solid' },
    insets: DEFAULT_INSETS,
    verticalAlign: 'top',
};

// Small enough to grab, large enough to hold a word.
export const DEFAULT_TEXTBOX_PX = { x: 24, y: 6, width: 220, height: 48 };

/** Nothing below this is draggable or readable; a resize is clamped to it. */
export const MIN_SIZE_PX = { width: 24, height: 16 };

const MIN_WIDTH_EMU = pxToEmu(MIN_SIZE_PX.width);
const MIN_HEIGHT_EMU = pxToEmu(MIN_SIZE_PX.height);

let sequence = 0;

export const newFloatingId = (): string =>
    `fo-${Date.now().toString(36)}-${(sequence++).toString(36)}`;

export const EMPTY_TEXTBOX_HTML = '<p><br></p>';

export const createFloatingTextBox = (
    patch: Partial<FloatingTextBox> & { containerType: FloatingContainer }
): FloatingTextBox => ({
    id: newFloatingId(),
    type: 'textBox',
    sectionId: DEFAULT_SECTION_ID,
    anchorId: null,
    relativeTo: 'paragraph',
    x: pxToEmu(DEFAULT_TEXTBOX_PX.x),
    y: pxToEmu(DEFAULT_TEXTBOX_PX.y),
    width: pxToEmu(DEFAULT_TEXTBOX_PX.width),
    height: pxToEmu(DEFAULT_TEXTBOX_PX.height),
    rotation: 0,
    zIndex: 0,
    wrapMode: 'none',
    textHtml: EMPTY_TEXTBOX_HTML,
    style: DEFAULT_TEXTBOX_STYLE,
    locked: false,
    ...patch,
});

export const isFloatingPicture = (object: FloatingObject): boolean => object.kind == 'picture';

/** A picture's frame: no fill, no line, no inner margin — nothing but the image. */
export const PICTURE_STYLE: FloatingTextBoxStyle = {
    fill: '',
    border: { color: '', width: 0.75, style: 'solid' },
    insets: { top: 0, right: 0, bottom: 0, left: 0 },
    verticalAlign: 'top',
};

const escapeAttribute = (value: string): string =>
    value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');

/** A floating picture's content: one image at the box's own size, in px. */
export const pictureHtml = (src: string, alt: string, width: number, height: number): string =>
    `<p style="margin:0"><img src="${escapeAttribute(src)}" alt="${escapeAttribute(alt)}" ` +
    `style="display:block;width:${Math.round(width)}px;height:${Math.round(height)}px;` +
    `object-fit:contain;object-position:left top"></p>`;

/** The image a floating picture shows, read back out of its content. */
export const pictureSource = (object: FloatingObject): { src: string; alt: string } | null => {
    const image = new DOMParser()
        .parseFromString(object.textHtml, 'text/html')
        .querySelector('img');
    const src = image?.getAttribute('src');

    return src ? { src, alt: image?.getAttribute('alt') ?? '' } : null;
};

export const createFloatingPicture = ({
    src,
    alt = '',
    rect,
    ...patch
}: Partial<FloatingTextBox> & {
    containerType: FloatingContainer;
    src: string;
    alt?: string;
    rect: FloatingRectPx;
}): FloatingTextBox =>
    createFloatingTextBox({
        x: pxToEmu(rect.left),
        y: pxToEmu(rect.top),
        width: pxToEmu(Math.max(MIN_SIZE_PX.width, rect.width)),
        height: pxToEmu(Math.max(MIN_SIZE_PX.height, rect.height)),
        kind: 'picture',
        wrapMode: 'inFront',
        style: PICTURE_STYLE,
        textHtml: pictureHtml(src, alt, rect.width, rect.height),
        ...patch,
    });

/** Geometry in the px the editor and the PDF both lay out in. */
export interface FloatingRectPx {
    left: number;
    top: number;
    width: number;
    height: number;
}

export const toRectPx = (object: FloatingObject): FloatingRectPx => ({
    left: emuToPx(object.x),
    top: emuToPx(object.y),
    width: emuToPx(object.width),
    height: emuToPx(object.height),
});

/** A dragged or resized rect back into the model, clamped. */
export const fromRectPx = (
    rect: FloatingRectPx,
    area?: FloatingRectPx
): Pick<FloatingObject, 'x' | 'y' | 'width' | 'height'> => {
    const width = Math.max(MIN_SIZE_PX.width, rect.width);
    const height = Math.max(MIN_SIZE_PX.height, rect.height);

    const minLeft = area ? area.left : 0;
    const minTop = area ? area.top : 0;
    const maxLeft = area ? Math.max(minLeft, area.left + area.width - MIN_SIZE_PX.width) : Infinity;
    const maxTop = area ? Math.max(minTop, area.top + area.height - MIN_SIZE_PX.height) : Infinity;

    return {
        x: pxToEmu(Math.min(maxLeft, Math.max(minLeft, rect.left))),
        y: pxToEmu(Math.min(maxTop, Math.max(minTop, rect.top))),
        width: pxToEmu(width),
        height: pxToEmu(height),
    };
};

/** Guards a size read back from a document that may have carried nonsense. */
export const clampSize = (object: FloatingTextBox): FloatingTextBox => ({
    ...object,
    width: Math.max(MIN_WIDTH_EMU, object.width),
    height: Math.max(MIN_HEIGHT_EMU, object.height),
});

/** Objects in a region: the document's own header or footer, or a page rule's (`rule`). */
export const objectsIn = (
    objects: readonly FloatingObject[],
    container: FloatingContainer,
    rule: string | null = null
): FloatingObject[] =>
    objects.filter(
        (object) => object.containerType == container && (object.runningRule ?? null) == rule
    );

export const hasObjectsIn = (
    objects: readonly FloatingObject[],
    container: FloatingContainer,
    rule: string | null = null
): boolean => objectsIn(objects, container, rule).length > 0;

/** Replaces one object by id, leaving the array untouched when it is absent. */
export const patchObject = (
    objects: readonly FloatingObject[],
    id: string,
    patch: Partial<FloatingObject>
): FloatingObject[] =>
    objects.map((object) => (object.id == id ? { ...object, ...patch } : object));

export const removeObject = (objects: readonly FloatingObject[], id: string): FloatingObject[] =>
    objects.filter((object) => object.id != id);

/** A region's band on the page, in px: what `withFloatingReach` measures against. */
export interface RunningBands {
    pageHeight: number;
    headerDistance: number;
    footerDistance: number;
    marginTop: number;
    marginBottom: number;
}

/**
 * The header and footer heights the body must clear, grown to hold floating objects that hang from
 * the band past the region's own text.
 */
export const withFloatingReach = (
    objects: readonly FloatingObject[],
    heights: { header: number; footer: number },
    bands: RunningBands
): { header: number; footer: number } => {
    let header = heights.header;
    let footer = heights.footer;
    const footerTop = bands.pageHeight - bands.footerDistance - heights.footer;

    for (const object of objects) {
        const { top, height } = toRectPx(object);

        if (object.containerType == 'header') {
            if (bands.headerDistance + top < bands.marginTop) {
                header = Math.max(header, top + height);
            }
        } else if (object.containerType == 'footer') {
            const objectTop = footerTop + top;
            if (objectTop + height > bands.pageHeight - bands.marginBottom) {
                footer = Math.max(footer, bands.pageHeight - bands.footerDistance - objectTop);
            }
        }
    }

    return header == heights.header && footer == heights.footer ? heights : { header, footer };
};

/** One above the current top, so a newly placed box lands in front. */
export const nextZIndex = (objects: readonly FloatingObject[]): number =>
    objects.reduce((top, object) => Math.max(top, object.zIndex), 0) + 1;
