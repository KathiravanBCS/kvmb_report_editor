/*
 * Word's floating text boxes, read back into the editor's floating layer.
 *
 * Two shapes carry a text box in a .docx, and both are handled:
 *
 *   DrawingML   w:drawing > wp:anchor > a:graphic > wps:wsp > wps:txbx
 *   VML         w:pict    > v:shape   > v:textbox              (Word 2003 era,
 *                                                               and what Word
 *                                                               still writes
 *                                                               inside mc:Fallback)
 *
 * They are lifted out of the part before it reaches docx-preview, which has no
 * notion of a floating object and would flatten one into an ordinary paragraph
 * in the flow — the warning the importer used to print instead of doing this.
 *
 * Only anchored (floating) boxes are taken. An inline one — `wp:inline` — is
 * genuinely part of the text and is left alone for the flattener to handle.
 */
import type { FloatingContainer, FloatingObject, FloatingTextBox } from '../floating/model';
import { DEFAULT_INSETS, DEFAULT_SECTION_ID, clampSize, newFloatingId } from '../floating/model';
import { emuToPt } from '../floating/units';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const V_NS = 'urn:schemas-microsoft-com:vml';

/** A box read out of a part, with its content still as OOXML paragraphs. */
export interface ImportedFloatingBox {
    /** Everything but the text, which the caller converts and fills in. */
    object: FloatingTextBox;
    /** The `w:p` elements from inside the box, for conversion to HTML. */
    paragraphs: Element[];
}

const first = (parent: Element | Document, ns: string, name: string): Element | null =>
    parent.getElementsByTagNameNS(ns, name)[0] ?? null;

const intOf = (value: string | null, fallback = 0): number => {
    const parsed = Number.parseInt(value ?? '', 10);

    return Number.isFinite(parsed) ? parsed : fallback;
};

/** Word writes `relativeFrom` values the model spells differently. */
const RELATIVE_FROM: Record<string, FloatingObject['relativeTo']> = {
    page: 'page',
    margin: 'margin',
    leftMargin: 'margin',
    rightMargin: 'margin',
    topMargin: 'margin',
    bottomMargin: 'margin',
    insideMargin: 'margin',
    outsideMargin: 'margin',
    column: 'paragraph',
    character: 'paragraph',
    paragraph: 'paragraph',
    line: 'paragraph',
    text: 'paragraph',
};

const ANCHOR_TO_ALIGN: Record<string, FloatingObject['style']['verticalAlign']> = {
    t: 'top',
    ctr: 'center',
    b: 'bottom',
};

const hexOf = (value: string | null | undefined): string => {
    const cleaned = (value ?? '').trim().replace(/^#/, '');

    return /^[0-9a-fA-F]{6}$/.test(cleaned) ? `#${cleaned.toUpperCase()}` : '';
};

/**
 * The colour of a `<a:solidFill>` child, if it is a plain RGB one.
 *
 * A theme colour (`a:schemeClr`) has no meaning outside the document's theme,
 * so it is reported as absent rather than guessed at — the box keeps its shape
 * and position, and only the tint is lost.
 */
const solidFillColor = (parent: Element | null): string => {
    if (!parent) return '';

    const fill = Array.from(parent.childNodes).find(
        (node): node is Element =>
            node.nodeType == 1 && (node as Element).localName == 'solidFill'
    );

    return hexOf(first(fill ?? parent, A_NS, 'srgbClr')?.getAttribute('val') ?? null);
};

/** The `w:p` children of a text box body, in order. */
const paragraphsOf = (content: Element | null): Element[] =>
    content
        ? Array.from(content.childNodes).filter(
              (node): node is Element => node.nodeType == 1 && (node as Element).localName == 'p'
          )
        : [];

/** One DrawingML anchored text box, or null if the anchor holds something else. */
const readDrawingAnchor = (
    anchor: Element,
    container: FloatingContainer,
    sectionId: string
): ImportedFloatingBox | null => {
    const shape = first(anchor, WPS_NS, 'wsp');
    const content = shape && first(shape, W_NS, 'txbxContent');

    // An anchor with no text box is a picture or a chart; not ours to take.
    if (!shape || !content) return null;

    const extent = first(anchor, WP_NS, 'extent');
    const positionH = first(anchor, WP_NS, 'positionH');
    const positionV = first(anchor, WP_NS, 'positionV');
    const offsetH = positionH && first(positionH, WP_NS, 'posOffset');
    const offsetV = positionV && first(positionV, WP_NS, 'posOffset');

    const shapeProperties = first(shape, WPS_NS, 'spPr');
    const outline = shapeProperties && first(shapeProperties, A_NS, 'ln');
    const bodyProperties = first(shape, WPS_NS, 'bodyPr');
    const transform = shapeProperties && first(shapeProperties, A_NS, 'xfrm');

    /*
     * An aligned anchor (`wp:align`, e.g. "centre of the page") has no offset
     * to read. It becomes 0 — the left/top edge — which is a real loss of
     * placement, so the caller reports it. Everything else about the box
     * survives, which beats dropping it into the flow.
     */
    const wrapNone = !!first(anchor, WP_NS, 'wrapNone');
    const wrapSquare = !!first(anchor, WP_NS, 'wrapSquare');
    const wrapTopAndBottom = !!first(anchor, WP_NS, 'wrapTopAndBottom');
    const behind = anchor.getAttribute('behindDoc') == '1';

    const object = clampSize({
        id: newFloatingId(),
        type: 'textBox',
        containerType: container,
        sectionId,
        anchorId: null,
        relativeTo:
            RELATIVE_FROM[positionH?.getAttribute('relativeFrom') ?? ''] ?? 'page',
        x: intOf(offsetH?.textContent ?? null),
        y: intOf(offsetV?.textContent ?? null),
        width: intOf(extent?.getAttribute('cx') ?? null),
        height: intOf(extent?.getAttribute('cy') ?? null),
        rotation: intOf(transform?.getAttribute('rot') ?? null),
        zIndex: intOf(anchor.getAttribute('relativeHeight'), 0),
        wrapMode: wrapSquare
            ? 'square'
            : wrapTopAndBottom
              ? 'topAndBottom'
              : behind && wrapNone
                ? 'behind'
                : 'none',
        textHtml: '',
        style: {
            fill: solidFillColor(shapeProperties),
            border: {
                color: solidFillColor(outline),
                // OOXML holds a line width in EMU; the model holds points.
                width: outline ? emuToPt(intOf(outline.getAttribute('w'), 9525)) : 0.75,
                style: 'solid',
            },
            insets: {
                top: intOf(bodyProperties?.getAttribute('tIns') ?? null, DEFAULT_INSETS.top),
                right: intOf(bodyProperties?.getAttribute('rIns') ?? null, DEFAULT_INSETS.right),
                bottom: intOf(
                    bodyProperties?.getAttribute('bIns') ?? null,
                    DEFAULT_INSETS.bottom
                ),
                left: intOf(bodyProperties?.getAttribute('lIns') ?? null, DEFAULT_INSETS.left),
            },
            verticalAlign:
                ANCHOR_TO_ALIGN[bodyProperties?.getAttribute('anchor') ?? ''] ?? 'top',
        },
        locked: anchor.getAttribute('locked') == '1',
    });

    return { object, paragraphs: paragraphsOf(content) };
};

/** Points, twips or inches out of a VML style declaration, as EMU. */
export const vmlLengthToEmu = (value: string | undefined): number => {
    if (!value) return 0;

    const match = /^(-?[\d.]+)(pt|in|px|mm|cm)?$/.exec(value.trim());
    if (!match) return 0;

    const amount = Number.parseFloat(match[1]);
    if (!Number.isFinite(amount)) return 0;

    const PER_UNIT: Record<string, number> = {
        pt: 12700,
        in: 914400,
        px: 9525,
        mm: 36000,
        cm: 360000,
    };

    return Math.round(amount * (PER_UNIT[match[2] ?? 'pt'] ?? 12700));
};

export const vmlStyle = (shape: Element): Record<string, string> => {
    const style: Record<string, string> = {};

    for (const declaration of (shape.getAttribute('style') ?? '').split(';')) {
        const split = declaration.indexOf(':');
        if (split < 0) continue;

        style[declaration.slice(0, split).trim().toLowerCase()] = declaration
            .slice(split + 1)
            .trim();
    }

    return style;
};

/** One VML text box, for documents Word wrote before DrawingML. */
const readVmlShape = (
    shape: Element,
    container: FloatingContainer,
    sectionId: string
): ImportedFloatingBox | null => {
    const textbox = first(shape, V_NS, 'textbox');
    const content = textbox && first(textbox, W_NS, 'txbxContent');
    if (!textbox || !content) return null;

    const style = vmlStyle(shape);

    // An absolutely positioned VML shape is the floating one; a static shape is
    // inline content and belongs to the flow.
    if (style.position && style.position != 'absolute') return null;

    const strokeColor = shape.getAttribute('strokecolor');
    const stroked = shape.getAttribute('stroked');
    const fillColor = shape.getAttribute('fillcolor');
    const filled = shape.getAttribute('filled');

    const object = clampSize({
        id: newFloatingId(),
        type: 'textBox',
        containerType: container,
        sectionId,
        anchorId: null,
        relativeTo: RELATIVE_FROM[style['mso-position-horizontal-relative'] ?? ''] ?? 'page',
        x: vmlLengthToEmu(style['margin-left']),
        y: vmlLengthToEmu(style['margin-top']),
        width: vmlLengthToEmu(style.width),
        height: vmlLengthToEmu(style.height),
        rotation: 0,
        zIndex: intOf(style['z-index'] ?? null, 0),
        wrapMode: style['mso-wrap-style'] == 'square' ? 'square' : 'none',
        textHtml: '',
        style: {
            fill: filled == 'f' ? '' : hexOf(fillColor),
            border: {
                color: stroked == 'f' ? '' : hexOf(strokeColor) || '#000000',
                width: 0.75,
                style: 'solid',
            },
            insets: { ...DEFAULT_INSETS },
            verticalAlign: 'top',
        },
        locked: false,
    });

    return { object, paragraphs: paragraphsOf(content) };
};

/**
 * Every floating text box in one part, lifted out of it.
 *
 * The part is mutated: each box's `w:drawing` or `w:pict` is removed, along
 * with the run that held it when that run then holds nothing else. What is left
 * is the part as it would have been without the boxes, ready for the flattener.
 */
/** The nearest ancestor with this local name, namespace prefix notwithstanding. */
export const ancestorNamed = (node: Element, localName: string): Element | null => {
    for (let parent = node.parentElement; parent; parent = parent.parentElement) {
        if (parent.localName == localName) return parent;
    }

    return null;
};

/**
 * The outermost wrapper that exists only to carry this drawing.
 *
 * Word writes a modern shape as `mc:AlternateContent`: the DrawingML anchor in
 * `mc:Choice`, and a complete VML copy of the same box in `mc:Fallback`.
 * Removing only the drawing would leave that copy behind for the flattener to
 * render — the same box, back in the flow, which is the bug this whole path
 * exists to avoid. So the whole AlternateContent goes.
 */
export const removableFor = (holder: Element): Element => {
    let node = holder;

    for (const wrapper of ['Choice', 'AlternateContent']) {
        const parent = node.parentElement;
        if (parent?.localName == wrapper) node = parent;
    }

    // The run goes too when the drawing was all it carried, so the flattener is
    // not left with an empty run where the box used to be.
    const run = node.parentElement;

    return run?.localName == 'r' && run.getElementsByTagNameNS(W_NS, 't').length == 0
        ? run
        : node;
};

export const extractFloatingBoxes = (
    part: Document,
    container: FloatingContainer,
    sectionId: string = DEFAULT_SECTION_ID
): ImportedFloatingBox[] => {
    const found: ImportedFloatingBox[] = [];

    const take = (holder: Element, box: ImportedFloatingBox | null) => {
        if (!box) return;

        found.push(box);

        const removable = removableFor(holder);
        removable.parentNode?.removeChild(removable);
    };

    // Collected before anything is removed: the live HTMLCollection a
    // getElementsByTagNameNS returns would shrink underneath the loop.
    const anchors = Array.from(part.getElementsByTagNameNS(WP_NS, 'anchor'));

    for (const anchor of anchors) {
        take(
            ancestorNamed(anchor, 'drawing') ?? anchor,
            readDrawingAnchor(anchor, container, sectionId)
        );
    }

    /*
     * VML second, and only what DrawingML did not already claim. A fallback
     * copy left inside an AlternateContent this pass already removed is gone
     * from the tree; one still in an mc:Fallback belongs to an anchor we chose
     * not to take, and importing it would be importing the same box twice.
     */
    for (const shape of Array.from(part.getElementsByTagNameNS(V_NS, 'shape'))) {
        if (ancestorNamed(shape, 'Fallback')) continue;

        take(ancestorNamed(shape, 'pict') ?? shape, readVmlShape(shape, container, sectionId));
    }

    return found;
};

/** What could not be carried across, for the importer's warning list. */
export const floatingImportWarnings = (objects: readonly FloatingObject[]): string[] => {
    if (!objects.length) return [];

    const warnings: string[] = [];
    // An anchor placed by alignment (`wp:align`) carries no offset to read.
    const unplaced = objects.filter((object) => object.x == 0 && object.y == 0);

    if (unplaced.length) {
        warnings.push(
            `${unplaced.length} text box${unplaced.length == 1 ? ' was' : 'es were'} positioned ` +
                'by alignment in Word (centred on the page, say) rather than by an offset. ' +
                `${unplaced.length == 1 ? 'It is' : 'They are'} at the top left of the region — ` +
                'drag into place.'
        );
    }

    return warnings;
};
