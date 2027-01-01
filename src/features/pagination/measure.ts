/*
 * Geometry in *natural* space: where content would sit if every spacer were
 * zero. Live position and natural position differ only by the spacers above a
 * block, and the engine knows every one of those from the spacer store, so
 *
 *     natural = live - shiftBefore(element)
 *
 * holds exactly. Working in natural space is what lets the solve be pure
 * arithmetic: page fitting never has to re-measure a document it has just moved.
 *
 * Geometry is cached as the gap from the previous sibling rather than as a
 * position. A gap is local — it depends only on the two blocks either side of it
 * — so an edit anywhere above leaves every later block's cache entry valid, and
 * the pass can stop walking as soon as page positions stop moving.
 */
import { SPACER_ATTR, SPACER_SELECTOR } from './spacers';
import type { SpacerStore } from './spacers';

export interface LineBox {
    /** Relative to the owning block's natural top. */
    top: number;
    bottom: number;
}

export interface Geometry {
    /**
     * Natural distance from the previous sibling's bottom to this block's top —
     * the collapsed margin between them. For a first child, from the parent's
     * natural top.
     */
    gap: number;
    /** Natural border-box height, with the block's own spacers removed. */
    height: number;
    /** Natural line boxes, or null when they have not been needed yet. */
    lines: LineBox[] | null;
    /** borderTop + paddingTop: where a line band's coordinates start, once needed. */
    contentInset: number | null;
    /** Whether a line break can split the block at all, once needed. See readBreakable. */
    breakable: boolean | null;
}

export type GeometryCache = WeakMap<HTMLElement, Geometry>;

export const createGeometryCache = (): GeometryCache => new WeakMap();

const LINE_EPSILON = 1;

/**
 * Root-local coordinates, corrected for the zoom transform on the wrapper. Read
 * once per pass; every conversion after that is arithmetic.
 */
export class Frame {
    private scale = 1;
    private originY = 0;

    constructor(private readonly root: HTMLElement) {
        this.refresh();
    }

    refresh(): void {
        const rect = this.root.getBoundingClientRect();

        /*
         * The unscaled width has to be read at full precision.
         *
         * `offsetWidth` is an integer: the browser rounds it. Divided into a
         * fractional `rect.width` it makes a scale of 0.9996 out of a page that
         * carries no transform at all, and `toLocal` then stretches every
         * coordinate by 1/0.9996 — an error of nothing at the top of the
         * document and four and a half pixels by page twelve, because it grows
         * with the distance being converted. The engine stayed self-consistent
         * in that stretched space, so its break offsets were stable and its page
         * grid was the only thing still in true pixels; blocks landed a few
         * pixels above the content top they were aimed at, and the gap mask
         * painted over the difference.
         *
         * The computed style carries the used width unrounded, so a page with no
         * transform gives exactly 1 and a zoomed one gives exactly the zoom.
         */
        const style = this.root.ownerDocument.defaultView?.getComputedStyle(this.root);
        const width = parseFloat(style?.width ?? '') || this.root.offsetWidth;

        this.scale = width > 0 && rect.width > 0 ? rect.width / width : 1;
        this.originY = rect.top + this.root.clientTop * this.scale;
    }

    toLocal(viewportY: number): number {
        return (viewportY - this.originY) / this.scale;
    }

    /** Live root-local box of `el`. A read; never call one after a write. */
    box(el: HTMLElement): { top: number; bottom: number } {
        const rect = el.getBoundingClientRect();
        return { top: this.toLocal(rect.top), bottom: this.toLocal(rect.bottom) };
    }
}

/**
 * The spacers of a document in order, with a cursor that only moves forward.
 * `before` and `within` must be called in document order, which is how the
 * layout walk visits elements.
 */
export class ShiftIndex {
    private readonly list: HTMLElement[];
    private cursor = 0;
    private accumulated = 0;
    /** Displacement per spacer, measured at most once per pass. */
    private readonly displacement = new Map<HTMLElement, number>();

    constructor(
        private readonly store: SpacerStore,
        private readonly frame: Frame,
        root: HTMLElement
    ) {
        /*
         * Spacers only. A repeated header row is also something pagination put
         * into the document, but counting it here double-subtracts: its height
         * is already inside the measured height of the table that holds it.
         * Adding it was tried and measured — `naturalTop` went from +5px to
         * -84px and content began hanging past the page bottom instead.
         */
        this.list = Array.from(root.querySelectorAll<HTMLElement>(SPACER_SELECTOR));
    }

    /**
     * How far `spacer` actually moves the content after it.
     *
     * This is measured rather than taken from the store, because the offset the
     * store was asked for and the space the browser then gave are not always the
     * same number. A row break is an empty tbody, and table sections are laid out
     * on whole pixels, so one asked for 221.91px and got 222.90px. Natural
     * position is reconstructed by subtracting this total from a live box, so a
     * per-spacer error of that size lands directly in `naturalTop` and, from
     * there, in the break offset computed against it — which is what put the
     * first block of a page a few pixels above the page's content top, inside
     * the band the gap mask repaints.
     *
     * The line break is the one kind whose box height is not its displacement: it
     * is a float, so it contributes no block height at all, and what moves the
     * lines below it is the band it excludes — which is exactly the offset the
     * store holds. That is a difference in how the two shapes take part in
     * layout, not a special case for any document.
     */
    private displacementOf(spacer: HTMLElement): number {
        const known = this.displacement.get(spacer);
        if (known != undefined) return known;

        let value: number;

        if (this.store.kindOf(spacer) == 'line') {
            value = this.store.shiftOf(spacer);
        } else {
            // Frame coordinates, so a zoomed canvas measures in layout pixels —
            // the same space the offsets are written in.
            const box = this.frame.box(spacer);
            value = box.bottom - box.top;
        }

        this.displacement.set(spacer, value);
        return value;
    }

    /** Total displacement of the spacers that precede `el`. */
    before(el: HTMLElement): number {
        while (this.cursor < this.list.length) {
            const spacer = this.list[this.cursor];
            const position = el.compareDocumentPosition(spacer);
            if (!(position & Node.DOCUMENT_POSITION_PRECEDING)) break;

            this.accumulated += this.displacementOf(spacer);
            this.cursor += 1;
        }

        return this.accumulated;
    }

    /** Total displacement of the spacers inside `el`. Does not move the cursor. */
    within(el: HTMLElement): number {
        let total = 0;

        for (let index = this.cursor; index < this.list.length; index++) {
            const spacer = this.list[index];
            if (!el.contains(spacer)) break;
            total += this.displacementOf(spacer);
        }

        return total;
    }
}

const isInSpacer = (node: Node): boolean =>
    !!(node.parentElement as Element | null)?.closest(`[${SPACER_ATTR}]`);

/**
 * Line boxes of a block, in live root-local coordinates. Only called for blocks
 * that actually straddle a page boundary, and only while the pass is still in
 * its read phase.
 */
export const readLineBoxes = (block: HTMLElement, frame: Frame): LineBox[] => {
    const walker = block.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT, {
        acceptNode: (node) =>
            (node as Text).length && !isInSpacer(node)
                ? NodeFilter.FILTER_ACCEPT
                : NodeFilter.FILTER_REJECT,
    });

    const range = block.ownerDocument.createRange();
    const lines: LineBox[] = [];

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        range.selectNodeContents(node);

        for (const rect of Array.from(range.getClientRects())) {
            if (rect.height <= 0) continue;

            const top = frame.toLocal(rect.top);
            const bottom = frame.toLocal(rect.bottom);
            const current = lines[lines.length - 1];

            if (!current || top >= current.bottom - LINE_EPSILON) lines.push({ top, bottom });
            else if (bottom > current.bottom) current.bottom = bottom;
        }
    }

    return lines;
};

/** borderTop + paddingTop of a block, where its line-band coordinates start. */
export const readContentInset = (block: HTMLElement): number => {
    const style = block.ownerDocument.defaultView?.getComputedStyle(block);
    if (!style) return 0;

    return (parseFloat(style.borderTopWidth) || 0) + (parseFloat(style.paddingTop) || 0);
};

const FLOAT_HOSTS = new Set(['block', 'flow-root', 'list-item']);

/**
 * A line break is a float as wide as the block's content box, so it needs a block container
 * to float in and a box with width: in a box of no width the float excludes nothing and no line moves.
 */
export const readBreakable = (block: HTMLElement): boolean => {
    const style = block.ownerDocument.defaultView?.getComputedStyle(block);
    if (!style) return true;

    const width =
        block.clientWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0);

    return FLOAT_HOSTS.has(style.display) && width >= 1;
};
