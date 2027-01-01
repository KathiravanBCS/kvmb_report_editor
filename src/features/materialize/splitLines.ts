/*
 * Resolving a line index into a DOM position.
 *
 * `{ kind: 'lines', element, fromLine }` says "this paragraph continues on the
 * next page, starting at line N". `fromLine` is an index into the block's line
 * boxes - pure geometry. To cut the paragraph we need the DOM position where
 * line N begins: a `{ node, offset }` inside one of its text nodes.
 *
 * HOW THE POSITION IS FOUND
 * -------------------------
 * By measurement, never by estimation. For each text node in the block, a Range
 * is walked one character at a time and its client rects are read; the first
 * character whose rect sits on or below line N's top is where line N begins.
 * No characters-per-line guess, no string-length arithmetic, no word counting -
 * the layout engine is asked directly, exactly as readLineBoxes() asks it.
 *
 * A binary search over offsets does the walk in log time, because rect tops
 * increase monotonically through a text node: a character further along a
 * paragraph never renders above one before it.
 *
 * WHERE IT RUNS
 * -------------
 * Measurement happens on the LIVE element, which is the only tree with real
 * layout. The resulting positions are then translated onto the export clone
 * through an ordered text-node walk, and the cut is made there. The live DOM is
 * only ever read.
 *
 * All positions for a block are resolved BEFORE any of them is applied: an
 * extraction changes the layout, so a second measurement afterwards would be
 * against a document that no longer matches the page model.
 */

/** A resolved cut: `offset` characters into `node`. */
export interface SplitPoint {
    node: Text;
    offset: number;
}

/**
 * Line geometry for a range of one text node, in viewport coordinates.
 *
 * Injected so the browser uses `Range.getClientRects()` while tests supply their
 * own; jsdom implements no layout, so a test that relied on the real call would
 * measure nothing.
 */
export type MeasureRange = (node: Text, start: number, end: number) => { top: number }[];

/** The default: ask the layout engine, the same call readLineBoxes() makes. */
export const measureWithLayout: MeasureRange = (node, start, end) => {
    const range = node.ownerDocument.createRange();
    range.setStart(node, start);
    range.setEnd(node, end);

    return Array.from(range.getClientRects())
        .filter((rect) => rect.height > 0)
        .map((rect) => ({ top: rect.top }));
};

/** Rects on the same line merged, as the layout engine groups them. */
const LINE_EPSILON = 1;

/** Text nodes of a block in document order, skipping empty ones. */
const textNodesOf = (block: Node): Text[] => {
    const walker = block.ownerDocument!.createTreeWalker(block, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if ((node as Text).length > 0) nodes.push(node as Text);
    }

    return nodes;
};

/**
 * Tops of the block's line boxes, in viewport coordinates.
 *
 * Derived from the same per-text-node rects the split search uses, so the line
 * index this returns and the index the search resolves cannot disagree.
 */
const lineTopsOf = (nodes: Text[], measure: MeasureRange): number[] => {
    const tops: number[] = [];

    for (const node of nodes) {
        for (const rect of measure(node, 0, node.length)) {
            const last = tops[tops.length - 1];
            if (last == undefined || rect.top >= last + LINE_EPSILON) tops.push(rect.top);
        }
    }

    return tops;
};

/**
 * The first offset in `node` that renders at or below `top`, or null when the
 * whole node sits above it.
 *
 * Binary search: a character later in the flow never renders on an earlier line,
 * so "is offset k at or below top?" is monotonic in k.
 */
const firstOffsetAtOrBelow = (
    node: Text,
    top: number,
    measure: MeasureRange
): number | null => {
    const atOrBelow = (offset: number): boolean => {
        if (offset >= node.length) return false;

        // One character's box: its own line is the line it belongs to.
        const rects = measure(node, offset, offset + 1);
        const rect = rects[rects.length - 1];

        return rect != undefined && rect.top >= top - LINE_EPSILON;
    };

    if (!atOrBelow(node.length - 1)) return null;

    let low = 0;
    let high = node.length - 1;

    while (low < high) {
        const mid = (low + high) >> 1;
        if (atOrBelow(mid)) high = mid;
        else low = mid + 1;
    }

    return low;
};

/**
 * Where each of `fromLines` begins inside `block`, measured on the live tree.
 *
 * Returns one entry per requested line, in the order asked. A line that cannot
 * be located - because the block has fewer lines than the model believes, which
 * means the geometry has moved since pagination settled - yields null, and the
 * caller reports it rather than cutting in the wrong place.
 */
export const resolveSplitPoints = (
    block: HTMLElement,
    fromLines: number[],
    measure: MeasureRange = measureWithLayout
): (SplitPoint | null)[] => {
    const nodes = textNodesOf(block);
    if (nodes.length == 0) return fromLines.map(() => null);

    const tops = lineTopsOf(nodes, measure);

    return fromLines.map((line) => {
        // Line 0 is the head of the block; it is never a cut.
        if (line <= 0 || line >= tops.length) return null;

        const target = tops[line];

        for (const node of nodes) {
            const offset = firstOffsetAtOrBelow(node, target, measure);
            if (offset != null) return { node, offset };
        }

        return null;
    });
};

/**
 * Text nodes of `from` mapped onto the matching text nodes of `to`.
 *
 * The clone was produced by cloneNode(true), so both trees hold the same text
 * nodes in the same order. Walking them together is what lets a position
 * measured on the live element be applied to the clone.
 */
export const mapTextNodes = (from: Node, to: Node): Map<Text, Text> => {
    const source = textNodesOf(from);
    const target = textNodesOf(to);
    const map = new Map<Text, Text>();

    // A mismatch means the clone is not a faithful copy; the caller treats an
    // unmapped node as unresolvable rather than cutting at the wrong offset.
    const count = Math.min(source.length, target.length);
    for (let index = 0; index < count; index++) map.set(source[index], target[index]);

    return map;
};

/**
 * Marks the half of an inline element that a page break cut it into.
 *
 * An element the cut runs through exists on both pages afterwards — that is
 * what keeps a hyperlink clickable, and bold text bold, on either side of the
 * break — but only one of them is a new element. Anything counting elements by
 * identity has to know which is which, or a link spanning a page boundary reads
 * as a link that appeared twice.
 */
export const SPLIT_CONTINUATION_ATTR = 'data-kvmb-split-continuation';

/**
 * Cuts `block` at `point`, returning the tail as a new block.
 *
 * The tail keeps the block's own tag and attributes, and every inline wrapper
 * the cut falls inside is reproduced around it: extractContents() rebuilds the
 * ancestor chain of the extracted content, so a cut inside <strong> leaves the
 * bold on both halves and a link after the cut arrives whole.
 *
 * `block` is mutated - it is an export clone, never the live tree.
 */
export const cutBlockAt = (block: HTMLElement, point: SplitPoint): HTMLElement => {
    const doc = block.ownerDocument;
    const range = doc.createRange();

    range.setStart(point.node, point.offset);
    range.setEndAfter(block.lastChild ?? point.node);

    /*
     * The wrappers the range only partially contains — the chain from the cut
     * up to the block — are the ones extractContents() will copy into the tail.
     * Counted before the cut, because afterwards the head no longer holds the
     * extracted content and the chain cannot be walked from `point`.
     */
    let depth = 0;
    for (
        let node = point.node.parentElement;
        node && node != block && block.contains(node);
        node = node.parentElement
    ) {
        depth += 1;
    }

    const tail = doc.createElement(block.tagName);
    for (const attribute of Array.from(block.attributes)) {
        tail.setAttribute(attribute.name, attribute.value);
    }

    tail.appendChild(range.extractContents());

    // Those copies arrive as the tail's leading element chain, outermost first.
    let copy: Element | null = tail.firstElementChild;
    for (let level = 0; level < depth && copy; level++) {
        copy.setAttribute(SPLIT_CONTINUATION_ATTR, '');
        copy = copy.firstElementChild;
    }

    return tail;
};

/**
 * Splits `block` into one fragment per run, cutting at every point.
 *
 * Points arrive in document order, which is how the page model records them:
 * runs carry strictly increasing `fromLine`. The cuts are nevertheless applied
 * BACK TO FRONT, and that ordering is load-bearing.
 *
 * `extractContents()` removes the tail from the text node it starts in, leaving
 * that node truncated in the head half; the extracted text becomes a NEW node in
 * the tail. Cutting front-to-back therefore invalidates every later offset -
 * a second cut at offset 4240 in a node that the first cut shortened to 160
 * characters throws IndexSizeError. Cutting from the last point backwards only
 * ever removes content that lies after the offsets still to be used, so each
 * remaining point stays valid without re-measuring.
 */
export const splitBlock = (block: HTMLElement, points: SplitPoint[]): HTMLElement[] => {
    const tails: HTMLElement[] = [];

    for (let index = points.length - 1; index >= 0; index--) {
        tails.push(cutBlockAt(block, points[index]));
    }

    // `block` is now the head; the tails were produced last-first.
    return [block, ...tails.reverse()];
};
