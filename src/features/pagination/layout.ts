/*
 * The page layout engine.
 *
 * A pass is strictly phased, and that is the whole performance argument:
 *
 *   0. writes  - zero the line bands of dirty blocks, whose natural line
 *                positions cannot be recovered arithmetically
 *   1. reads   - re-measure dirty blocks only; clean blocks come from cache
 *   2. solve   - page fitting, pure arithmetic in natural space, no DOM
 *   3. writes  - apply only the spacer offsets that actually changed
 *
 * Because no read ever follows a write inside a pass, the browser reflows once,
 * however many pages moved. The previous engine measured after every break,
 * which cost one full-document reflow per page.
 *
 * The solve needs no measurement because live and natural positions differ only
 * by the offsets emitted above a block, and those are a running total:
 *
 *     live(block) = natural(block) + applied
 *
 * The engine never touches selection, focus or scroll. Typing is RoosterJS's
 * and the browser's business.
 */
import {
    allowsWidows,
    asSpacer,
    carriesBreakOnly,
    classify,
    containsHardBreak,
    isSpacer,
    keepsLines,
    keepsWithNext,
    outermostAt,
    previousBlock,
} from './blocks';
import { Frame, ShiftIndex, readBreakable, readContentInset, readLineBoxes } from './measure';
import type { Geometry, GeometryCache, LineBox } from './measure';
import { PageBuilder } from './pageModel';
import type { Page, PageItem } from './pageModel';
import { getPageAt } from './pageGeometry';
import type { PageMetrics, PageReserve } from './pageGeometry';
import { getSpacerStore } from './spacers';
import type { SpacerStore } from './spacers';
import { syncRepeatedHeaders } from './tableHeaders';
import { contentRows, headerRowsOf, isRepeatedHeader } from '../tables/repeatHeader';

const FIT_EPSILON = 0.5;
const ORPHAN_MIN = 2;
const WIDOW_MIN = 2;
const MAX_SPLITS_PER_BLOCK = 512;
const MAX_KEEP_CHAIN = 24;
/** Only the footnote reserve can change between solves, and it converges in one. */
const MAX_SOLVES = 2;

export interface OrphanReport {
    top: number;
    bottom: number;
    page: number;
    tag: string;
    sample: string;
}

export interface LayoutResult {
    pageCount: number;
    overflowCount: number;
    footnotePages: Map<string, number>;
    orphans: OrphanReport[];
    pages: readonly Page[];
    /** Blocks re-measured this pass. Zero means every page came from cache. */
    measured: number;
    /** Spacer offsets written this pass. */
    written: number;
    solves: number;
    /** Page the walk stopped on, or -1 if it ran to the end of the document. */
    stoppedAt: number;
    /*
     * Blocks whose cached geometry the pass may have invalidated by adding or
     * dropping a break beside them: an active spacer stops the margins either
     * side from collapsing, so the gap changes by the collapsed margin, which no
     * running total can predict. Re-measured next pass, which then settles.
     */
    recheck: HTMLElement[];
}

export interface LayoutRequest {
    root: HTMLElement;
    metrics: PageMetrics;
    cache: GeometryCache;
    /** Elements touched since the last pass, with their ancestors. */
    dirty: Set<HTMLElement>;
    /** Ignore the cache: page geometry or width changed under the document. */
    full: boolean;
    measureFootnotes?: (footnotePages: Map<string, number>) => number[];
}

/** A break the solve decided on. Nothing is written until the plan is applied. */
type Instruction =
    | { kind: 'before'; target: HTMLElement; offset: number }
    | { kind: 'line'; block: HTMLElement; index: number; band: number; gap: number; shift: number }
    | { kind: 'row'; row: HTMLTableRowElement; offset: number };

/** What the walk recorded about a block, so later breaks can refer back to it. */
interface Placed {
    naturalTop: number;
    height: number;
    /** Offset in force when it was placed; its live top is the sum of the two. */
    applied: number;
    page: number;
}

/** Walk state on entry to a top-level block, against which a later pass stops. */
interface Mark {
    liveTop: number;
    page: number;
    itemIndex: number;
    planIndex: number;
    overflowCount: number;
}

/** The last settled pass, kept so the next one can reuse the tail it did not walk. */
interface Snapshot {
    marks: WeakMap<HTMLElement, Mark>;
    pages: readonly Page[];
    plan: Instruction[];
    pageCount: number;
    overflowCount: number;
}

const snapshots = new WeakMap<HTMLElement, Snapshot>();

interface SolveResult {
    plan: Instruction[];
    pages: readonly Page[];
    pageCount: number;
    overflowCount: number;
    orphans: OrphanReport[];
    footnotePages: Map<string, number>;
    measured: number;
    marks: WeakMap<HTMLElement, Mark>;
    stoppedAt: number;
}

const childElements = (el: HTMLElement): HTMLElement[] =>
    Array.from(el.children).filter((child) => !isSpacer(child)) as HTMLElement[];

class Pass {
    readonly builder: PageBuilder;
    readonly plan: Instruction[] = [];
    readonly placed = new Map<HTMLElement, Placed>();
    readonly orphans: OrphanReport[] = [];
    /** Items carried off page `from` from index `at` by a keep chain; see layoutDocument. */
    readonly relocations: { from: number; at: number }[] = [];
    /** Targets a break has already been emitted before, to keep them unique. */
    private readonly broken = new Set<HTMLElement>();

    /** Total offset emitted above the walk's current position. */
    applied = 0;
    overflowCount = 0;
    measured = 0;

    readonly shift: ShiftIndex;
    /** Offset that was in force above each element when it was measured. */
    private readonly shiftAt = new Map<HTMLElement, number>();

    constructor(
        readonly root: HTMLElement,
        readonly frame: Frame,
        readonly store: SpacerStore,
        readonly cache: GeometryCache,
        readonly dirty: Set<HTMLElement>,
        readonly full: boolean,
        private readonly metrics: PageMetrics,
        reserve: PageReserve
    ) {
        this.builder = new PageBuilder(metrics, reserve);
        this.shift = new ShiftIndex(store, frame, root);
    }

    isDirty(el: HTMLElement): boolean {
        return this.full || this.dirty.has(el);
    }

    rememberShift(el: HTMLElement, value: number): void {
        this.shiftAt.set(el, value);
    }

    /** Natural line boxes of a block, measured on first need and then cached. */
    linesOf(el: HTMLElement, naturalTop: number, geom: Geometry): LineBox[] {
        if (geom.lines) return geom.lines;

        const base = (this.shiftAt.get(el) ?? 0) + naturalTop;
        geom.lines = readLineBoxes(el, this.frame).map((line) => ({
            top: line.top - base,
            bottom: line.bottom - base,
        }));

        if (geom.contentInset == null) geom.contentInset = readContentInset(el);

        return geom.lines;
    }

    record(el: HTMLElement, naturalTop: number, height: number): void {
        this.placed.set(el, {
            naturalTop,
            height,
            applied: this.applied,
            page: this.builder.index,
        });
    }

    /** Live top of an already-placed block, in this pass's coordinates. */
    liveTopOf(el: HTMLElement): number | null {
        const placed = this.placed.get(el);
        return placed ? placed.naturalTop + placed.applied : null;
    }

    /** False when no break was emitted, so nothing above `target` moved. */
    emitBefore(target: HTMLElement, offset: number): boolean {
        if (offset <= FIT_EPSILON) return false;

        // A keep chain can resolve two blocks to the same anchor. Breaking there
        // twice would move the chain a page further than either block asked for,
        // so the second request is dropped and the block it belonged to is
        // reported as overflow instead.
        if (this.broken.has(target)) return false;

        this.broken.add(target);
        this.plan.push({ kind: 'before', target, offset });
        this.applied += offset;
        return true;
    }

    /**
     * A break before `anchor` moved it, and every block after it already placed on page `from`,
     * by `offset` onto the current page; the page model and the placement records follow them.
     */
    relocate(anchor: HTMLElement, from: number, offset: number): void {
        const owner = (item: PageItem) => (item.kind == 'rows' ? item.table : item.element);
        const at = this.builder.carryOver(from, (item) => {
            const element = owner(item);
            return element == anchor || anchor.contains(element);
        });
        if (at < 0) return;

        this.relocations.push({ from, at });

        for (const [element, placed] of this.placed) {
            const after =
                element == anchor ||
                !!(anchor.compareDocumentPosition(element) & Node.DOCUMENT_POSITION_FOLLOWING);
            if (placed.page != from || !after) continue;

            placed.page = this.builder.index;
            placed.applied += offset;
        }
    }

    emitRow(row: HTMLTableRowElement, offset: number): void {
        if (offset <= FIT_EPSILON) return;

        this.plan.push({ kind: 'row', row, offset });
        this.applied += offset;
    }

    /** `shift` is how far the break really moves what follows, when that is not `gap`. */
    emitLine(block: HTMLElement, index: number, band: number, gap: number, shift = gap): void {
        this.plan.push({ kind: 'line', block, index, band: Math.max(0, band), gap, shift });
        this.applied += shift;
    }

    reportOverflow(el: HTMLElement, top: number, bottom: number): void {
        this.overflowCount += 1;

        if (!import.meta.env?.DEV) return;

        this.orphans.push({
            top,
            bottom,
            page: getPageAt(top, this.metrics),
            tag: el.tagName.toLowerCase(),
            sample: (el.textContent ?? '').trim().slice(0, 60),
        });
    }
}

/**
 * Walks one list of siblings, handing out natural geometry. Only a dirty sibling
 * is measured, plus the one directly after it: a dirty block can have changed
 * the margin it collapses with its successor, and that gap belongs to the
 * successor. Everything further down the list keeps its cached gap, which no
 * edit above can invalidate.
 */
class Siblings {
    /** Natural bottom of the sibling handed out last. */
    private bottom: number;
    private recalibrate = false;

    constructor(parentTop: number, private readonly pass: Pass) {
        this.bottom = parentTop;
    }

    next(el: HTMLElement): { geom: Geometry; naturalTop: number } {
        const cached = this.pass.full ? undefined : this.pass.cache.get(el);
        const dirty = this.pass.isDirty(el) || !cached;
        const shiftBefore = this.pass.shift.before(el);

        this.pass.rememberShift(el, shiftBefore);

        if (cached && !dirty && !this.recalibrate) {
            const naturalTop = this.bottom + cached.gap;
            this.bottom = naturalTop + cached.height;
            return { geom: cached, naturalTop };
        }

        const box = this.pass.frame.box(el);
        const own = this.pass.shift.within(el);
        const naturalTop = box.top - shiftBefore;
        const height = box.bottom - box.top - own;

        this.pass.measured += 1;
        this.recalibrate = dirty;

        const geom: Geometry = {
            gap: naturalTop - this.bottom,
            height,
            // A clean element only being re-read for its gap keeps whatever it
            // already measured.
            lines: dirty ? null : (cached?.lines ?? null),
            contentInset: dirty ? null : (cached?.contentInset ?? null),
            breakable: dirty ? null : (cached?.breakable ?? null),
        };

        this.pass.cache.set(el, geom);
        this.bottom = naturalTop + height;

        return { geom, naturalTop };
    }
}

/**
 * The first block of the keep-with-next chain ending at `el`, so a break lands
 * before the whole chain rather than inside it. Falls back to `el` when the
 * chain would not fit on a page of its own anyway.
 */
const keepChainStart = (el: HTMLElement, pass: Pass): HTMLElement => {
    const own = pass.placed.get(el);
    if (!own) return el;

    let start = el;

    for (let guard = 0; guard < MAX_KEEP_CHAIN; guard++) {
        const previous = previousBlock(start, pass.root);
        if (!previous || !keepsWithNext(previous)) break;

        const before = pass.placed.get(previous);
        if (!before) break;

        const height = own.naturalTop + own.height - before.naturalTop;
        if (height > pass.builder.bodyHeight(pass.builder.index + 1) - FIT_EPSILON) break;

        start = previous;
    }

    if (start == el) return el;

    const outer = outermostAt(start, pass.root);
    return pass.placed.has(outer) ? outer : start;
};

/** Moves a whole block, and any chain it must stay with, onto the next page. */
const moveWhole = (el: HTMLElement, naturalTop: number, geom: Geometry, pass: Pass) => {
    // Recorded before the break so the keep chain can measure back through it,
    // and again after, to correct the page it ended up on.
    pass.record(el, naturalTop, geom.height);

    const anchor = keepChainStart(el, pass);
    const anchorTop = pass.liveTopOf(anchor) ?? naturalTop + pass.applied;

    /*
     * A block already sitting at the top of its page has nothing to be moved
     * past: breaking would open a fresh page and leave the one it was on empty.
     * That is the case for a block taller than the body, which never fits and
     * would otherwise be pushed forward one page on every pass.
     */
    const atPageTop =
        anchorTop <= pass.builder.contentTop(pass.builder.index) + FIT_EPSILON;

    if (!atPageTop) {
        const leaving = pass.builder.index;
        const offset = pass.builder.break() - anchorTop;
        if (pass.emitBefore(anchor, offset)) pass.relocate(anchor, leaving, offset);
    }

    pass.builder.assign({ kind: 'block', element: el });
    pass.record(el, naturalTop, geom.height);

    const top = naturalTop + pass.applied;
    const bottom = top + geom.height;

    /*
     * Taller than the body even on a page of its own: it cannot be split, so it
     * spills across the pages below it.
     *
     * The cursor still advances to the page its bottom falls on - later content
     * must start after it, not on top of it - but every page it crosses is
     * recorded as holding it. Those pages ARE covered by this block; leaving
     * them with no items would describe them as blank when a reader sees the
     * block's middle on them, and an exporter would then emit an empty page.
     */
    if (bottom > pass.builder.contentBottom(pass.builder.index) + FIT_EPSILON) {
        pass.reportOverflow(el, top, bottom);

        const from = pass.builder.index;
        pass.builder.advanceTo(bottom);

        for (let page = from + 1; page <= pass.builder.index; page++) {
            pass.builder.assignTo(page, { kind: 'block', element: el });
        }
    }
};

/**
 * Splits a paragraph between line boxes. The break is a shaped float at the head
 * of the block, so no text node is touched and the content model is unchanged;
 * band `y` is simply the distance from the previous split line to this one.
 */
const layoutText = (
    el: HTMLElement,
    naturalTop: number,
    geom: Geometry,
    pass: Pass
): boolean => {
    // A split the browser cannot honour would leave the model describing lines that never moved.
    geom.breakable ??= readBreakable(el);
    if (!geom.breakable) return false;

    const lines = pass.linesOf(el, naturalTop, geom);
    // A Word paragraph with widow control off may leave one line on either page.
    const orphanMin = allowsWidows(el) ? 1 : ORPHAN_MIN;
    const widowMin = allowsWidows(el) ? 1 : WIDOW_MIN;
    if (lines.length < orphanMin + widowMin) return false;

    /*
     * Text rects cover glyphs, not line boxes: two boxes meet halfway between their glyphs. The band
     * starts at the glyph top (at the box edge it catches the line above), so the box moves half a leading more.
     */
    const lineTop = (index: number) =>
        index > 0 ? (lines[index - 1].bottom + lines[index].top) / 2 : lines[index].top;
    const lineBottom = (index: number) =>
        index < lines.length - 1 ? lineTop(index + 1) : Math.max(lines[index].bottom, geom.height);

    let placedAny = false;
    let fromLine = 0;
    let breakIndex = 0;
    let previousSplit = geom.contentInset ?? 0;

    for (let guard = 0; guard < MAX_SPLITS_PER_BLOCK; guard++) {
        const limit = pass.builder.contentBottom(pass.builder.index);
        const base = naturalTop + pass.applied;

        if (base + lineBottom(lines.length - 1) <= limit + FIT_EPSILON) break;

        let fitting = -1;
        for (let index = fromLine; index < lines.length; index++) {
            if (base + lineBottom(index) > limit + FIT_EPSILON) break;
            fitting = index;
        }

        if (fitting + 1 - fromLine < orphanMin) break;

        let split = fitting + 1;
        if (lines.length - split < widowMin) split = lines.length - widowMin;
        if (split >= lines.length || split - fromLine < orphanMin) break;

        /*
         * Everything that can refuse the split is settled BEFORE anything is
         * committed. `peekBreak` reports where the next page would begin without
         * opening it, so a gap too small to be worth a spacer leaves the builder
         * exactly as it was.
         *
         * Committing first and validating second used to leave two artifacts
         * behind on that path: a page the cursor had advanced onto but nothing
         * was ever assigned to, and a `lines` run for a break that emitLine then
         * never wrote a spacer for - so the page model claimed a split the DOM
         * did not implement, and the pass did not settle.
         */
        const gap = pass.builder.peekBreak() - (base + lines[split].top);
        if (gap <= FIT_EPSILON) break;

        // Committed from here: the head run, the page, then the tail run.
        if (!placedAny) pass.builder.assign({ kind: 'lines', element: el, fromLine: 0 });

        /*
         * The band starts mid-line, not at the glyph top: half a leading above the box edge, display scaling
         * rounds the line above into the band and it moves too. The float still ends where the line must land.
         */
        const middle = (lines[split].top + lines[split].bottom) / 2;
        const drop = gap - (middle - lines[split].top);
        const band = drop > FIT_EPSILON ? middle : lines[split].top;

        pass.builder.break();
        pass.emitLine(
            el,
            breakIndex,
            band - previousSplit,
            drop > FIT_EPSILON ? drop : gap,
            gap + lines[split].top - lineTop(split)
        );
        pass.builder.assign({ kind: 'lines', element: el, fromLine: split });

        // The next band is measured from where this float ends: the moved line's box top, not its glyphs.
        previousSplit = lineTop(split);
        fromLine = split;
        breakIndex += 1;
        placedAny = true;
    }

    if (!placedAny) return false;

    // Not re-recorded: layoutBlock already placed this block, and `applied` has
    // since grown by the bands *inside* it, which do not move its own top.
    const bottom = naturalTop + pass.applied + geom.height;
    if (bottom > pass.builder.contentBottom(pass.builder.index) + FIT_EPSILON) {
        pass.reportOverflow(el, naturalTop + pass.applied, bottom);
        pass.builder.advanceTo(bottom);
    }

    return true;
};

/**
 * Height the repeated header will occupy at the top of a continuation of
 * `table`, in CSS px, or 0 for a table that repeats nothing.
 *
 * A break inside a table has to budget for this: the clone is cloned in ABOVE
 * the row the break lands on, so the row starts one header lower than the page's
 * content top. Leave it out and the clone is pushed up into the page gap, where
 * it paints outside the body box and reads as a missing header.
 *
 * Preferring a clone that already exists is the point: a header cell can wrap to
 * a different number of lines in a continuation than in the source row, and only
 * the real clone knows its own height. The source row is the first-pass estimate,
 * and `recheck` re-runs the pass once the clone exists to settle the difference.
 */
const repeatHeight = (table: HTMLTableElement, pass: Pass): number => {
    const existing = Array.from(table.rows).find(isRepeatedHeader);
    if (existing) {
        const box = pass.frame.box(existing);
        return box.bottom - box.top;
    }

    let total = 0;
    for (const row of headerRowsOf(table)) {
        const box = pass.frame.box(row);
        total += box.bottom - box.top;
    }

    return total;
};

/*
 * Assigns rows to pages. A row taller than a whole page gets its own page and is
 * then stepped over: the strategy for an unsplittable row is deterministic
 * overflow, never a search that could move it back and forth between two pages.
 */
const layoutTable = (
    table: HTMLTableElement,
    naturalTop: number,
    pass: Pass
): boolean => {
    // Repeated header clones are layout only: counting one would shift every row
    // index after it and put the page model out of step with the table it names.
    const rows = contentRows(table);
    if (rows.length == 0) return false;

    const siblings = new Siblings(naturalTop, pass);
    let placedAny = false;

    /*
     * Height the repeat will add at the top of every continuation. Read once,
     * in the read phase, and then used as pure arithmetic - a per-row read would
     * be a reflow per row.
     */
    const repeat = repeatHeight(table, pass);


    for (let index = 0; index < rows.length; index++) {
        const row = rows[index];
        const { geom: rowGeom, naturalTop: rowNatural } = siblings.next(row);

        pass.builder.advanceTo(rowNatural + pass.applied);

        /*
         * KNOWN GAP: the repeated header takes room at the top of a continuation,
         * and that room is not charged here, so the LAST row of a continuation can
         * overflow its page bottom by up to one header height. Measured on the
         * reference document: two rows, by 2px and 22px.
         *
         * Reserving it naively (subtracting the header height from this bottom)
         * double-charges, because the clone is real height already inside the
         * table's measured box and so is also carried in `pass.applied`. The two
         * have to be reconciled together rather than toggled independently.
         */
        if (
            rowNatural + pass.applied + rowGeom.height <=
            pass.builder.contentBottom(pass.builder.index) + FIT_EPSILON
        ) {
            pass.builder.assignRow(table, index);
            continue;
        }

        /*
         * A break here would strand the header rows alone at the foot of the
         * page: they fit, the first data row did not, so the page ends with a
         * header band and nothing under it while the data starts overleaf. Word
         * never leaves a repeated header without at least one row beneath it, so
         * the break moves up to the header instead and the whole group travels.
         *
         * Only when the header is genuinely what precedes this row — `index`
         * equal to the header count — and only for a header the repeat rule
         * actually recognises, so a table whose first row is data is unaffected.
         */
        const header = headerRowsOf(table).length;
        const stranded = header > 0 && index == header;

        // Taken before the break, which moves the cursor off it.
        const leaving = pass.builder.index;

        const target = pass.builder.break();

        if (index == 0 || stranded) {
            const anchor = keepChainStart(table, pass);
            const offset = target - (pass.liveTopOf(anchor) ?? naturalTop + pass.applied);
            if (pass.emitBefore(anchor, offset)) pass.relocate(anchor, leaving, offset);
        } else {
            /*
             * The spacer sits ABOVE the clone, so what it has to land on the
             * page top is the CLONE, and the row follows one header below it.
             * The row's destination is therefore `target + repeat`.
             *
             * `repeat` is not double counted by this: it is the clone's height
             * measured where the clone already is, and the offset positions the
             * pair as a unit. Leave it out and the clone is pushed up out of the
             * body box - the invisible header - because the spacer would put the
             * ROW on the page top with the clone hanging above it in the gap.
             */
            pass.emitRow(row, target + repeat - (rowNatural + pass.applied));
        }

        // The header travelled with the break, so the page it was briefly
        // recorded on no longer holds it; re-record it here, ahead of the row
        // that pulled it across.
        // Header rows the relocation already carried over are not withdrawn twice.
        if (stranded && pass.builder.withdrawRows(leaving, table) > 0) {
            for (let back = 0; back < header; back++) pass.builder.assignRow(table, back);
        }

        pass.builder.assignRow(table, index);
        placedAny = true;


        const top = rowNatural + pass.applied;
        const bottom = top + rowGeom.height;

        // Still overflowing after its own page break: oversized and unsplittable.
        if (bottom > pass.builder.contentBottom(pass.builder.index) + FIT_EPSILON) {
            pass.reportOverflow(row, top, bottom);
            pass.builder.advanceTo(bottom);
        }
    }

    return placedAny;
};

const layoutBlock = (el: HTMLElement, naturalTop: number, geom: Geometry, pass: Pass) => {
    const kind = classify(el);
    const top = naturalTop + pass.applied;

    if (kind == 'hardbreak') {
        if (top > pass.builder.contentTop(pass.builder.index) + FIT_EPSILON) {
            pass.emitBefore(el, pass.builder.break() - top);
        }

        pass.builder.assign({ kind: 'block', element: el });
        pass.record(el, naturalTop, geom.height);
        return;
    }

    pass.builder.advanceTo(top);
    pass.record(el, naturalTop, geom.height);

    const descend = kind == 'container' && containsHardBreak(el);
    const fits =
        naturalTop + pass.applied + geom.height <=
        pass.builder.contentBottom(pass.builder.index) + FIT_EPSILON;

    if (!descend && fits) {
        // A table that fits is still recorded row-wise, so page assignment reads
        // the same whether or not the table ended up being split.
        const rows = kind == 'table' ? contentRows(el as HTMLTableElement).length : 0;

        if (rows > 0) pass.builder.assignRows(el as HTMLTableElement, 0, rows - 1);
        else pass.builder.assign({ kind: 'block', element: el });
        return;
    }

    // Blank, with a page break straight after it: it hangs below this page rather
    // than opening a page that holds nothing before the break closes it again.
    if (kind == 'text' && carriesBreakOnly(el)) {
        pass.builder.assign({ kind: 'block', element: el });
        return;
    }

    if (kind == 'container') {
        const children = childElements(el);
        if (children.length > 0) {
            layoutList(children, naturalTop, pass);
            return;
        }
    }

    if (kind == 'table' && layoutTable(el as HTMLTableElement, naturalTop, pass)) return;

    if (
        !keepsLines(el) &&
        (kind == 'text' || kind == 'container') &&
        layoutText(el, naturalTop, geom, pass)
    ) {
        return;
    }

    moveWhole(el, naturalTop, geom, pass);
};

function layoutList(children: HTMLElement[], parentTop: number, pass: Pass): void {
    const siblings = new Siblings(parentTop, pass);

    for (const child of children) {
        const { geom, naturalTop } = siblings.next(child);
        layoutBlock(child, naturalTop, geom, pass);
    }
}

/*
 * Walks the top level, and stops as soon as the layout provably stops moving: a
 * block past every edit that starts at the same position, on the same page, with
 * the same breaks emitted above it as last time cannot lay out any differently,
 * so the rest of the document is taken from the previous pass instead of being
 * recomputed. Typing a character on page 73 of 100 ends the walk at page 74.
 */
const layoutDocument = (
    children: HTMLElement[],
    pass: Pass,
    snapshot: Snapshot | null,
    marks: WeakMap<HTMLElement, Mark>
): Mark | null => {
    const siblings = new Siblings(0, pass);

    // The sibling after the last dirty one is re-measured for its gap, so it is
    // the first block whose state is comparable again.
    let floor = 0;
    if (snapshot) {
        for (let index = children.length - 1; index >= 0; index--) {
            if (pass.isDirty(children[index]) || !pass.cache.get(children[index])) {
                floor = index + 2;
                break;
            }
        }
    }

    for (let index = 0; index < children.length; index++) {
        const child = children[index];
        const { geom, naturalTop } = siblings.next(child);
        const page = pass.builder.index;
        const mark: Mark = {
            liveTop: naturalTop + pass.applied,
            page,
            itemIndex: pass.builder.pages[page].items.length,
            planIndex: pass.plan.length,
            overflowCount: pass.overflowCount,
        };

        if (snapshot && index >= floor) {
            const previous = snapshot.marks.get(child);

            if (
                previous &&
                previous.page == mark.page &&
                previous.itemIndex == mark.itemIndex &&
                previous.planIndex == mark.planIndex &&
                previous.overflowCount == mark.overflowCount &&
                Math.abs(previous.liveTop - mark.liveTop) < FIT_EPSILON
            ) {
                return mark;
            }
        }

        marks.set(child, mark);

        const relocated = pass.relocations.length;
        layoutBlock(child, naturalTop, geom, pass);

        // A mark that counted items a keep chain then carried off its page cannot be resumed from.
        for (const { from, at } of pass.relocations.slice(relocated)) {
            for (let back = index; back >= 0; back--) {
                const earlier = marks.get(children[back]);
                if (earlier && (earlier.page != from || earlier.itemIndex <= at)) break;
                marks.delete(children[back]);
            }
        }
    }

    return null;
};

/** Each split block's line runs as [fromLine, page], in page order. */
const lineRuns = (pages: readonly Page[]): Map<HTMLElement, [number, number][]> => {
    const runs = new Map<HTMLElement, [number, number][]>();

    for (const page of pages) {
        for (const item of page.items) {
            if (item.kind != 'lines') continue;
            runs.set(item.element, [...(runs.get(item.element) ?? []), [item.fromLine, page.index]]);
        }
    }

    return runs;
};

/** The line of `block` that `marker` sits on. Bands move lines but never reorder them. */
const lineOf = (block: HTMLElement, marker: HTMLElement, frame: Frame): number => {
    const box = frame.box(marker);
    const middle = (box.top + box.bottom) / 2;
    const lines = readLineBoxes(block, frame);

    let index = 0;
    while (index + 1 < lines.length && lines[index + 1].top <= middle) index += 1;

    return index;
};

/** Footnote markers, resolved from the page the line holding each one landed on. */
const assignFootnotes = (pass: Pass): Map<string, number> => {
    const pages = new Map<string, number>();
    const runs = lineRuns(pass.builder.pages);

    for (const marker of Array.from(
        pass.root.querySelectorAll<HTMLElement>('.footnote-ref[data-footnote-id]')
    )) {
        const id = marker.getAttribute('data-footnote-id');
        if (!id) continue;

        let node: HTMLElement | null = marker;
        while (node && node != pass.root && !pass.placed.has(node)) node = node.parentElement;

        let page = node ? (pass.placed.get(node)?.page ?? 0) : 0;

        // In a paragraph split across pages the note goes with its reference, not the first page.
        const split = node ? runs.get(node) : undefined;
        if (node && split && split.length > 1) {
            const line = lineOf(node, marker, pass.frame);
            for (const [fromLine, onPage] of split) if (fromLine <= line) page = onPage;
        }

        pages.set(id, page);
        pass.builder.assignFootnote(page, id);
    }

    return pages;
};

const solveOnce = (
    request: LayoutRequest,
    reserve: PageReserve,
    full: boolean,
    snapshot: Snapshot | null
): SolveResult => {
    const { root, metrics, cache, dirty } = request;
    const frame = new Frame(root);
    const store = getSpacerStore(root);
    const pass = new Pass(root, frame, store, cache, dirty, full, metrics, reserve);
    const marks = snapshot?.marks ?? new WeakMap<HTMLElement, Mark>();

    const stop = layoutDocument(childElements(root), pass, snapshot, marks);

    if (!stop || !snapshot) {
        return {
            plan: pass.plan,
            pages: pass.builder.pages,
            pageCount: pass.builder.pageCount,
            overflowCount: pass.overflowCount,
            orphans: pass.orphans,
            footnotePages: assignFootnotes(pass),
            measured: pass.measured,
            marks,
            stoppedAt: -1,
        };
    }

    // Splice the untouched tail back on. The page the walk stopped inside is the
    // only one built from both halves.
    const built = pass.builder.pages;
    const pages: Page[] = built.slice(0, stop.page);
    const tail = snapshot.pages[stop.page];

    pages.push({
        ...built[stop.page],
        items: built[stop.page].items.concat(tail ? tail.items.slice(stop.itemIndex) : []),
    });

    for (let page = stop.page + 1; page < snapshot.pages.length; page++) {
        pages.push(snapshot.pages[page]);
    }

    return {
        plan: pass.plan.concat(snapshot.plan.slice(stop.planIndex)),
        pages,
        pageCount: snapshot.pageCount,
        overflowCount:
            pass.overflowCount + (snapshot.overflowCount - stop.overflowCount),
        orphans: pass.orphans,
        footnotePages: new Map(),
        measured: pass.measured,
        marks,
        stoppedAt: stop.page,
    };
};

/** Line spacers of a block, in break order, at the head of its children. */
const lineSpacersOf = (block: HTMLElement, store: SpacerStore): HTMLElement[] =>
    (Array.from(block.children) as HTMLElement[]).filter(
        (child) => asSpacer(child) && store.kindOf(child) == 'line'
    );

const ensureLineSpacer = (block: HTMLElement, index: number, store: SpacerStore): HTMLElement => {
    const existing = lineSpacersOf(block, store);
    const reusable = existing[index];
    if (reusable) return reusable;

    const spacer = store.createLine();
    // Kept at the head of the block in break order; clear:both stacks each later
    // break's box below the earlier band, so the coordinates compose.
    const last = existing[existing.length - 1];

    if (last) last.after(spacer);
    else block.insertBefore(spacer, block.firstChild);

    return spacer;
};

/*
 * Finds or creates the spacer section carrying the break before `row`. The break
 * is an empty row section between two others, so opening one splits the section
 * the rows share. Split once: later passes find `row` already first in its
 * section with the spacer before it and mutate nothing.
 */
const ensureRowBreak = (row: HTMLTableRowElement, store: SpacerStore): HTMLElement | null => {
    const section = row.parentElement;
    if (!section || !section.parentNode) return null;

    /*
     * The repeated header rows this break already carries, which sit above `row`
     * at the head of its section. They must not make the section look unsplit:
     * `row` is still the first CONTENT row, and treating it as a later one would
     * split the section again on every pass, stranding the clone in the half
     * that no longer follows the break and churning the header on screen.
     */
    let head: Element | null = section.firstElementChild;
    while (head && isRepeatedHeader(head)) head = head.nextElementSibling;

    if (head == row) {
        const candidate = section.previousElementSibling;
        const existing = asSpacer(candidate);
        if (existing && store.kindOf(existing) == 'row') return existing;

        const spacer = store.createRow();
        section.parentNode.insertBefore(spacer, section);
        return spacer;
    }

    // `row` and everything after it move into a new section of the same kind,
    // copying attributes so section-parsed row formatting is preserved.
    const tail = row.ownerDocument.createElement(section.tagName.toLowerCase());
    for (const attribute of Array.from(section.attributes)) {
        tail.setAttribute(attribute.name, attribute.value);
    }

    const spacer = store.createRow();
    section.after(spacer);
    spacer.after(tail);

    let node: Element | null = row;
    while (node) {
        const next: Element | null = node.nextElementSibling;
        tail.appendChild(node);
        node = next;
    }

    return spacer;
};

/** Phase 3. Writes only: no geometry is read from here on. */
const applyPlan = (
    plan: Instruction[],
    store: SpacerStore
): { written: number; recheck: HTMLElement[] } => {
    const kept = new Set<HTMLElement>();
    const recheck: HTMLElement[] = [];
    let written = 0;

    for (const item of plan) {
        if (item.kind == 'before') {
            const candidate = asSpacer(item.target.previousElementSibling);
            const existing = candidate && store.kindOf(candidate) == 'soft' ? candidate : null;
            const spacer = existing ?? store.createSoft();

            if (!existing) {
                item.target.parentNode?.insertBefore(spacer, item.target);
                recheck.push(item.target);
                written += 1;
            } else if (store.offsetOf(existing) == 0) {
                // Coming back from display:none, so the margins either side stop
                // collapsing again.
                recheck.push(item.target);
            }

            if (store.offsetOf(spacer) != item.offset) written += 1;
            store.setOffset(spacer, item.offset);
            kept.add(spacer);
            continue;
        }

        if (item.kind == 'line') {
            const existing = lineSpacersOf(item.block, store)[item.index];
            const spacer = existing ?? ensureLineSpacer(item.block, item.index, store);

            if (!existing) recheck.push(item.block);

            if (store.offsetOf(spacer) != item.gap || store.bandOf(spacer) != item.band) {
                written += 1;
            }

            store.setLineBand(spacer, item.band, item.gap, item.shift);
            kept.add(spacer);
            continue;
        }

        const before = asSpacer(item.row.parentElement?.previousElementSibling ?? null);
        const spacer = ensureRowBreak(item.row, store);
        if (!spacer) continue;

        if (spacer != before) recheck.push(item.row);
        if (store.offsetOf(spacer) != item.offset) written += 1;
        store.setOffset(spacer, item.offset);
        kept.add(spacer);
    }

    for (const spacer of store.inDocumentOrder()) {
        if (kept.has(spacer)) continue;

        const after = spacer.nextElementSibling;
        if (after instanceof HTMLElement) recheck.push(after);

        store.release(spacer);
        spacer.remove();
        written += 1;
    }

    return { written, recheck };
};

/**
 * Phase 0. A line band shifts the lines below it inside its own block, and no
 * running total can undo that from outside, so a block whose lines are about to
 * be re-measured has its bands zeroed first. Writes only, and before every read.
 */
const resetLineBands = (store: SpacerStore, request: LayoutRequest) => {
    const { dirty, full, cache } = request;

    for (const spacer of store.inDocumentOrder()) {
        if (store.kindOf(spacer) != 'line') continue;

        // A block with nothing cached is measured afresh too: an undo snapshot restores its bands.
        const block = spacer.parentElement;
        if (block && (full || dirty.has(block) || !cache.get(block))) store.setOffset(spacer, 0);
    }
};

export const runLayout = (request: LayoutRequest): LayoutResult => {
    const { root } = request;
    const store = getSpacerStore(root);

    // A model-to-DOM write can have deleted a spacer since the last pass without
    // telling the store; correct the registry before reading any offset.
    store.reconcile();
    resetLineBands(store, request);

    /*
     * Footnote page assignment is derived from the walk, so a pass that stops
     * early cannot produce it. Documents with footnotes walk in full; every
     * other document — the overwhelming majority — gets the early stop.
     */
    const footnotes = !!root.querySelector('.footnote-ref[data-footnote-id]');
    const previous = request.full || footnotes ? null : (snapshots.get(root) ?? null);

    let heights: number[] = [];
    let solve = solveOnce(request, () => 0, request.full, previous);
    let solves = 1;

    if (request.measureFootnotes && footnotes) {
        for (let attempt = 0; attempt < MAX_SOLVES - 1; attempt++) {
            const next = request.measureFootnotes(solve.footnotePages);
            const same =
                next.length == heights.length &&
                next.every((value, index) => Math.abs(value - heights[index]) < FIT_EPSILON);

            if (same) break;

            heights = next;
            // Geometry is already cached and nothing has been written, so this
            // solve costs arithmetic only.
            solve = solveOnce(request, (page) => heights[page] ?? 0, false, null);
            solves += 1;
        }
    }

    snapshots.set(root, {
        marks: solve.marks,
        pages: solve.pages,
        plan: solve.plan,
        pageCount: solve.pageCount,
        overflowCount: solve.overflowCount,
    });

    const { written, recheck } = applyPlan(solve.plan, store);

    /*
     * Still phase 3: the breaks this pass decided on are now in the DOM, so the
     * header clones that belong below them can be reconciled without reading any
     * geometry. A clone adds real height inside its table, so every table it
     * touched goes back through `recheck` and the next pass re-measures it; a
     * settled document changes nothing here and asks for no extra pass.
     */
    const headers = syncRepeatedHeaders(root, store);

    for (const table of headers) recheck.push(table);

    return {
        pageCount: solve.pageCount,
        overflowCount: solve.overflowCount,
        footnotePages: solve.footnotePages,
        orphans: solve.orphans,
        pages: solve.pages,
        measured: solve.measured,
        written: written + headers.length,
        solves,
        stoppedAt: solve.stoppedAt,
        recheck,
    };
};
