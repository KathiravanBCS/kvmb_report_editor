/*
 * Page assignment as explicit data. A PageBuilder owns the cursor, all page
 * arithmetic, and the record of what landed where; the block walk and table
 * pagination both assign through it and nothing else advances a page. Items
 * point at the DOM elements the walk already visits, not a parallel tree, so
 * two layouts with the same page count but different splits stay distinguishable.
 */
import { getContentBottom, getContentTop, getPageAt } from './pageGeometry';
import type { PageMetrics, PageReserve } from './pageGeometry';

/** One run of content assigned to a page. */
export type PageItem =
    /** A whole block: paragraph, heading, image, hard break. */
    | { kind: 'block'; element: HTMLElement }
    /** A run of line boxes within one block, when a paragraph spans pages. */
    | { kind: 'lines'; element: HTMLElement; fromLine: number }
    /** A contiguous run of table rows. A split table produces one per page. */
    | { kind: 'rows'; table: HTMLTableElement; firstRow: number; lastRow: number };

export interface Page {
    index: number;
    /** Top of this page's body box, in root-local px. */
    contentTop: number;
    /** Bottom of this page's body box, after any footnote reserve. */
    contentBottom: number;
    items: PageItem[];
    /**
     * Ids of footnotes whose reference marker falls on this page: decides which
     * footer carries the note and drives that page's reserved body height.
     */
    footnotes: string[];
}

const MAX_PAGES = 5000;
const FIT_EPSILON = 0.5;

export class PageBuilder {
    private readonly list: Page[] = [];
    private cursor = 0;

    constructor(
        private readonly metrics: PageMetrics,
        private readonly reserve: PageReserve
    ) {
        this.ensure(0);
    }

    /** Index of the page currently being filled. */
    get index() {
        return this.cursor;
    }

    /**
     * Moves the cursor explicitly. Table cells need it: every cell starts from
     * the same page, and the row ends on the furthest page any cell reached.
     */
    set index(value: number) {
        this.cursor = Math.max(0, Math.min(value, MAX_PAGES));
        this.ensure(this.cursor);
    }

    get pages(): readonly Page[] {
        return this.list;
    }

    get pageCount() {
        return Math.min(this.cursor, MAX_PAGES) + 1;
    }

    contentTop(pageIndex: number) {
        return getContentTop(pageIndex, this.metrics);
    }

    contentBottom(pageIndex: number) {
        return getContentBottom(pageIndex, this.metrics, this.reserve);
    }

    /** Usable body height of a page, once margins and reserve are removed. */
    bodyHeight(pageIndex: number) {
        return this.contentBottom(pageIndex) - this.contentTop(pageIndex);
    }

    private ensure(pageIndex: number) {
        while (this.list.length <= pageIndex) {
            const index = this.list.length;
            this.list.push({
                index,
                contentTop: this.contentTop(index),
                contentBottom: this.contentBottom(index),
                items: [],
                footnotes: [],
            });
        }
    }

    /** Moves the cursor to the page that geometrically contains `top`. */
    advanceTo(top: number) {
        let guard = 0;
        while (
            top >= this.contentTop(this.cursor + 1) - FIT_EPSILON &&
            this.cursor < MAX_PAGES &&
            guard++ < MAX_PAGES
        ) {
            this.cursor += 1;
        }
        this.ensure(this.cursor);
    }

    /** Opens the next page. Returns its content top, where content must land. */
    break(): number {
        this.cursor += 1;
        this.ensure(this.cursor);
        return this.contentTop(this.cursor);
    }

    /**
     * Where the next page's content would start, WITHOUT opening it.
     *
     * A caller that has to know the target before it can decide whether the
     * break is worth taking asks here first, and calls `break()` only once it
     * has committed. Opening the page to measure it and then declining leaves
     * behind a page nothing is ever assigned to.
     */
    peekBreak(): number {
        // Deliberately the same arithmetic `break()` performs, with no clamping
        // of its own: the two must report the same target or a split validated
        // here would be emitted against a different page.
        return this.contentTop(this.cursor + 1);
    }

    /** Does a box of `height` still fit below `top` on the current page? */
    fits(top: number, height: number) {
        return top + height <= this.contentBottom(this.cursor) + FIT_EPSILON;
    }

    /** Records that a footnote reference marker falls on the given page. */
    assignFootnote(pageIndex: number, id: string) {
        this.ensure(pageIndex);
        this.list[pageIndex].footnotes.push(id);
    }

    assign(item: PageItem) {
        this.ensure(this.cursor);
        this.list[this.cursor].items.push(item);
    }

    /**
     * Records an item on a specific page rather than the cursor's.
     *
     * Used for a block too tall to fit any page: it is recorded on every page it
     * covers, so no page it crosses is described as empty.
     */
    assignTo(pageIndex: number, item: PageItem) {
        this.ensure(pageIndex);
        this.list[pageIndex].items.push(item);
    }

    /**
     * Records a whole table's rows in one run, so "which page holds row N?" is
     * answered the same way whether or not the table was split.
     */
    assignRows(table: HTMLTableElement, firstRow: number, lastRow: number) {
        this.ensure(this.cursor);
        this.list[this.cursor].items.push({ kind: 'rows', table, firstRow, lastRow });
    }

    /**
     * Records a run of table rows, extending the run already open on this page
     * for the same table rather than starting a second one.
     */
    assignRow(table: HTMLTableElement, rowIndex: number) {
        this.ensure(this.cursor);
        const items = this.list[this.cursor].items;
        const last = items[items.length - 1];

        if (last?.kind == 'rows' && last.table == table && last.lastRow == rowIndex - 1) {
            last.lastRow = rowIndex;
            return;
        }

        items.push({ kind: 'rows', table, firstRow: rowIndex, lastRow: rowIndex });
    }

    /**
     * Withdraws a table's rows from the page they were assigned to, so they can
     * be re-assigned to another one.
     *
     * Used for exactly one case: header rows that fit at the foot of a page whose
     * first data row did not, which would leave the page ending on a header band
     * with nothing under it. The break moves up to take the header with it, and
     * the rows it already recorded have to come back out of the page they were
     * briefly on. Returns how many rows were withdrawn.
     */
    withdrawRows(pageIndex: number, table: HTMLTableElement): number {
        const page = this.list[pageIndex];
        if (!page) return 0;

        let removed = 0;

        for (let index = page.items.length - 1; index >= 0; index--) {
            const item = page.items[index];
            if (item.kind != 'rows' || item.table != table) continue;

            removed += item.lastRow - item.firstRow + 1;
            page.items.splice(index, 1);
        }

        return removed;
    }

    /**
     * Moves page `from`'s items, from the first one `starts` matches to its end, to the head of the
     * current page: a keep chain broken before its first block takes what it had placed along.
     * Returns the index the move began at, or -1 when nothing moved.
     */
    carryOver(from: number, starts: (item: PageItem) => boolean): number {
        const page = this.list[from];
        if (!page || from >= this.cursor) return -1;

        const at = page.items.findIndex(starts);
        if (at < 0) return -1;

        this.list[this.cursor].items.unshift(...page.items.splice(at));

        return at;
    }

    /** Page a given root-local y falls on, ignoring the cursor. */
    pageAt(y: number) {
        return getPageAt(y, this.metrics);
    }
}

/**
 * True when two passes assigned the same content to the same pages — what
 * "settled" means, since equal page counts can still hide a different split.
 */
export const samePageAssignments = (a: readonly Page[], b: readonly Page[]): boolean => {
    if (a.length != b.length) return false;

    for (let index = 0; index < a.length; index++) {
        const left = a[index].items;
        const right = b[index].items;
        if (left.length != right.length) return false;

        for (let item = 0; item < left.length; item++) {
            const x = left[item];
            const y = right[item];
            if (x.kind != y.kind) return false;

            if (x.kind == 'block' && y.kind == 'block') {
                if (x.element != y.element) return false;
            } else if (x.kind == 'lines' && y.kind == 'lines') {
                if (x.element != y.element || x.fromLine != y.fromLine) return false;
            } else if (x.kind == 'rows' && y.kind == 'rows') {
                if (x.table != y.table || x.firstRow != y.firstRow || x.lastRow != y.lastRow) {
                    return false;
                }
            }
        }
    }

    return true;
};

/** Compact description of page assignment, for debugging. */
export const describePages = (pages: readonly Page[]): string[] =>
    pages.map((page) => {
        const parts = page.items.map((item) => {
            if (item.kind == 'block') return item.element.tagName.toLowerCase();
            if (item.kind == 'lines') {
                return `${item.element.tagName.toLowerCase()}~${item.fromLine}`;
            }
            return `table:${item.firstRow}-${item.lastRow}`;
        });

        return `p${page.index}[${parts.join(' ')}]`;
    });
