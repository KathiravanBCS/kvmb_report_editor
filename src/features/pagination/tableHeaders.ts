/*
 * CANVAS path. Repeats a table's header row below every page break inside it,
 * and closes the split edges so neither half looks torn off.
 *
 * On the canvas a split table is still ONE continuous <table>. layout.ts marks
 * each break with an empty spacer section — `tbody[data-kvmb-pagebreak="row"]` —
 * between two row sections, and gives that spacer enough height to push the rows
 * after it onto the next page. So a "continuation" here is not a second table,
 * it is the row section that follows a spacer, and the header has to be cloned
 * into it explicitly: a <thead> band paints once, at the top, and nothing in CSS
 * repeats it across a gap the browser did not itself create (measured; see
 * tables/repeatHeader.ts for why the obvious markers do not help either).
 *
 * WHERE THIS RUNS
 * ---------------
 * Phase 3 of a layout pass, after applyPlan has finished writing spacers and
 * before the pass returns — so it sees the breaks that pass decided on, and the
 * blocks it touches go back through `recheck` to be re-measured. A clone is real
 * height inside the table, which moves the rows below it; the next pass sees
 * that height and may move the break, which moves the clone. That converges
 * because a clone only ever appears at a break the solve already chose, and the
 * pass reports zero changes once the set of breaks and the set of clones agree.
 *
 * IDEMPOTENCE
 * -----------
 * The pass computes what SHOULD exist and reconciles: a section that already has
 * the right clone is left untouched, a section with the wrong one has it
 * replaced, a section that should have none has its clone removed. A settled
 * document produces `changed == 0`, which is what keeps the layout loop from
 * running forever.
 */
import { SPACER_ATTR } from './spacers';
import type { SpacerStore } from './spacers';
import { cloneHeaderRow, headerRowsOf, isRepeatedHeader } from '../tables/repeatHeader';

/** Classes that carry the split-edge rules. Defined in styles/report-editor.css. */
const CLOSE_TOP = 'kvmb-ae-split-top';
const CLOSE_BOTTOM = 'kvmb-ae-split-bottom';

/** True for the empty section layout.ts inserts to carry a row break. */
const isRowSpacer = (node: Element | null): boolean =>
    !!node && node.getAttribute(SPACER_ATTR) == 'row';

/**
 * Rows of a section that are the user's content — clones excluded.
 *
 * Fact five of the brief in DOM form: ensureRowBreak() splits a section in two,
 * and a later pass that moves the break can leave the FIRST half empty, giving
 * `tbody(rows) | spacer | tbody() | spacer | tbody(rows)`. Cloning at every
 * spacer would then stack two headers, one above an empty section. A section
 * with no real rows is not a continuation and gets nothing.
 */
const realRowsOf = (section: Element): HTMLTableRowElement[] =>
    (Array.from(section.children) as HTMLTableRowElement[]).filter(
        (row) => row.tagName == 'TR' && !isRepeatedHeader(row)
    );

/** Sections of `table` that begin a continuation, in document order. */
const continuationSections = (store: SpacerStore, table: HTMLTableElement): HTMLElement[] => {
    const sections: HTMLElement[] = [];

    // Direct children only: a nested table's sections are its own business.
    for (const node of Array.from(table.children) as HTMLElement[]) {
        if (node.tagName != 'TBODY' && node.tagName != 'THEAD' && node.tagName != 'TFOOT') {
            continue;
        }
        if (isRowSpacer(node)) continue;

        // The break that opened this section, if any. An active spacer only:
        // layout.ts leaves a spacer in place at zero height when the break it
        // carried has gone, and a zero-height spacer splits no page.
        let previous: Element | null = node.previousElementSibling;
        let broken = false;

        while (previous && isRowSpacer(previous)) {
            if (isActive(store, previous as HTMLElement)) {
                broken = true;
                break;
            }
            previous = previous.previousElementSibling;
        }

        if (!broken) continue;
        if (realRowsOf(node).length == 0) continue;

        sections.push(node);
    }

    return sections;
};

/**
 * Whether a spacer is currently pushing anything.
 *
 * Asks the store, which holds every offset in JS. This used to read the
 * resolved `display` instead, and that was the single most expensive thing in
 * the editor: it runs in phase 3, after the pass has written spacer sizes, so
 * every call flushed pending style and layout — once per row spacer per table
 * per pass. Profiling continuous typing on a 40-page document put it at 26% of
 * all main-thread time, and it is what made a keystroke wait on a reflow of the
 * whole document.
 */
const isActive = (store: SpacerStore, spacer: HTMLElement): boolean =>
    store.offsetOf(spacer) > 0;

/**
 * Whether `clone` is still a faithful copy of `source`.
 *
 * Compared by rendered text rather than by markup: the clone has had its ids and
 * anchors stripped, so innerHTML would never match, and text is what a reader
 * would notice going stale after the header row is edited.
 */
const matches = (clone: Element, source: Element): boolean =>
    (clone.textContent ?? '').replace(/\s+/g, ' ').trim() ==
        (source.textContent ?? '').replace(/\s+/g, ' ').trim() &&
    clone.children.length == source.children.length;

/** Adds or removes a class, reporting whether anything actually changed. */
const setClass = (el: Element, className: string, on: boolean): boolean => {
    if (el.classList.contains(className) == on) return false;

    el.classList.toggle(className, on);
    return true;
};

/**
 * Marks the rows either side of every break so the split edges close.
 *
 * The rules themselves are CSS (`currentColor`, scoped to the two classes),
 * because a stylesheet cannot read a computed border colour back out of a cell
 * and copying one here would mean measuring every table on every pass. That is
 * an approximation, not a match: a table whose cells draw a coloured rule gets a
 * closing edge in the text colour. The export path, which can afford
 * getComputedStyle on live elements, does read the real colour.
 */
const closeEdges = (table: HTMLTableElement, sections: HTMLElement[]): number => {
    let changed = 0;

    const opens = new Set<Element>();
    const closes = new Set<Element>();

    for (const section of sections) {
        // Whichever row physically meets the page gap — which is the repeated
        // header once one has been cloned in, not the first content row under
        // it. Marking the content row would draw the opening rule BELOW the
        // header, leaving the header itself sitting on an open edge.
        const first = section.firstElementChild;
        if (!first || first.tagName != 'TR') continue;

        opens.add(first);

        // The row the break cut away from: the last real row before the spacer,
        // wherever in the table it sits.
        const previous = previousRealRow(section);
        if (previous) closes.add(previous);
    }

    // Clones included: one of them carries the opening rule.
    for (const row of Array.from(table.rows)) {
        changed += setClass(row, CLOSE_TOP, opens.has(row)) ? 1 : 0;
        changed += setClass(row, CLOSE_BOTTOM, closes.has(row)) ? 1 : 0;
    }

    return changed;
};

/** The last content row before `section`, skipping spacers and empty sections. */
const previousRealRow = (section: Element): HTMLTableRowElement | null => {
    for (let node = section.previousElementSibling; node; node = node.previousElementSibling) {
        const rows = realRowsOf(node);
        if (rows.length > 0) return rows[rows.length - 1];
    }

    return null;
};

/** Reconciles one table. Returns how many DOM changes it had to make. */
const syncTable = (store: SpacerStore, table: HTMLTableElement): number => {
    const sections = continuationSections(store, table);
    const header = headerRowsOf(table);

    let changed = 0;

    // Every section, not only the continuations: a break that moved leaves its
    // clone behind on a section that is no longer one.
    for (const node of Array.from(table.children) as HTMLElement[]) {
        const wanted = header.length > 0 && sections.includes(node);
        const clones = (Array.from(node.children) as HTMLElement[]).filter(isRepeatedHeader);

        const correct =
            wanted &&
            clones.length == header.length &&
            clones.every((clone, index) => clone == node.children[index]) &&
            clones.every((clone, index) => matches(clone, header[index]));

        if (correct) continue;

        for (const stale of clones) {
            stale.remove();
            changed += 1;
        }

        if (!wanted) continue;

        // Prepended in header order, so a two-row header repeats in the order it
        // was written rather than reversed.
        for (let index = header.length - 1; index >= 0; index--) {
            node.insertBefore(cloneHeaderRow(header[index]), node.firstChild);
            changed += 1;
        }
    }

    return changed + closeEdges(table, sections);
};

/**
 * Repeats header rows and closes split edges across the whole document.
 *
 * Returns the tables it had to change, in document order; an empty list means
 * the document was already correct, which is the condition the layout loop
 * tests for settling. Naming them rather than counting them is what lets the
 * caller re-measure only those: a clone adds real height to the table it lands
 * in and to no other, and re-measuring every table in the document because one
 * of them gained a header was the largest single source of work left on the
 * edit path.
 */
export const syncRepeatedHeaders = (
    root: HTMLElement,
    store: SpacerStore
): HTMLTableElement[] => {
    const changed: HTMLTableElement[] = [];

    for (const table of Array.from(root.querySelectorAll('table'))) {
        if (syncTable(store, table) > 0) changed.push(table);
    }

    return changed;
};
