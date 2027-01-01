// Page materialization: the authoritative `Page[]` turned into real page containers, for export.
import { SPACER_ATTR } from '../pagination/spacers';
import { contentRows, headerRowsOf } from '../tables/repeatHeader';
import { stripEditingChrome } from '../pagination/pageSplit';
import {
    mapTextNodes,
    measureWithLayout,
    resolveSplitPoints,
    splitBlock,
} from './splitLines';
import type { MeasureRange, SplitPoint } from './splitLines';
import type { Page, PageItem } from '../pagination/pageModel';
import { MARKER_GAP_VAR, MARKER_TEXT_VAR } from '../numbering/multilevelNumbering';

/** Class every materialized page container carries. */
export const PAGE_CLASS = 'page';

/** 1-based page number, as the requested structure spells it. */
export const PAGE_NUMBER_ATTR = 'data-page';

/** Why a page item could not be materialized exactly. */
export interface UnsupportedItem {
    page: number;
    kind: PageItem['kind'];
    tag: string;
    reason: string;
    sample: string;
}

export interface MaterializedPage {
    index: number;
    number: number;
    element: HTMLElement;
    footnotes: string[];
    contentTop: number;
    contentBottom: number;
}

export interface MaterializeResult {
    pages: MaterializedPage[];
    unsupported: UnsupportedItem[];
}

export class MaterializationError extends Error {
    constructor(message: string) {
        super(message);
        this.name = 'MaterializationError';
    }
}

const textOf = (node: Node): string => (node.textContent ?? '').replace(/\s+/g, ' ').trim();

/** Clones `root` and returns the clone with a live-to-clone element map. */
const cloneWithMap = (
    root: HTMLElement
): { clone: HTMLElement; map: Map<HTMLElement, HTMLElement> } => {
    const clone = root.cloneNode(true) as HTMLElement;
    const map = new Map<HTMLElement, HTMLElement>();

    const source = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
    const target = clone.ownerDocument.createTreeWalker(clone, NodeFilter.SHOW_ELEMENT);

    map.set(root, clone);

    for (;;) {
        const a = source.nextNode() as HTMLElement | null;
        const b = target.nextNode() as HTMLElement | null;

        if (!a || !b) {
            if (a || b) {
                throw new MaterializationError(
                    'clone walk diverged from the source tree: the element map would be wrong'
                );
            }
            break;
        }

        map.set(a, b);
    }

    return { clone, map };
};

/** Removes pagination artifacts from a detached subtree, in place. */
const stripSpacers = (scope: ParentNode): void => {
    for (const spacer of Array.from(scope.querySelectorAll(`[${SPACER_ATTR}]`))) {
        spacer.remove();
    }
};

/** An empty copy of `element`: same tag, same attributes, no children. */
const shallowCopy = (element: HTMLElement): HTMLElement => {
    const copy = element.ownerDocument.createElement(element.tagName);

    for (const attribute of Array.from(element.attributes)) {
        copy.setAttribute(attribute.name, attribute.value);
    }

    return copy;
};

/**
 * Turns a copy of a list item into the part of it that runs on from an earlier page. It is the
 * same item, so it draws no marker: the copy carries the item's marker inline, and would print
 * the number a second time. The DOCX exporter reads the attribute, and neither numbers nor
 * counts the item.
 */
const markContinuedItem = (li: HTMLElement): void => {
    li.setAttribute(CONTINUED_CELL_ATTR, '');

    li.removeAttribute('id');
    li.removeAttribute('data-comment-id');

    li.style.removeProperty(MARKER_TEXT_VAR);
    li.style.removeProperty(MARKER_GAP_VAR);
    li.style.setProperty('list-style-type', 'none');
};

/**
 * Rebuilds the ancestor chain of `node` inside `pageRoot`, up to but excluding `contentRoot`, and
 * returns the element the node itself should be appended to. `rebuilt` holds every element
 * already rebuilt on an earlier page, so a list item copied again is known to continue.
 */
const containerFor = (
    node: HTMLElement,
    contentRoot: HTMLElement,
    pageRoot: HTMLElement,
    cache: Map<HTMLElement, HTMLElement>,
    rebuilt: Set<HTMLElement>
): HTMLElement => {
    const parent = node.parentElement;
    if (!parent || parent == contentRoot || !contentRoot.contains(parent)) return pageRoot;

    const existing = cache.get(parent);
    if (existing) return existing;

    const grandparent = containerFor(parent, contentRoot, pageRoot, cache, rebuilt);
    const copy = shallowCopy(parent);

    if (rebuilt.has(parent) && parent.tagName == 'LI') markContinuedItem(copy);
    rebuilt.add(parent);

    grandparent.appendChild(copy);
    cache.set(parent, copy);

    return copy;
};

/** The rows of a table in the index basis the page model counts against. */
const rowsOfTable = (table: HTMLTableElement): HTMLTableRowElement[] => contentRows(table);

/** True for a real <table>, which is what `rows` indexing depends on. */
const isTableElement = (el: HTMLElement): el is HTMLTableElement => el.tagName == 'TABLE';

/** A real cell, as opposed to anything else a row may be holding. */
const isCell = (el: Element): el is HTMLTableCellElement =>
    el.tagName == 'TD' || el.tagName == 'TH';

// EXPORT-SIDE SPLIT EDGES
const NO_BORDER = /^(?:0px|none|medium none|.*\bnone\b)/;

/** A usable shorthand like "1px solid #333", or null when the edge draws nothing. */
const usableRule = (
    style: CSSStyleDeclaration,
    side: 'Top' | 'Bottom'
): string | null => {
    const width = style.getPropertyValue(`border-${side.toLowerCase()}-width`);
    const line = style.getPropertyValue(`border-${side.toLowerCase()}-style`);
    const color = style.getPropertyValue(`border-${side.toLowerCase()}-color`);

    if (!width || !line || line == 'none' || line == 'hidden') return null;
    if (parseFloat(width) <= 0) return null;
    if (NO_BORDER.test(width)) return null;

    return `${width} ${line} ${color}`;
};

// THE GRID BEHIND THE ROWS
interface Slot {
    row: number;
    index: number;
    column: number;
    rowSpan: number;
    colSpan: number;
}

const gridOf = (rows: readonly HTMLTableRowElement[]): Slot[] => {
    const slots: Slot[] = [];
    const held = new Map<number, number>();

    rows.forEach((row, index) => {
        let column = 0;

        Array.from(row.cells).forEach((cell, position) => {
            while ((held.get(column) ?? 0) > 0) column += 1;

            const rowSpan = cell.rowSpan > 0 ? cell.rowSpan : rows.length - index;
            const colSpan = Math.max(1, cell.colSpan);

            slots.push({ row: index, index: position, column, rowSpan, colSpan });

            for (let span = 0; span < colSpan; span++) held.set(column + span, rowSpan);
            column += colSpan;
        });

        for (const [at, left] of held) held.set(at, left - 1);
    });

    return slots;
};

/** Slots occupying `row`, whether they start on it or reach it from above. */
const slotsAt = (grid: readonly Slot[], row: number): Slot[] =>
    grid
        .filter((slot) => slot.row <= row && slot.row + slot.rowSpan > row)
        .sort((a, b) => a.column - b.column);

// COLUMN WIDTHS DO NOT SURVIVE A SLICE
const columnWidthsOf = (
    rows: readonly HTMLTableRowElement[],
    grid: readonly Slot[]
): number[] | null => {
    const columns = grid.reduce((most, slot) => Math.max(most, slot.column + slot.colSpan), 0);
    if (columns == 0) return null;

    const widths = new Array<number>(columns).fill(-1);

    for (const slot of grid) {
        if (slot.colSpan != 1) continue;
        if (widths[slot.column] >= 0) continue;

        const cell = rows[slot.row]?.cells[slot.index];
        if (!cell) continue;

        widths[slot.column] = cell.getBoundingClientRect().width;
    }

    for (const slot of grid) {
        if (slot.colSpan == 1) continue;

        const unknown: number[] = [];
        let known = 0;

        for (let span = 0; span < slot.colSpan; span++) {
            const width = widths[slot.column + span];
            if (width >= 0) known += width;
            else unknown.push(slot.column + span);
        }

        if (unknown.length == 0) continue;

        const cell = rows[slot.row]?.cells[slot.index];
        if (!cell) continue;

        const rest = cell.getBoundingClientRect().width - known;
        const each = Math.max(0, rest / unknown.length);

        for (const column of unknown) widths[column] = each;
    }

    if (widths.some((width) => width < 0)) return null;

    return widths;
};

/** Pins `fragment` to the columns `table` is laid out on. */
const pinColumns = (
    fragment: HTMLElement,
    table: HTMLTableElement,
    widths: readonly number[]
): void => {
    const doc = fragment.ownerDocument;
    const group = doc.createElement('colgroup');

    for (const width of widths) {
        const col = doc.createElement('col');
        col.style.setProperty('width', `${width}px`);
        group.appendChild(col);
    }

    fragment.appendChild(group);
    fragment.style.setProperty('table-layout', 'fixed');
    fragment.style.setProperty('width', `${table.getBoundingClientRect().width}px`);
};

/**
 * Marks a cell this module added to carry a span across a page break, or a list item running on
 * from an earlier page.
 */
export const CONTINUED_CELL_ATTR = 'data-kvmb-continued';

/** The continuation of a cell whose span reaches into this fragment from an earlier page. */
const continuedCell = (cell: HTMLTableCellElement, rowSpan: number): HTMLElement => {
    const copy = shallowCopy(cell);

    copy.setAttribute('rowspan', String(rowSpan));
    copy.setAttribute(CONTINUED_CELL_ATTR, '');

    copy.removeAttribute('id');
    copy.removeAttribute('data-comment-id');

    return copy;
};

/** The rule to close one cut edge with, read from the live document. */
const edgeRule = (
    table: HTMLTableElement,
    edge: readonly HTMLTableCellElement[],
    beyond: readonly HTMLTableCellElement[],
    side: 'Top' | 'Bottom'
): string | null => {
    const view = table.ownerDocument.defaultView;
    if (!view) return null;

    const own = usableRule(view.getComputedStyle(table), side);
    if (own) return own;

    const opposite = side == 'Top' ? 'Bottom' : 'Top';

    for (const cell of edge) {
        const style = view.getComputedStyle(cell);
        const rule = usableRule(style, side) ?? usableRule(style, opposite);

        if (rule) return rule;
    }

    for (const cell of beyond) {
        const style = view.getComputedStyle(cell);
        const rule = usableRule(style, opposite) ?? usableRule(style, side);

        if (rule) return rule;
    }

    return null;
};

/** Writes a closing rule onto every cell along a cut edge. */
const closeEdge = (
    cells: readonly HTMLElement[],
    side: 'Top' | 'Bottom',
    rule: string
): void => {
    for (const cell of cells) cell.style.setProperty(`border-${side.toLowerCase()}`, rule);
};

/** A table fragment holding only rows [firstRow..lastRow]. */
const materializeTableRows = (
    table: HTMLTableElement,
    firstRow: number,
    lastRow: number,
    map: Map<HTMLElement, HTMLElement>
): HTMLElement => {
    const cloned = map.get(table);
    if (!cloned) {
        throw new MaterializationError(
            `table in the page model has no counterpart in the clone`
        );
    }

    if (!isTableElement(cloned)) {
        throw new MaterializationError(
            `table in the page model maps to a <${cloned.tagName.toLowerCase()}> in the clone`
        );
    }

    const fragment = shallowCopy(table);

    const live = contentRows(table);

    const grid = gridOf(live);
    const measured = columnWidthsOf(live, grid);

    if (measured) {
        pinColumns(fragment, table, measured);
    } else {
        for (const group of Array.from(cloned.children)) {
            if (group.tagName == 'COLGROUP') fragment.appendChild(group.cloneNode(true));
        }
    }

    const rows = rowsOfTable(cloned);

    if (firstRow < 0 || lastRow >= rows.length || firstRow > lastRow) {
        throw new MaterializationError(
            `table row range [${firstRow}..${lastRow}] is outside the table's ${rows.length} row(s)`
        );
    }

    const sections = new Map<HTMLElement, HTMLElement>();

    const cells = new Map<HTMLElement, HTMLElement>();

    const keep = (row: HTMLTableRowElement, track: boolean): HTMLElement => {
        const parent = row.parentElement as HTMLElement | null;

        let target = fragment;

        if (parent && parent != cloned) {
            const existing = sections.get(parent);

            if (existing) {
                target = existing;
            } else {
                const copy = shallowCopy(parent);
                fragment.appendChild(copy);
                sections.set(parent, copy);
                target = copy;
            }
        }

        const kept = row.cloneNode(true) as HTMLElement;
        stripSpacers(kept);
        target.appendChild(kept);

        if (track) {
            const copies = (Array.from(kept.children) as HTMLElement[]).filter(isCell);

            Array.from(row.cells).forEach((cell, index) => {
                const copy = copies[index];
                if (copy) cells.set(cell, copy);
            });
        }

        return kept;
    };

    const header = firstRow > 0 ? headerRowsOf(table) : [];

    const repeated: HTMLElement[] = [];

    for (const source of header) {
        const index = live.indexOf(source);

        if (index < 0 || (index >= firstRow && index <= lastRow)) continue;

        const copy = keep(rows[index], false);
        copy.setAttribute(SPACER_ATTR, 'header');
        repeated.push(copy);
    }

    const body: HTMLElement[] = [];
    for (let index = firstRow; index <= lastRow; index++) body.push(keep(rows[index], true));

    const source = (slot: Slot): HTMLTableCellElement =>
        rows[slot.row].cells[slot.index];
    const copyOf = (slot: Slot): HTMLElement | undefined => cells.get(source(slot));
    const liveCell = (slot: Slot): HTMLTableCellElement => live[slot.row].cells[slot.index];

    const opening = slotsAt(grid, firstRow);
    const closing = slotsAt(grid, lastRow);

    const head = body[0];

    if (head && opening.some((slot) => slot.row < firstRow)) {
        for (const slot of opening) {
            if (slot.row >= firstRow) {
                const own = copyOf(slot);
                if (own) head.appendChild(own);
                continue;
            }

            const carried = continuedCell(
                source(slot),
                Math.min(slot.row + slot.rowSpan - 1, lastRow) - firstRow + 1
            );

            cells.set(source(slot), carried);
            head.appendChild(carried);
        }
    }

    for (const slot of closing) {
        if (slot.row < firstRow) continue;
        if (slot.row + slot.rowSpan - 1 <= lastRow) continue;

        copyOf(slot)?.setAttribute('rowspan', String(lastRow - slot.row + 1));
    }

    if (firstRow > 0) {
        const edge = repeated[0]
            ? (Array.from(repeated[0].children) as HTMLElement[]).filter(isCell)
            : opening.map(copyOf).filter((cell): cell is HTMLElement => !!cell);

        const rule = edgeRule(
            table,
            opening.map(liveCell),
            slotsAt(grid, firstRow - 1).map(liveCell),
            'Top'
        );

        if (rule && edge.length > 0) closeEdge(edge, 'Top', rule);
    }

    if (lastRow < live.length - 1) {
        const edge = closing.map(copyOf).filter((cell): cell is HTMLElement => !!cell);

        const rule = edgeRule(
            table,
            closing.map(liveCell),
            slotsAt(grid, lastRow + 1).map(liveCell),
            'Bottom'
        );

        if (rule && edge.length > 0) closeEdge(edge, 'Bottom', rule);
    }

    return fragment;
};

/** A whole block, cloned, with pagination artifacts removed. */
const materializeBlock = (
    element: HTMLElement,
    map: Map<HTMLElement, HTMLElement>
): HTMLElement => {
    const cloned = map.get(element);
    if (!cloned) {
        throw new MaterializationError(
            `<${element.tagName.toLowerCase()}> in the page model has no counterpart in the clone`
        );
    }

    const copy = cloned.cloneNode(true) as HTMLElement;
    stripSpacers(copy);

    return copy;
};

export interface MaterializeArgs {
    content: HTMLElement;
    pages: readonly Page[];
    contentClass?: string;
    measure?: MeasureRange;
    /** Called with the live-to-clone element map before anything is cut, to adjust the clone. */
    adjustClone?: (copies: ReadonlyMap<HTMLElement, HTMLElement>) => void;
}

/** The fragments one split paragraph was cut into, in page order. */
interface SplitPlan {
    fragments: HTMLElement[];
    unresolved: boolean;
}

/** Cuts every line-split block once, before any page is built. */
const planSplits = (
    pages: readonly Page[],
    map: Map<HTMLElement, HTMLElement>,
    measure: MeasureRange
): Map<HTMLElement, SplitPlan> => {
    const runs = new Map<HTMLElement, number[]>();

    for (const page of pages) {
        for (const item of page.items) {
            if (item.kind != 'lines') continue;
            runs.set(item.element, [...(runs.get(item.element) ?? []), item.fromLine]);
        }
    }

    const plans = new Map<HTMLElement, SplitPlan>();

    for (const [element, lines] of runs) {
        const cloned = map.get(element);
        if (!cloned) continue;

        const whole = cloned.cloneNode(true) as HTMLElement;
        stripSpacers(whole);

        if (lines.length < 2) {
            plans.set(element, { fragments: [whole], unresolved: false });
            continue;
        }

        const cuts = lines.slice(1);
        const resolved = resolveSplitPoints(element, cuts, measure);

        const toWhole = mapTextNodes(element, whole);

        const points: SplitPoint[] = [];
        let unresolved = false;

        for (const point of resolved) {
            const node = point && toWhole.get(point.node);

            if (!point || !node) {
                unresolved = true;
                break;
            }

            points.push({ node, offset: Math.min(point.offset, node.length) });
        }

        if (unresolved) {
            plans.set(element, { fragments: [whole], unresolved: true });
            continue;
        }

        const fragments = splitBlock(whole, points);

        // An item with no paragraph of its own is cut itself, and every tail is a copy of it.
        if (whole.tagName == 'LI') fragments.slice(1).forEach(markContinuedItem);

        plans.set(element, { fragments, unresolved: false });
    }

    return plans;
};

/** Builds one detached `.page[data-page]` container per entry in `pages`. */
export const materializePages = ({
    content,
    pages,
    contentClass = 'kvmb-ae-content',
    measure = measureWithLayout,
    adjustClone,
}: MaterializeArgs): MaterializeResult => {
    const { clone, map } = cloneWithMap(content);

    adjustClone?.(map);

    stripEditingChrome(clone);

    const splits = planSplits(pages, map, measure);

    const runIndex = new Map<HTMLElement, number>();

    const unsupported: UnsupportedItem[] = [];

    const emitted = new Set<HTMLElement>();

    // Table rows already placed, by table: a row goes on one page once, however many items name it.
    const emittedRows = new Map<HTMLTableElement, Set<number>>();

    const rebuilt = new Set<HTMLElement>();

    const materialized: MaterializedPage[] = pages.map((page) => {
        const element = clone.ownerDocument.createElement('div');

        element.className = contentClass ? `${PAGE_CLASS} ${contentClass}` : PAGE_CLASS;
        element.setAttribute(PAGE_NUMBER_ATTR, String(page.index + 1));

        const chains = new Map<HTMLElement, HTMLElement>();

        for (const item of page.items) {
            if (item.kind == 'rows') {
                const done = emittedRows.get(item.table) ?? new Set<number>();
                emittedRows.set(item.table, done);

                // Only the rows not yet placed, as runs: a repeated or overlapping item adds nothing twice.
                const runs: [number, number][] = [];

                for (let row = item.firstRow; row <= item.lastRow; row++) {
                    if (done.has(row)) continue;

                    done.add(row);

                    const last = runs[runs.length - 1];
                    if (last && last[1] == row - 1) last[1] = row;
                    else runs.push([row, row]);
                }

                for (const [firstRow, lastRow] of runs) {
                    const fragment = materializeTableRows(item.table, firstRow, lastRow, map);

                    containerFor(item.table, content, element, chains, rebuilt).appendChild(fragment);
                }

                continue;
            }

            if (item.kind == 'lines') {
                const plan = splits.get(item.element);
                const index = runIndex.get(item.element) ?? 0;
                runIndex.set(item.element, index + 1);

                const fragment = plan?.fragments[index];

                if (fragment) {
                    const container = containerFor(item.element, content, element, chains, rebuilt);
                    container.appendChild(fragment);
                }

                if (plan?.unresolved && index == 0) {
                    unsupported.push({
                        page: page.index,
                        kind: 'lines',
                        tag: item.element.tagName.toLowerCase(),
                        reason:
                            'paragraph spans a page boundary but its line positions could not be ' +
                            'measured, so it is emitted whole on the page it starts on',
                        sample: textOf(item.element).slice(0, 60),
                    });
                }

                continue;
            }

            if (emitted.has(item.element)) continue;
            emitted.add(item.element);

            // A whole table already placed row by row is not placed again.
            if (item.element.tagName == 'TABLE' && emittedRows.has(item.element as HTMLTableElement)) continue;

            const block = materializeBlock(item.element, map);
            containerFor(item.element, content, element, chains, rebuilt).appendChild(block);
        }

        return {
            index: page.index,
            number: page.index + 1,
            element,
            footnotes: [...page.footnotes],
            contentTop: page.contentTop,
            contentBottom: page.contentBottom,
        };
    });

    const spans = new Map<HTMLElement, number[]>();

    pages.forEach((page) => {
        for (const item of page.items) {
            if (item.kind != 'block') continue;
            spans.set(item.element, [...(spans.get(item.element) ?? []), page.index]);
        }
    });

    for (const [element, on] of spans) {
        if (on.length < 2) continue;

        for (const index of on.slice(1)) {
            unsupported.push({
                page: index,
                kind: 'block',
                tag: element.tagName.toLowerCase(),
                reason:
                    `oversized block continues from page ${on[0] + 1}: it is taller than a page ` +
                    'body and is emitted once, on the page it starts on',
                sample: textOf(element).slice(0, 60),
            });
        }
    }

    return { pages: materialized, unsupported };
};
