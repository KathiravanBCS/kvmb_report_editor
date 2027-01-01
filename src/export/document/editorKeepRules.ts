/*
 * Word keeps a paragraph with the next one wherever the document says so. The editor's layout
 * does not always: a run of them inside a list item is laid out without it. Sent as they are, the
 * flags let Word move a whole run to a new page that the editor never moved, and add a page.
 * The flags the editor did not honour are dropped, so Word breaks where the editor does.
 */
import { BLOCK_SELECTOR, keepsWithNext, previousBlock } from '../../features/pagination/blocks';
import { KEEP_ATTR, KEEP_NEXT } from '../../features/pagination/keepFormat';
import type { Page } from '../../features/pagination/pageModel';

interface PageSpan {
    first: number;
    last: number;
}

const pageSpans = (pages: readonly Page[]): Map<HTMLElement, PageSpan> => {
    const spans = new Map<HTMLElement, PageSpan>();

    for (const page of pages) {
        for (const item of page.items) {
            const element = item.kind == 'rows' ? item.table : item.element;
            const span = spans.get(element);

            if (span) span.last = page.index;
            else spans.set(element, { first: page.index, last: page.index });
        }
    }

    return spans;
};

/** The pages of `el`, or of the container the layout placed it in whole. */
const spanOf = (
    el: HTMLElement,
    spans: Map<HTMLElement, PageSpan>,
    root: HTMLElement
): PageSpan | null => {
    for (let node: HTMLElement | null = el; node && node != root; node = node.parentElement) {
        const span = spans.get(node);
        if (span) return span;
    }

    return null;
};

/** Blocks flagged to stay with the next one that the editor put on an earlier page than it. */
export const unhonouredKeeps = (content: HTMLElement, pages: readonly Page[]): HTMLElement[] => {
    if (!content.querySelector(`[${KEEP_ATTR}]`)) return [];

    const spans = pageSpans(pages);
    const found = new Set<HTMLElement>();

    for (const next of Array.from(content.querySelectorAll<HTMLElement>(BLOCK_SELECTOR))) {
        const previous = previousBlock(next, content);
        if (!previous || !keepsWithNext(previous) || found.has(previous)) continue;

        const before = spanOf(previous, spans, content);
        const after = spanOf(next, spans, content);

        if (before && after && before.last < after.first) found.add(previous);
    }

    return Array.from(found);
};

/** Removes those flags from `copies`, the export's clone of the content, keeping any other rule. */
export const dropUnhonouredKeeps = (
    copies: ReadonlyMap<HTMLElement, HTMLElement>,
    content: HTMLElement,
    pages: readonly Page[]
): void => {
    for (const block of unhonouredKeeps(content, pages)) {
        const copy = copies.get(block);
        if (!copy) continue;

        const rules = (copy.getAttribute(KEEP_ATTR) ?? '')
            .split(/[\s,]+/)
            .filter((rule) => rule && rule != KEEP_NEXT);

        if (rules.length) copy.setAttribute(KEEP_ATTR, rules.join(' '));
        else copy.removeAttribute(KEEP_ATTR);
    }
};
