// Rejoins an outline Word split across two numbering definitions.
//
// THE SHAPE
// ---------
// A typical reference document numbers one visible
// outline with TWO w:num definitions:
//
//   numId=21 ilvl=0   "Executive Summary", "Transfer pricing approach", ...
//   numId=15 ilvl=1   "Introduction & Scope", "Description of Services Rendered"
//   numId=15 ilvl=2   the body paragraphs under those
//
// and, before two of the three sections, an EMPTY numId=15 ilvl=0 paragraph:
//
//   p87  numId=21 ilvl=0   "Transfer pricing approach"
//   p88  numId=15 ilvl=0   (empty)
//   p90  numId=15 ilvl=1   "Description of Services Rendered"
//
// WordML numbers each w:num independently, so read literally numId=15's level 0
// counts only those empty placeholders — one before section 2, one before
// section 3, none before section 1 — and its level 1 renders "1.1" under a
// heading Word displays as "2.".
//
// WHAT WORD ACTUALLY SHOWS, PROVEN
// --------------------------------
// Word caches its computed numbering in its own TOC field result, and this
// document's TOC reads:
//
//   1.Executive Summary   2.Transfer pricing approach   3.Determination of ...
//   3.1Selection of transfer pricing method   3.2Application of CUP method
//
// So the sub-list's first number is the CURRENT numId=21 heading number — 3.1
// under heading 3 — and not a count of anything in numId=15. Section 1 confirms
// it from the other side: it has no placeholder at all, yet its children are
// 1.1, 1.2, 1.3.
//
// THE FIX
// -------
// Retag the outer headings into the inner list's own id at level 0, and drop the
// empty placeholders. One list, levels 0/1/2, which means one numbering INSTANCE:
// the marker each item shows is then derived from that instance's counter at
// render time, so "2." and "2.1" count together and stay live under editing.
//
// Structure only. This module deliberately does not touch the marker text Word
// rendered — nothing downstream reads it any more.
//
// Deliberately narrow. It fires only on the pattern above — an outer list used
// only at level 0, an inner list whose level 0 is vestigial, and the two
// interleaved — so an ordinary document with two genuinely separate lists is left
// alone.

import { LIST_ID_ATTR, LIST_LEVEL_ATTR } from '../../export/word/importFromWord';

/** A numbered paragraph as it appears in the flattened HTML, in document order. */
interface Item {
    element: HTMLElement;
    numId: string;
    level: number;
    empty: boolean;
}

/*
 * docx-preview renders a list marker as ordinary TEXT at the head of the
 * paragraph — "1.<tab>Executive Summary", and for an empty placeholder just
 * "1.<tab>". So "carries no content" cannot be tested with textContent alone:
 * measured on the reference document, the two placeholders come through as the
 * three characters "1.\t" and "2.\t", not as empty strings.
 *
 * Stripping a leading marker is therefore how emptiness is judged. Only the
 * shapes Word's own decimal formats produce are stripped — digits, letters or
 * roman numerals with dots/parens — so a paragraph whose real text merely starts
 * with a number is not mistaken for a marker.
 */
const LEADING_MARKER = /^\s*(?:\d+|[a-z]+|[ivxlcdm]+)\s*[.)]?(?:\s*[.)]?\s*\d+)*[.)]?\s*/i;

const hasContent = (element: HTMLElement): boolean =>
    (element.textContent ?? '').replace(LEADING_MARKER, '').trim().length > 0;

const readItems = (root: ParentNode): Item[] =>
    Array.from(root.querySelectorAll<HTMLElement>(`[${LIST_ID_ATTR}]`)).map((element) => ({
        element,
        numId: element.getAttribute(LIST_ID_ATTR) ?? '',
        level: Number.parseInt(element.getAttribute(LIST_LEVEL_ATTR) ?? '0', 10) || 0,
        empty: !hasContent(element),
    }));

/*
 * A numbered paragraph that BEGINS with a page break reaches us as two list
 * items — docx-preview splits it at the break — an empty one holding only the
 * marker, then the hard-break element, then the real text. Word numbers the
 * paragraph once, so the empty half is removed; left in, it takes a number of
 * its own and every later heading is one too high (Al Kous: "Payment…" 4, not 3).
 */
const dropSplitFragments = (root: ParentNode): number => {
    let dropped = 0;

    for (const element of Array.from(root.querySelectorAll<HTMLElement>(`[${LIST_ID_ATTR}]`))) {
        if (hasContent(element) || element.querySelector('img,table')) continue;

        const breaker = element.nextElementSibling;
        const next = breaker?.nextElementSibling;

        if (!breaker?.hasAttribute('data-kvmb-break') || !next) continue;

        // "Page break before" on the NEXT paragraph leaves a real empty paragraph above it.
        if (breaker.getAttribute('data-kvmb-break-origin') == 'paragraph') continue;

        const same =
            next.getAttribute(LIST_ID_ATTR) == element.getAttribute(LIST_ID_ATTR) &&
            next.getAttribute(LIST_LEVEL_ATTR) == element.getAttribute(LIST_LEVEL_ATTR);

        if (same && hasContent(next as HTMLElement)) {
            element.remove();
            dropped += 1;
        }
    }

    return dropped;
};

/**
 * The (outer, inner) pair to merge, or null when the document does not have this
 * shape.
 *
 * Every condition here is a reason NOT to merge, so a document that merely has
 * several lists keeps them separate:
 *
 *  - the outer list must be used at level 0 only, and always with text: it is a
 *    run of headings, not a list with substructure of its own;
 *  - the inner list must never carry real content at level 0, or level 0 already
 *    means something and would be overwritten;
 *  - the inner list must actually use a deeper level, or there is nothing to
 *    renumber;
 *  - the first inner item must come after the first outer one, so the headings
 *    really are the outer level of the same outline.
 */
const findChain = (items: Item[]): { outer: string; inner: string } | null => {
    const byId = new Map<string, Item[]>();
    for (const item of items) {
        const list = byId.get(item.numId);
        if (list) list.push(item);
        else byId.set(item.numId, [item]);
    }

    let best: { outer: string; inner: string; weight: number } | null = null;

    for (const [outer, outerItems] of byId) {
        if (outerItems.length < 2) continue;
        if (outerItems.some((item) => item.level != 0 || item.empty)) continue;

        for (const [inner, innerItems] of byId) {
            if (inner == outer) continue;

            const atZero = innerItems.filter((item) => item.level == 0);
            const deeper = innerItems.filter((item) => item.level > 0);

            if (!deeper.length) continue;

            /*
             * Level 0 of the inner list must be vestigial — the placeholder slot
             * the headings are about to take over — but not necessarily empty.
             *
             * One sample's numId=15 has two stray level-0 paragraphs among 49 items,
             * left behind by editing rather than meant as list content. Demanding
             * that level 0 be entirely empty rejected the real chain there and
             * let a coincidental pair match instead, which numbered the second
             * section "1.4" under a heading Word shows as "2.". So the test is
             * that level 0 is marginal against the substance below it.
             */
            if (atZero.filter((item) => !item.empty).length * 4 > deeper.length) continue;

            const firstOuter = items.indexOf(outerItems[0]);
            const firstInner = items.findIndex(
                (item) => item.numId == inner && item.level > 0
            );

            if (firstInner < firstOuter) continue;

            // Interleaved: at least one outer heading sits between two inner
            // items, which is what makes them one outline rather than two lists
            // that merely follow each other.
            const lastInner = items.map((item) => item.numId).lastIndexOf(inner);
            const interleaved = outerItems.some((item) => {
                const at = items.indexOf(item);
                return at > firstInner && at < lastInner;
            });

            if (!interleaved) continue;

            /*
             * Several pairs can pass these tests in a document with many lists,
             * and taking the first one found made the result depend on map order
             * — one sample matched a two-item heading run against an unrelated
             * twelve-item list before reaching its real outline. The best
             * candidate is the one covering the most paragraphs, which is the
             * document's main outline rather than some incidental pair.
             */
            const weight = outerItems.length + innerItems.length;

            if (!best || weight > best.weight) best = { outer, inner, weight };
        }
    }

    return best ? { outer: best.outer, inner: best.inner } : null;
};

/**
 * Merges the chained lists in `html`, returning it unchanged when the document
 * does not have that shape.
 */
export interface ChainReport {
    /** Numbered paragraphs seen in the flattened HTML. */
    items: number;
    /** The two numbering definitions merged, or null when the shape did not match. */
    chain: { outer: string; inner: string } | null;
    /** Headings retagged into the sub-list. */
    retagged: number;
    /** Empty level-0 placeholders removed. */
    removed: number;
}

/**
 * The last run's report, for diagnosing an import that numbered wrongly.
 *
 * Read it from the console with `kvmbOutlineChain()`. `chain: null` means the
 * document did not match the two-definition shape, so its lists were left as
 * Word declared them.
 */
let lastReport: ChainReport | null = null;

const publishReport = (report: ChainReport) => {
    lastReport = report;

    const globals = globalThis as typeof globalThis & {
        kvmbOutlineChain?: () => ChainReport | null;
    };

    globals.kvmbOutlineChain ??= () => lastReport;
};

/**
 * The two numbering definitions the last run joined, or null when it joined
 * none.
 *
 * The headings move into the sub-list's level 0, so that level's definition has
 * to move with them — see `adoptChainedLevelZero`, which reads this.
 */
export const lastOutlineChain = (): { outer: string; inner: string } | null =>
    lastReport?.chain ?? null;

export const chainOutlineLists = (html: string): string => {
    const report: ChainReport = {
        items: 0,
        chain: null,
        retagged: 0,
        removed: 0,
    };

    publishReport(report);

    if (html.indexOf(LIST_ID_ATTR) < 0) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const split = dropSplitFragments(doc.body);
    report.removed += split;

    const items = readItems(doc.body);
    report.items = items.length;
    if (items.length == 0) return split ? doc.body.innerHTML : html;

    const chain = findChain(items);
    report.chain = chain;
    if (!chain) return split ? doc.body.innerHTML : html;

    /*
     * Only the STRUCTURE is changed here — which numbering instance each
     * paragraph belongs to. The numbers themselves are no longer this module's
     * business: markers are derived from the instance counter at render time, so
     * retagging a heading into the sub-list is enough to make "2." and "2.1"
     * share one counter, and rewriting Word's rendered marker text (which this
     * module used to do) would only pin a number that must stay live.
     */
    for (const item of items) {
        if (item.numId == chain.outer) {
            // A heading becomes level 0 of the inner list, so the whole outline
            // is one numbering run and "2." and "2.1" share a counter.
            item.element.setAttribute(LIST_ID_ATTR, chain.inner);
            item.element.setAttribute(LIST_LEVEL_ATTR, '0');
            report.retagged += 1;
            continue;
        }

        if (item.numId != chain.inner) continue;

        if (item.level == 0) {
            /*
             * The empty placeholder. Word renders nothing for it — it exists to
             * hold the level-0 slot — so keeping it would put a stray "1." of its
             * own into the document, which is what the editor was showing.
             * Removed outright rather than hidden: an empty list item still takes
             * a number, and the heading above it now owns level 0.
             *
             * One that carries real text is kept: it is a genuine paragraph, and
             * dropping it would lose content. It simply takes its place in the
             * outline alongside the retagged headings.
             */
            if (item.empty) {
                item.element.remove();
                report.removed += 1;
            }
            continue;
        }

    }

    return doc.body.innerHTML;
};
