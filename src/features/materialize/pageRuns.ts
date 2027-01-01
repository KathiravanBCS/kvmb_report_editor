/*
 * Runs of consecutive pages, merged back into one page entry each.
 *
 * Word lays out a section's pages itself, so a Word export hands it one section per run of pages
 * that share their running regions, not one per page. Inside a run nothing is cut: a paragraph or
 * table the editor split across two of its pages is whole again, and only run boundaries are cut.
 */
import type { Page, PageItem } from '../pagination/pageModel';

/** Editor pages `from`..`to`, inclusive and 0-based. */
export interface PageRun {
    from: number;
    to: number;
}

/** One page entry per run, holding every item of the run's pages with in-run splits undone. */
export const mergePageRuns = (pages: readonly Page[], runs: readonly PageRun[]): Page[] =>
    runs.map((run, index) => {
        const items: PageItem[] = [];
        const footnotes: string[] = [];

        for (const page of pages.slice(run.from, run.to + 1)) {
            for (const item of page.items) {
                const last = items[items.length - 1];

                // The rest of a paragraph begun earlier in the run: its first entry already holds it.
                if (item.kind == 'lines' && items.some((seen) => seen.kind == 'lines' && seen.element == item.element)) {
                    continue;
                }

                if (
                    item.kind == 'rows' &&
                    last?.kind == 'rows' &&
                    last.table == item.table &&
                    last.lastRow + 1 == item.firstRow
                ) {
                    items[items.length - 1] = { ...last, lastRow: item.lastRow };
                    continue;
                }

                items.push(item);
            }

            footnotes.push(...page.footnotes);
        }

        return {
            index,
            contentTop: pages[run.from].contentTop,
            contentBottom: pages[run.to].contentBottom,
            items,
            footnotes,
        };
    });
