/*
 * The shared step both exporters run before they build anything of their own.
 *
 *     Page[] + live content
 *            |
 *     materializePages()        <- one call, one representation
 *            |
 *     verifyMaterialization()   <- conservation, on every export
 *            |
 *     PreparedExport ---------> PDF
 *                     \-------> Word
 *
 * Neither exporter derives pages from block geometry any more. If the page model
 * says an element is on page 4, both put it on page 4, because both read the
 * same MaterializedPage[].
 *
 * FIDELITY IS REPORTED, NOT ASSUMED
 * ---------------------------------
 * A document containing a paragraph split between line boxes cannot be
 * reproduced page-for-page yet: `fromLine` is a line index, not a character
 * offset, so Phase 2's materializer emits such a paragraph whole on the page it
 * starts on. That is a real difference from the canvas, and it is surfaced here
 * as a blocker rather than hidden behind an export that claims fidelity it does
 * not have. The caller decides what to do with it; nothing here silently ships a
 * wrong document.
 */
import { materializePages, verifyMaterialization } from './index';
import type {
    MaterializationReport,
    MaterializeArgs,
    MaterializedPage,
    UnsupportedItem,
} from './index';
import type { Page } from '../pagination/pageModel';
import { mergePageRuns } from './pageRuns';
import type { PageRun } from './pageRuns';

export interface PrepareExportArgs {
    /** The live, paginated content element. Cloned; never mutated. */
    content: HTMLElement;
    /** The settled page model for exactly that element. */
    pages: readonly Page[];
    /** Page count the engine settled on, for the conservation check. */
    pageCount: number;
}

export interface PreparedExport {
    /** The pages both exporters consume. */
    pages: MaterializedPage[];
    /** Conservation result; `issues` empty means nothing was lost or repeated. */
    report: MaterializationReport;
    /** Model entries this phase cannot reproduce exactly. */
    unsupported: UnsupportedItem[];
    /**
     * True when every page is a faithful rendering of its Page entry. False
     * means the export will still contain the whole document, but at least one
     * page boundary will not match the canvas.
     */
    faithful: boolean;
    /**
     * Reasons fidelity cannot be guaranteed, phrased for a person. Empty when
     * `faithful` is true.
     */
    blockers: string[];
}

/** One line per distinct problem, rather than one per affected paragraph. */
const describeBlockers = (
    unsupported: UnsupportedItem[],
    report: MaterializationReport
): string[] => {
    const blockers: string[] = [];

    const lineSplits = unsupported.filter((item) => item.kind == 'lines');

    if (lineSplits.length > 0) {
        /*
         * Only paragraphs whose line positions could NOT be measured reach here:
         * a split the materializer resolved is cut exactly and reports nothing.
         * One entry is recorded per affected paragraph, on its first page.
         */
        const paragraphs = lineSplits.length;

        blockers.push(
            `${paragraphs} paragraph${paragraphs == 1 ? '' : 's'} continue across a page ` +
                `boundary but could not be measured, so each is exported whole on the page it ` +
                `starts on and those page breaks will not match the editor exactly.`
        );
    }

    for (const issue of report.issues) {
        blockers.push(`${issue.kind}: ${issue.detail}`);
    }

    return blockers;
};

/**
 * Materializes the page model and checks it, once, for whichever exporter asked.
 *
 * Throws only when the model itself is broken - materializePages refuses to
 * guess. A document it can materialize but not reproduce exactly comes back with
 * `faithful: false` and the reasons, because the export is still usable and the
 * decision to ship it is the caller's.
 */
export const prepareExport = ({
    content,
    pages,
    pageCount,
}: PrepareExportArgs): PreparedExport => {
    const materialized = materializePages({ content, pages });

    const report = verifyMaterialization({
        content,
        pages: materialized.pages,
        unsupported: materialized.unsupported,
        expectedPageCount: pageCount,
    });

    const blockers = describeBlockers(materialized.unsupported, report);

    /*
     * An oversized block spanning pages is expected, not a fidelity problem: it
     * is recorded on every page it covers and emitted once, which is exactly
     * what the canvas shows. Only line splits and conservation issues count.
     */
    const faithful =
        report.issues.length == 0 &&
        !materialized.unsupported.some((item) => item.kind == 'lines');

    return {
        pages: materialized.pages,
        report,
        unsupported: materialized.unsupported,
        faithful,
        blockers,
    };
};

/**
 * As prepareExport, but one materialized page per run of pages (see pageRuns.ts): what the Word
 * export sends, a section each, for Word to lay out. Only splits at run boundaries are cut.
 */
export const prepareRunExport = ({
    content,
    pages,
    runs,
    adjustClone,
}: Omit<PrepareExportArgs, 'pageCount'> & {
    runs: readonly PageRun[];
    adjustClone?: MaterializeArgs['adjustClone'];
}): PreparedExport => {
    const merged = mergePageRuns(pages, runs);
    const materialized = materializePages({ content, pages: merged, adjustClone });

    const report = verifyMaterialization({
        content,
        pages: materialized.pages,
        unsupported: materialized.unsupported,
        expectedPageCount: merged.length,
    });

    return {
        pages: materialized.pages,
        report,
        unsupported: materialized.unsupported,
        faithful:
            report.issues.length == 0 &&
            !materialized.unsupported.some((item) => item.kind == 'lines'),
        blockers: describeBlockers(materialized.unsupported, report),
    };
};

/** Page boundaries as plain data, for comparing one exporter against the other. */
export interface PageBoundary {
    number: number;
    /** Whitespace-free text of everything on the page. */
    text: string;
    /** Tag names of the page's top-level children, in order. */
    blocks: string[];
    /** Table row counts, per table fragment on the page. */
    rows: number[];
}

/**
 * The page structure of a prepared export, independent of output format.
 *
 * Both exporters build their own markup from these pages; running this over each
 * exporter's input proves they used the same boundaries rather than each having
 * paginated for itself.
 */
export const pageBoundaries = (pages: MaterializedPage[]): PageBoundary[] =>
    pages.map((page) => ({
        number: page.number,
        text: (page.element.textContent ?? '').replace(/\s+/g, ''),
        blocks: Array.from(page.element.children).map((child) => child.tagName),
        rows: Array.from(page.element.querySelectorAll('table')).map(
            (table) => table.querySelectorAll('tr').length
        ),
    }));
