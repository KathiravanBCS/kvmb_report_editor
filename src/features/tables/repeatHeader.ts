/*
 * What a repeated table header IS, shared by the two paths that need one.
 *
 * A table that crosses a page boundary has to read like Word: the part above the
 * break closes with a bottom rule, the part below opens with a top rule, and the
 * header row is repeated at the top of every continuation. The canvas and the
 * export build that from opposite directions —
 *
 *   canvas   one continuous <table>, spacer sections marking the breaks
 *            (pagination/tableHeaders.ts)
 *   export   one <table> per page, cut from the page model
 *            (materialize/pageMaterializer.ts)
 *
 * — so neither can borrow the other's DOM. What they CAN share is the answer to
 * "which rows are the header?", and that answer has to be identical or a
 * document looks one way on screen and another in the PDF. It lives here.
 *
 * WHY ROW 0 IS A FALLBACK AND NOT A LAST RESORT
 * ---------------------------------------------
 * Three separate things conspire to make the obvious markers useless:
 *
 *   - docx-preview, which renders every imported document, emits no <thead> at
 *     all: renderTable() appends <tr> straight to <table> and the parser wraps
 *     them in one implicit <tbody>.
 *   - Word only writes <w:tblHeader> on tables where the author ticked "repeat
 *     header rows". In our own reference document two of three multi-page tables
 *     carry it and the third does not, though all three open with an obvious
 *     header row that Word repeats on screen anyway.
 *   - <thead> does not repeat itself on the canvas: the browser repeats a thead
 *     band only when the BROWSER paginates, and ours paginates with spacers
 *     inside a single table, so there is one fragment and nothing to repeat
 *     across.
 *
 * So the flag is an input, never the gate. `[data-kvmb-no-repeat-header]` is the
 * escape hatch for a table whose first row is genuinely data.
 */

/** Marks a row (or a whole table) that must not have its first row repeated. */
export const NO_REPEAT_ATTR = 'data-kvmb-no-repeat-header';

/**
 * Value of `data-kvmb-pagebreak` on a repeated header row.
 *
 * Deliberately the spacer attribute: every filter that already drops pagination
 * artifacts — the export's DROP_SELECTORS, the materializer's stripSpacers, the
 * verifier, the page-of-node walks in AdvancedEditor — drops this for free, so a
 * clone can never reach the content model, the undo stack, the .docx or the
 * round-trip back. It is not a decoration; removing it would grow the user's
 * document by one header row per page break.
 */
export const REPEAT_KIND = 'header';

/** True for a row this module cloned, as opposed to one the user typed. */
export const isRepeatedHeader = (row: Element): boolean =>
    row.getAttribute('data-kvmb-pagebreak') == REPEAT_KIND;

/** Rows of a table that are real content, with any clone of ours skipped. */
export const contentRows = (table: HTMLTableElement): HTMLTableRowElement[] =>
    Array.from(table.rows).filter((row) => !isRepeatedHeader(row));

/**
 * The rows to repeat at the top of each continuation of `table`, or an empty
 * array when the table should not repeat anything.
 *
 * Indices are into `contentRows(table)`, not `table.rows`: the caller works in
 * the same index space the page model counts in, which excludes clones.
 */
export const headerRowsOf = (table: HTMLTableElement): HTMLTableRowElement[] => {
    if (table.hasAttribute(NO_REPEAT_ATTR)) return [];

    const rows = contentRows(table);

    // A table with one row has no continuation worth heading: repeating its only
    // row would print the whole table twice.
    if (rows.length < 2) return [];

    const head = table.tHead;

    if (head) {
        const headRows = rows.filter((row) => row.parentElement == head);

        // An empty <thead> is not a header; fall through to the row-0 rule
        // rather than repeating nothing on a table that plainly has one.
        if (headRows.length > 0 && headRows.length < rows.length) return headRows;
    }

    return rows[0].hasAttribute(NO_REPEAT_ATTR) ? [] : [rows[0]];
};

/**
 * A repeat-ready copy of `row`, marked so nothing downstream mistakes it for
 * content.
 *
 * The clone is deep: cells keep their colspan, rowspan, classes and inline
 * styles, which is what makes the repeat line up with the columns above it.
 */
export const cloneHeaderRow = (row: HTMLTableRowElement): HTMLTableRowElement => {
    const copy = row.cloneNode(true) as HTMLTableRowElement;

    copy.setAttribute('data-kvmb-pagebreak', REPEAT_KIND);
    copy.setAttribute('contenteditable', 'false');
    copy.setAttribute('aria-hidden', 'true');

    // A clone carries no identity of its own: ids would be duplicated across
    // pages, and a comment anchor would resolve to the wrong row.
    for (const node of [copy, ...Array.from(copy.querySelectorAll<HTMLElement>('*'))]) {
        node.removeAttribute('id');
        node.removeAttribute('data-comment-id');
        node.removeAttribute('data-kvmb-anchor');
    }

    return copy;
};
