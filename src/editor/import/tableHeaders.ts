// Restores Word's "repeat header rows" flag on imported tables.
//
// docx-preview drops it entirely: renderTable() appends every <tr> straight to
// the <table>, the parser wraps them in one implicit <tbody>, and the rendered
// markup contains no <thead> anywhere. So a table the author told Word to repeat
// the header of arrives indistinguishable from one they did not.
//
// This does not exist to make the header repeat on screen — that is decided by
// tables/repeatHeader.ts, which falls back to row 0 precisely because most
// tables carry no flag at all. It exists for the ROUND TRIP: export/index.ts
// maps a <thead> to Word's own repeat-header attribute, so a document that goes
// .docx -> editor -> .docx keeps the flag the author set instead of losing it on
// the way through.

import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/**
 * How many rows at the top of each `w:tbl` carry `w:tblHeader`, in document
 * order.
 *
 * Only a LEADING run counts. Word's flag is per row and can in principle appear
 * anywhere, but only the leading rows are what it repeats; a flagged row in the
 * middle of a table is not a header and putting it in <thead> would move it.
 *
 * Top-level tables only: a nested table's rows are its own, and a `w:tbl`
 * descendant walk would attribute them to the table around it.
 */
const headerCounts = (pkg: DocxPackage): number[] => {
    const doc = pkg.xml('word/document.xml');
    const body = doc?.getElementsByTagNameNS(W_NS, 'body')[0];
    if (!body) return [];

    const counts: number[] = [];

    const walk = (parent: Element) => {
        for (const child of Array.from(parent.children)) {
            if (child.namespaceURI != W_NS) continue;

            if (child.localName != 'tbl') {
                // Tables nested inside a cell are rendered as tables too, so the
                // walk has to reach them in the same order docx-preview does.
                walk(child);
                continue;
            }

            let leading = 0;

            for (const row of Array.from(child.children)) {
                if (row.namespaceURI != W_NS || row.localName != 'tr') continue;

                const properties = row.getElementsByTagNameNS(W_NS, 'trPr')[0];
                const flag = properties?.getElementsByTagNameNS(W_NS, 'tblHeader')[0];

                // w:val="false"/"0" turns the flag off, as everywhere in WordML.
                const value = flag?.getAttributeNS(W_NS, 'val');
                if (!flag || value == 'false' || value == '0') break;

                leading += 1;
            }

            counts.push(leading);
            walk(child);
        }
    };

    walk(body);

    return counts;
};

/**
 * Moves each flagged leading run into a real <thead>.
 *
 * Tables are matched by position: docx-preview renders them in document order,
 * nested ones included, so the Nth `w:tbl` is the Nth `<table>`. A count that
 * does not line up (a table docx-preview skipped, say) leaves every table from
 * that point alone rather than moving the wrong rows — a header row silently
 * hoisted out of the wrong table is worse than a flag not restored.
 */
export const restoreTableHeaders = (html: string, pkg: DocxPackage): string => {
    const counts = headerCounts(pkg);
    if (counts.length == 0) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const tables = Array.from(doc.body.querySelectorAll('table'));

    if (tables.length != counts.length) return html;

    let changed = false;

    tables.forEach((table, index) => {
        const leading = counts[index];
        const rows = Array.from(table.rows);

        // A table whose every row is a header has no body to repeat above.
        if (leading == 0 || leading >= rows.length) return;
        if (table.tHead) return;

        const head = doc.createElement('thead');
        table.insertBefore(head, table.firstChild);

        for (let row = 0; row < leading; row++) head.appendChild(rows[row]);

        changed = true;
    });

    /*
     * A table with no flag is deliberately left alone rather than marked
     * NO_REPEAT_ATTR. In our own reference document two of three multi-page
     * tables carry the flag and the third does not, though all three open with
     * an obvious header row — so the absence of the flag is not evidence the
     * author wanted no repeat, and the row-0 convention is the better default.
     * NO_REPEAT_ATTR stays an explicit opt-out, set by hand or by the UI.
     */
    return changed ? doc.body.innerHTML : html;
};
