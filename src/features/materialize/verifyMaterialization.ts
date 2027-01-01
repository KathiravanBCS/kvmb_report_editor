// Conservation checks for materialized pages.
import { COMMENT_MARKER_SELECTOR } from '../pagination/pageSplit';
import { SPACER_ATTR } from '../pagination/spacers';
import { SPLIT_CONTINUATION_ATTR } from './splitLines';
import { CONTINUED_CELL_ATTR } from './pageMaterializer';
import type { MaterializedPage, UnsupportedItem } from './pageMaterializer';

export interface MaterializationIssue {
    kind:
        | 'text'
        | 'image'
        | 'link'
        | 'cell'
        | 'footnote'
        | 'order'
        | 'page-count'
        | 'duplicate-row';
    detail: string;
}

export interface MaterializationReport {
    pages: number;
    sourceChars: number;
    materializedChars: number;
    images: number;
    links: number;
    cells: number;
    footnoteRefs: number;
    issues: MaterializationIssue[];
}

/** Text with all whitespace removed: what must survive, free of layout noise. */
const dense = (node: Node): string => (node.textContent ?? '').replace(/\s+/g, '');

/** A copy of `root` with pagination artifacts gone, for fair comparison. */
const withoutSpacers = (root: HTMLElement): HTMLElement => {
    const copy = root.cloneNode(true) as HTMLElement;

    for (const spacer of Array.from(copy.querySelectorAll(`[${SPACER_ATTR}]`))) {
        spacer.remove();
    }

    for (const marker of Array.from(copy.querySelectorAll(COMMENT_MARKER_SELECTOR))) {
        marker.remove();
    }

    return copy;
};

const count = (root: ParentNode, selector: string): number =>
    root.querySelectorAll(selector).length;

/** Image sources in document order, so a moved image is still detected. */
const imageSources = (root: ParentNode): string[] =>
    Array.from(root.querySelectorAll('img')).map((img) => img.getAttribute('src') ?? '');

// Link targets, counted once per link rather than once per element.
const linkTargets = (root: ParentNode): string[] =>
    Array.from(root.querySelectorAll(`a[href]:not([${SPLIT_CONTINUATION_ATTR}])`)).map(
        (a) => a.getAttribute('href') ?? ''
    );

const footnoteIds = (root: ParentNode): string[] =>
    Array.from(root.querySelectorAll('.footnote-ref[data-footnote-id]')).map(
        (ref) => ref.getAttribute('data-footnote-id') ?? ''
    );

/** Compares two multisets and describes the difference in both directions. */
const compareBags = (source: string[], produced: string[], label: string): string | null => {
    const tally = new Map<string, number>();

    for (const value of source) tally.set(value, (tally.get(value) ?? 0) + 1);
    for (const value of produced) tally.set(value, (tally.get(value) ?? 0) - 1);

    const missing: string[] = [];
    const extra: string[] = [];

    for (const [value, delta] of tally) {
        if (delta > 0) missing.push(`${value || '(empty)'} x${delta}`);
        if (delta < 0) extra.push(`${value || '(empty)'} x${-delta}`);
    }

    if (missing.length == 0 && extra.length == 0) return null;

    const parts: string[] = [];
    if (missing.length) parts.push(`missing ${missing.slice(0, 5).join(', ')}`);
    if (extra.length) parts.push(`duplicated ${extra.slice(0, 5).join(', ')}`);

    return `${label}: ${parts.join('; ')}`;
};

export interface VerifyArgs {
    content: HTMLElement;
    pages: MaterializedPage[];
    unsupported: UnsupportedItem[];
    expectedPageCount: number;
}

/** Verifies that the materialized pages account for the source document. */
export const verifyMaterialization = ({
    content,
    pages,
    unsupported,
    expectedPageCount,
}: VerifyArgs): MaterializationReport => {
    const issues: MaterializationIssue[] = [];

    const source = withoutSpacers(content);

    const holder = content.ownerDocument.createElement('div');
    for (const page of pages) holder.appendChild(page.element.cloneNode(true));

    const produced = withoutSpacers(holder);

    if (pages.length != expectedPageCount) {
        issues.push({
            kind: 'page-count',
            detail: `materialized ${pages.length} page(s) but the engine settled on ${expectedPageCount}`,
        });
    }

    pages.forEach((page, position) => {
        if (page.index != position || page.number != position + 1) {
            issues.push({
                kind: 'order',
                detail:
                    `page at position ${position} carries index ${page.index} / ` +
                    `number ${page.number}`,
            });
        }
    });

    const sourceText = dense(source);
    const producedText = dense(produced);

    if (sourceText != producedText) {
        const lost = sourceText.length > producedText.length;

        let index = 0;
        while (
            index < sourceText.length &&
            index < producedText.length &&
            sourceText[index] == producedText[index]
        ) {
            index += 1;
        }

        const detail =
            `${lost ? 'content is missing' : 'content is duplicated or added'} - ` +
            `source ${sourceText.length} chars, pages ${producedText.length}; ` +
            `first difference at ${index}: ` +
            `source "...${sourceText.slice(Math.max(0, index - 25), index + 25)}..." vs ` +
            `pages "...${producedText.slice(Math.max(0, index - 25), index + 25)}..."`;

        if (unsupported.length == 0 || lost) {
            issues.push({ kind: 'text', detail });
        }
    }

    const checks: [MaterializationIssue['kind'], string[], string[], string][] = [
        ['image', imageSources(source), imageSources(produced), 'images'],
        ['link', linkTargets(source), linkTargets(produced), 'links'],
        ['footnote', footnoteIds(source), footnoteIds(produced), 'footnote references'],
    ];

    for (const [kind, from, to, label] of checks) {
        const difference = compareBags(from, to, label);
        if (!difference) continue;

        if (unsupported.length == 0 || to.length < from.length) {
            issues.push({ kind, detail: difference });
        }
    }

    const sourceCells = count(source, 'td, th');
    const producedCells = count(
        produced,
        `td:not([${CONTINUED_CELL_ATTR}]), th:not([${CONTINUED_CELL_ATTR}])`
    );

    if (sourceCells != producedCells) {
        issues.push({
            kind: 'cell',
            detail: `source has ${sourceCells} table cell(s), pages have ${producedCells}`,
        });
    }

    const rowText = new Map<string, number>();

    for (const row of Array.from(produced.querySelectorAll('tr'))) {
        const key = dense(row);
        if (!key) continue;
        rowText.set(key, (rowText.get(key) ?? 0) + 1);
    }

    const sourceRowText = new Map<string, number>();

    for (const row of Array.from(source.querySelectorAll('tr'))) {
        const key = dense(row);
        if (!key) continue;
        sourceRowText.set(key, (sourceRowText.get(key) ?? 0) + 1);
    }

    for (const [key, produced_] of rowText) {
        const expected = sourceRowText.get(key) ?? 0;

        if (produced_ > expected) {
            issues.push({
                kind: 'duplicate-row',
                detail:
                    `a table row appears ${produced_} time(s) across the pages but ` +
                    `${expected} time(s) in the source: "${key.slice(0, 40)}"`,
            });
        }
    }

    return {
        pages: pages.length,
        sourceChars: sourceText.length,
        materializedChars: producedText.length,
        images: imageSources(produced).length,
        links: linkTargets(produced).length,
        cells: producedCells,
        footnoteRefs: footnoteIds(produced).length,
        issues,
    };
};
