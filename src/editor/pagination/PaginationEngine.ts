/*
 * Pagination artifacts: the one place that undoes what the layout engine puts
 * into the DOM. Export, paste and the HTML round-trip all go through here.
 *
 * The engine itself lives in layout.ts; this module stays the public face of the
 * pagination folder for everything that only needs page breaks and cleanup.
 */
import { SPACER_ATTR } from './spacers';

export { HARD_BREAK_ATTR, hardBreakHtml } from './blocks';

/**
 * Removes every pagination artifact from `scope`, in place. Matches only this
 * module's `data-kvmb-pagebreak` attribute, never a tag/class/style heuristic,
 * so it cannot touch user content; also rejoins a row section a table break split.
 *
 * Not for the live editor DOM — detached fragments and parsed copies only.
 * Removing a live spacer here bypasses the spacer store and strands its slot.
 */
export const removePaginationArtifacts = (scope: ParentNode): void => {
    for (const node of Array.from(scope.querySelectorAll(`[${SPACER_ATTR}]`))) {
        node.remove();
    }

    for (const table of Array.from(scope.querySelectorAll('table'))) {
        for (const section of Array.from(table.querySelectorAll('tbody, thead, tfoot'))) {
            const next = section.nextElementSibling;
            if (!next || next.tagName != section.tagName) continue;

            while (next.firstChild) section.appendChild(next.firstChild);
            next.remove();
        }
    }
};

export const stripPaginationArtifacts = (html: string): string => {
    if (!html || html.indexOf(SPACER_ATTR) < 0) return html;

    const parsed = new DOMParser().parseFromString(html, 'text/html');
    removePaginationArtifacts(parsed.body);
    parsed.body.normalize();

    return parsed.body.innerHTML;
};
