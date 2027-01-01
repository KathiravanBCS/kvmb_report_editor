/*
 * The editor gives every page the main section's margins. A Word section with smaller ones, like a cover or a divider,
 * sized its tables for a wider and taller page body, so their widths and row heights are scaled to the editor's body.
 */
import { getPageMetrics } from '../pagination/pageGeometry';

import { SECTION_START_ATTR } from './sectionBreaks';
import type { DocxSection } from './wordDocument';

interface Fit {
    width: number;
    height: number;
}

const bodyOf = (section: DocxSection) => {
    const { contentWidthPx, usableHeightPx } = getPageMetrics(section.pageSetup);

    return { width: contentWidthPx, height: usableHeightPx };
};

const scaled = (value: string, factor: number): string => {
    const match = /^([\d.]+)(px|pt|in|cm|mm)$/.exec(value.trim());

    return match ? `${Math.round(Number(match[1]) * factor * 100) / 100}${match[2]}` : value;
};

const fitTable = (table: HTMLTableElement, { width, height }: Fit) => {
    for (const element of [table, ...Array.from(table.querySelectorAll<HTMLElement>('table, col, tr, td, th'))]) {
        const { style } = element;

        if (width < 1) {
            if (style.width) style.width = scaled(style.width, width);
            if (style.minWidth) style.minWidth = scaled(style.minWidth, width);
        }

        if (height < 1 && style.height) style.height = scaled(style.height, height);
    }
};

/** Scales the tables of each section whose page body is larger than the editor's; returns how many were. */
export const fitSectionsToPage = (root: HTMLElement, sections: DocxSection[], governing: DocxSection): number => {
    if (sections.length < 2) return 0;

    const page = bodyOf(governing);
    const fits = sections.map((section): Fit => {
        const body = bodyOf(section);

        return { width: Math.min(1, page.width / body.width), height: Math.min(1, page.height / body.height) };
    });

    let section = 0;
    let count = 0;

    for (const block of Array.from(root.children) as HTMLElement[]) {
        const fit = fits[section];
        const tables =
            block instanceof HTMLTableElement
                ? [block]
                : Array.from(block.querySelectorAll('table')).filter((table) => !table.parentElement?.closest('table'));

        if (fit && (fit.width < 1 || fit.height < 1)) {
            for (const table of tables) fitTable(table, fit);
            count += tables.length;
        }

        // A section begins after the break that names it.
        const selector = `[${SECTION_START_ATTR}]`;
        const start = block.matches(selector) ? block : block.querySelector(selector);
        const next = Number.parseInt(start?.getAttribute(SECTION_START_ATTR) ?? '', 10) - 1;

        if (next > 0 && next < sections.length) section = next;
    }

    return count;
};
