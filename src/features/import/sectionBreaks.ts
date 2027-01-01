/*
 * Which of an imported document's page breaks begin a Word section. The flattener turns every
 * section boundary into the same page break as a typed one, so the paragraph that ends each section
 * is given an invisible bookmark before the render, and the break after it is tagged with the
 * section it starts. The running regions use the tags to find the pages each section covers.
 */
import { HARD_BREAK_ATTR } from '../pagination/PaginationEngine';

/** On a page break: the number (from 1) of the Word section that begins after it. */
export const SECTION_START_ATTR = 'data-kvmb-section';

const MARK_PREFIX = 'kvmbsec';
const MARK_ID_BASE = 940000;

/** The paragraph properties of a paragraph that ends a section: the only place a section's `w:sectPr` sits besides the body's. */
const SECTION_END_PPR = /<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*?<w:sectPr\b(?:(?!<\/w:pPr>)[\s\S])*?<\/w:pPr>/g;

/** `word/document.xml` with a bookmark after the properties of each paragraph that ends a section; null when none does. */
export const plantSectionMarks = (source: string): string | null => {
    let count = 0;

    const planted = source.replace(SECTION_END_PPR, (match) => {
        count += 1;

        return (
            `${match}<w:bookmarkStart w:id="${MARK_ID_BASE + count}" w:name="${MARK_PREFIX}${count}"/>` +
            `<w:bookmarkEnd w:id="${MARK_ID_BASE + count}"/>`
        );
    });

    return count ? planted : null;
};

/**
 * Tags the page break after each section's end mark with the section it starts, and takes the marks
 * out. Run on the markup once its page breaks are the editor's own.
 */
export const tagSectionStarts = (html: string): string => {
    if (!html.includes(MARK_PREFIX)) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const marks = Array.from(doc.body.querySelectorAll<HTMLElement>(`[id^="${MARK_PREFIX}"]`));
    if (!marks.length) return html;

    const breaks = Array.from(doc.body.querySelectorAll<HTMLElement>(`[${HARD_BREAK_ATTR}="page"]`));

    for (const mark of marks) {
        const section = Number.parseInt(mark.id.slice(MARK_PREFIX.length), 10) + 1;
        const next = breaks.find(
            (candidate) => !!(mark.compareDocumentPosition(candidate) & Node.DOCUMENT_POSITION_FOLLOWING)
        );

        if (next && !next.hasAttribute(SECTION_START_ATTR)) next.setAttribute(SECTION_START_ATTR, String(section));
        mark.remove();
    }

    return doc.body.innerHTML;
};
