// Where the page number sits in the document's header or footer and how its text reads. The number is
// an ordinary block holding {{page}} fields, so placing it edits that block rather than a setting.
import { hasRunningContent } from '../header-footer/headerFooter';
import type { HeaderFooterState, RunningSlot } from '../header-footer/headerFooter';
import { PAGES_FIELD, PAGE_FIELD, fieldBlocks, isNumberOnly } from './pageNumbering';

export type NumberAlign = 'left' | 'center' | 'right';

export interface NumberPlacement {
    slot: RunningSlot;
    align: NumberAlign;
    /** The text the number reads as, with its fields; null keeps what is already typed. */
    template: string | null;
}

export interface NumberTextFormat {
    value: string;
    label: string;
    template: string;
}

export const NUMBER_TEXT_FORMATS: NumberTextFormat[] = [
    { value: 'plain', label: '1', template: PAGE_FIELD },
    { value: 'page', label: 'Page 1', template: `Page ${PAGE_FIELD}` },
    { value: 'pageOf', label: 'Page 1 of 5', template: `Page ${PAGE_FIELD} of ${PAGES_FIELD}` },
    { value: 'pageDash', label: 'Page - 1', template: `Page - ${PAGE_FIELD}` },
    { value: 'dashed', label: '- 1 -', template: `- ${PAGE_FIELD} -` },
    { value: 'ofTotal', label: '1 of 5', template: `${PAGE_FIELD} of ${PAGES_FIELD}` },
    { value: 'slash', label: '1 / 5', template: `${PAGE_FIELD} / ${PAGES_FIELD}` },
    { value: 'accentBar', label: '1 | Page', template: `${PAGE_FIELD} | Page` },
];

export const CUSTOM_FORMAT = 'custom';
export const AS_TYPED_FORMAT = 'asTyped';

const escapeHtml = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** What an author typed as the number's text, with {page} and {pages} for the fields, as markup. */
export const customTemplate = (typed: string): string =>
    escapeHtml(typed.trim()).replace(/\{\{?pages\}?\}/gi, PAGES_FIELD).replace(/\{\{?page\}?\}/gi, PAGE_FIELD);

/** The format a stored template is one of, or the custom one. */
export const formatOfTemplate = (template: string): string =>
    NUMBER_TEXT_FORMATS.find((format) => format.template == template)?.value ?? CUSTOM_FORMAT;

/** The reverse of customTemplate: markup back to what the author would type. */
export const typedOfTemplate = (template: string): string =>
    template
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&amp;/g, '&')
        .split(PAGES_FIELD)
        .join('{pages}')
        .split(PAGE_FIELD)
        .join('{page}');

const SLOTS: RunningSlot[] = ['footer', 'header'];

const holderOf = (html: string): HTMLTemplateElement => {
    const holder = document.createElement('template');
    holder.innerHTML = html;

    return holder;
};

const isColumn = (block: HTMLElement): boolean => !!block.querySelector('[data-kvmb-col]') || !!block.closest('[data-kvmb-col]');

const alignOf = (block: HTMLElement): NumberAlign => {
    const column = block.querySelector('[data-kvmb-col]') ?? block.closest('[data-kvmb-col]');
    const named = column?.getAttribute('data-kvmb-col') ?? block.style.textAlign;

    return named == 'center' || named == 'right' ? named : 'left';
};

const INLINE = new Set(['SPAN', 'B', 'I', 'U', 'STRONG', 'EM', 'FONT']);

/** Whether the block is the number alone, not text that shares its line (a report title, a company name). */
const isSoleNumber = (block: HTMLElement): boolean => !isColumn(block) && isNumberOnly(block);

/** The element that holds the number's text: the block, or the one styled run inside it. Null for anything busier. */
const textHost = (block: HTMLElement): HTMLElement | null => {
    if (!isSoleNumber(block)) return null;

    const children = [...block.children].filter((child) => child.tagName != 'BR');
    if (!children.length) return block;

    const only = children[0] as HTMLElement;
    const bare = [...block.childNodes].every((node) => node == only || node.nodeType != Node.TEXT_NODE || !node.textContent?.trim());

    return children.length == 1 && bare && INLINE.has(only.tagName) && !only.children.length ? only : null;
};

/** The page number the document's header or footer holds: where it sits and what it reads as. */
export const detectPlacement = (state: HeaderFooterState): (NumberPlacement & { movable: boolean; shared: boolean }) | null => {
    for (const slot of SLOTS) {
        const found = fieldBlocks(holderOf(state[slot]).content, [PAGE_FIELD]).find((entry) => entry.block)?.block;
        if (!found) continue;

        const host = textHost(found);

        return {
            slot,
            align: alignOf(found),
            template: host ? host.innerHTML.trim() || null : null,
            movable: isSoleNumber(found),
            shared: !isColumn(found) && !isNumberOnly(found),
        };
    }

    return null;
};

/** The number's text written into its block, keeping the styled run that carries it. */
const writeText = (block: HTMLElement, template: string): void => {
    (textHost(block) ?? block).innerHTML = template;
};

const newBlock = (align: NumberAlign, template: string): string => `<p style="text-align: ${align};">${template}</p>`;

/**
 * The document's page number moved to `placement` and written as it says. The block that holds it is
 * rewritten in place where it already is and carried over where it is not; a second number-only block
 * is dropped, and anything else in the header or footer is left as it is. A number that shares its
 * block with other text or sits in a column line stays where it is.
 */
export const placePageNumber = (state: HeaderFooterState, placement: NumberPlacement): HeaderFooterState => {
    const holders = new Map<RunningSlot, HTMLTemplateElement>(SLOTS.map((slot) => [slot, holderOf(state[slot])]));
    const entries = SLOTS.flatMap((slot) =>
        fieldBlocks(holders.get(slot)!.content, [PAGE_FIELD])
            .filter((entry) => entry.block)
            .map((entry) => ({ slot, block: entry.block as HTMLElement }))
    );
    const unique = [...new Map(entries.map((entry) => [entry.block, entry])).values()];
    const keep = unique.find((entry) => entry.slot == placement.slot) ?? unique[0];

    if (keep && !isSoleNumber(keep.block)) return state;

    for (const entry of unique) {
        if (entry != keep && isNumberOnly(entry.block)) entry.block.remove();
    }

    const target = holders.get(placement.slot)!;

    if (keep && keep.slot == placement.slot) {
        keep.block.style.textAlign = placement.align;
        if (placement.template !== null) writeText(keep.block, placement.template);
    } else {
        const moved = keep?.block ?? null;
        keep?.block.remove();

        if (moved) {
            moved.style.textAlign = placement.align;
            if (placement.template !== null) writeText(moved, placement.template);
        }

        const html = moved ? moved.outerHTML : newBlock(placement.align, placement.template ?? PAGE_FIELD);
        target.innerHTML = hasRunningContent(target.innerHTML) ? target.innerHTML + html : html;
    }

    return { ...state, header: holders.get('header')!.innerHTML, footer: holders.get('footer')!.innerHTML };
};
