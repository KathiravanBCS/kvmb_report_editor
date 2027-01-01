/*
 * How many places each variable is tagged in the document, for the Variables panel's badges.
 *
 * The body is not all of it: the header, footer, page rules and text boxes are held apart from the
 * body, so they are read from their own HTML. A tag in a header counts once, however many pages
 * repeat it.
 */
import type { IEditor } from 'roosterjs-content-model-types';

import { CHOICE_KEY_ATTR } from './variables';

import { runningHtmls } from '../header-footer/headerFooter';
import type { HeaderFooterState } from '../header-footer/headerFooter';
import type { FloatingObject } from '../floating/model';

/** Tags by variable id; an id the document never tags is absent. */
export type VariableCounts = Readonly<Record<number, number>>;

export const NO_VARIABLE_COUNTS: VariableCounts = {};

/** The tag the editor writes, and the header/footer token the older editor wrote. */
const TAG_SELECTOR = '.variable-tag[data-variable], .hf-variable-token[data-variable]';

const addTags = (tags: ArrayLike<Element>, into: Record<number, number>) => {
    // A Multiple Choice variable's list (one tagged item per pick) is one place, not one per pick.
    const listCounted = new Set<number>();

    for (let i = 0; i < tags.length; i++) {
        const raw = tags[i].getAttribute('data-variable');
        const id = Number(raw);

        // Draft variables carry a negative id until they are saved, and count like any other.
        if (!raw || !Number.isFinite(id)) continue;

        if (tags[i].hasAttribute(CHOICE_KEY_ATTR)) {
            if (listCounted.has(id)) continue;
            listCounted.add(id);
        }

        into[id] = (into[id] ?? 0) + 1;
    }
};

/** What the held-apart parts of the document tag, read from their HTML. */
export const countVariablesInParts = (
    headerFooter: HeaderFooterState,
    floatingObjects: readonly FloatingObject[]
): VariableCounts => {
    const counts: Record<number, number> = {};
    const htmls = [...runningHtmls(headerFooter), ...floatingObjects.map((box) => box.textHtml)];

    for (const html of htmls) {
        if (!html) continue;

        addTags(new DOMParser().parseFromString(html, 'text/html').querySelectorAll(TAG_SELECTOR), counts);
    }

    return counts;
};

/** What the body tags, read from the live editor. */
export const countVariablesInBody = (editor: IEditor): VariableCounts => {
    const counts: Record<number, number> = {};

    if (!editor.isDisposed()) addTags(editor.getDOMHelper().queryElements(TAG_SELECTOR), counts);

    return counts;
};

export const addCounts = (...all: VariableCounts[]): VariableCounts => {
    const total: Record<number, number> = {};

    for (const counts of all) {
        for (const [id, count] of Object.entries(counts)) total[Number(id)] = (total[Number(id)] ?? 0) + count;
    }

    return total;
};
