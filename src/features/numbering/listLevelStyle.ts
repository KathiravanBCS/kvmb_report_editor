/*
 * Per-level marker styling and indentation for outline lists.
 *
 * Word's "Define New Multilevel List" edits the numbering DEFINITION, not the
 * paragraphs: change level 1's marker font and every "1.", "2.", "3." in that
 * list follows. This module does the same by rewriting the level inside the
 * scheme stored on the list's root <ol>, so a change reaches its siblings
 * through the existing applier rather than a document-wide propagation pass.
 */
import {
    getFirstSelectedListItem,
    isElementOfType,
    isNodeOfType,
    mutateBlock,
    normalizeContentModel,
} from 'roosterjs-content-model-dom';
import { findListItemsInSameThread } from 'roosterjs-content-model-api';

import type {
    IEditor,
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelListItem,
} from 'roosterjs-content-model-types';

import { INSTANCE_KEY } from './listInstance';
import { formatOfLevel, levelFormatKey, levelWithFormat, sameFormat } from './numberFormat';
import type { NumberFormat } from './numberFormat';
import {
    MAX_LEVELS,
    OUTLINE_SCHEMES,
    readSchemeForElement,
    readSchemeForItem,
    stampOutlineScheme,
} from './multilevelNumbering';
import type { OutlineLevel, OutlineMarkerFormat, OutlineScheme } from './multilevelNumbering';

/** The marker properties the stylist panel can set, plus the level's indents. */
export interface ListLevelStyle {
    fontFamily?: string;
    fontSize?: string;
    fontWeight?: string;
    textColor?: string;
    italic?: boolean;
    /** How the level numbers its items; undefined leaves the level's own format alone. */
    numberFormat?: NumberFormat;
    /** Distance from the text margin to the marker, in inches. */
    indentAt?: number;
    /** Distance from the text margin to the item's text, in inches. */
    textIndent?: number;
}

/** The panel talks in points, like the ribbon; the scheme stores inches. */
export const POINTS_PER_INCH = 72;

const MARKER_KEYS = ['fontFamily', 'fontSize', 'fontWeight', 'textColor', 'italic'] as const;

/**
 * A scheme edited in place stops matching the built-in it came from, so it has
 * to travel with the document rather than be looked up by id. Cloning to a
 * custom id makes `stampOutlineScheme` store the whole definition under
 * `kvmbOutlineDef`, which is what survives a save and reload.
 */
const CUSTOM_PREFIX = 'custom:';

const toCustom = (scheme: OutlineScheme): OutlineScheme => ({
    ...scheme,
    id: scheme.id.startsWith(CUSTOM_PREFIX) ? scheme.id : `${CUSTOM_PREFIX}${scheme.id}`,
    levels: scheme.levels.map((level) => ({ ...level, marker: { ...level.marker } })),
});

/**
 * Applies the panel's values to one level.
 *
 * A key that is present with the value undefined is CLEARED, so a marker override
 * can be undone; a key that is absent is left alone, so a caller that only moves
 * the indents does not wipe the marker font.
 */
const withStyle = (level: OutlineLevel, style: ListLevelStyle, depth: number): OutlineLevel => {
    const marker: OutlineMarkerFormat = { ...level.marker };

    for (const key of MARKER_KEYS) {
        if (!(key in style)) continue;

        const value = style[key];

        if (value === undefined) delete marker[key];
        else (marker as Record<string, unknown>)[key] = value;
    }

    let next: OutlineLevel = { ...level, marker };

    if (style.numberFormat && !sameFormat(style.numberFormat, formatOfLevel(level, depth))) {
        next = levelWithFormat(next, depth, style.numberFormat);
    }

    if (!Object.keys(marker).length) delete next.marker;

    if ('indentAt' in style) {
        if (style.indentAt === undefined) delete next.indentAt;
        else next.indentAt = style.indentAt;
    }

    if ('textIndent' in style) {
        if (style.textIndent === undefined) delete next.textIndent;
        else next.textIndent = style.textIndent;
    }

    return next;
};

/** The outermost <ol> holding the caret, which is where the scheme is stored. */
const outermostList = (editor: IEditor): HTMLElement | null => {
    const selection = editor.getDOMSelection();
    const anchor =
        selection?.type == 'range'
            ? selection.range.startContainer
            : selection?.type == 'image'
              ? selection.image
              : selection?.type == 'table'
                ? selection.table
                : null;

    if (!anchor) return null;

    const helper = editor.getDOMHelper();
    let element: HTMLElement | null = isNodeOfType(anchor, 'ELEMENT_NODE')
        ? (anchor as HTMLElement)
        : anchor.parentElement;
    let outermost: HTMLElement | null = null;

    while (element && helper.isNodeInEditor(element)) {
        if (isElementOfType(element, 'ol') || isElementOfType(element, 'ul')) {
            outermost = element;
        }
        element = element.parentElement;
    }

    return outermost;
};

const DEFAULT_SCHEME =
    OUTLINE_SCHEMES.find((scheme) => scheme.id == 'decimal') ?? OUTLINE_SCHEMES[0];

/** The scheme governing the caret, falling back to the default outline. */
const schemeAtCaret = (editor: IEditor): OutlineScheme => {
    const list = outermostList(editor);

    return (list && readSchemeForElement(list)) ?? DEFAULT_SCHEME;
};

/**
 * The depth of the list item holding the caret, counted from the list's root.
 * Nesting is what determines which level the panel edits.
 */
export const getSelectedListLevel = (editor: IEditor): number | undefined => {
    let depth: number | undefined;

    editor.formatContentModel(
        (model) => {
            const item = getFirstSelectedListItem(model);

            if (item) depth = Math.max(0, item.levels.length - 1);

            return false;
        },
        { apiName: 'readListLevel' }
    );

    return depth;
};

const LEVEL_STEP_INCHES = 0.25;

/** What the panel should show for the level holding the caret. */
export const getListLevelStyle = (editor: IEditor): ListLevelStyle | undefined => {
    const depth = getSelectedListLevel(editor);

    if (depth === undefined) return undefined;

    const scheme = schemeAtCaret(editor);
    const level = scheme.levels[Math.min(depth, scheme.levels.length - 1)];

    if (!level) return undefined;

    return {
        ...level.marker,
        numberFormat: formatOfLevel(level, Math.min(depth, scheme.levels.length - 1)),
        indentAt: level.indentAt ?? LEVEL_STEP_INCHES * (depth + 1),
        textIndent: level.textIndent,
    };
};

/** The scheme governing the caret, which the panel previews its edits on. */
export const getListLevelScheme = (editor: IEditor): OutlineScheme => schemeAtCaret(editor);

/**
 * The scheme with the style applied to one level, without touching the document.
 * A scheme shorter than the depth repeats its last level, as the renderer does.
 */
export const editedScheme = (
    base: OutlineScheme,
    depth: number,
    style: ListLevelStyle
): OutlineScheme => {
    const target = Math.min(Math.max(depth, 0), MAX_LEVELS - 1);
    const custom = toCustom(base);
    const last = custom.levels[custom.levels.length - 1];

    while (custom.levels.length <= target) {
        custom.levels.push({ ...last, marker: { ...last.marker } });
    }

    custom.levels[target] = withStyle(custom.levels[target], style, target);

    return custom;
};

/** The `<li>` holding the caret, which is the item whose text the panel matches. */
const listItemAtCaret = (editor: IEditor): HTMLElement | null => {
    const selection = editor.getDOMSelection();
    const anchor = selection?.type == 'range' ? selection.range.startContainer : null;

    if (!anchor) return null;

    const helper = editor.getDOMHelper();
    let element: HTMLElement | null = isNodeOfType(anchor, 'ELEMENT_NODE')
        ? (anchor as HTMLElement)
        : anchor.parentElement;

    while (element && helper.isNodeInEditor(element)) {
        if (isElementOfType(element, 'li')) return element;
        element = element.parentElement;
    }

    return null;
};

/** The first element painting real text inside the item. */
const firstTextElement = (item: HTMLElement): HTMLElement | null => {
    const walker = item.ownerDocument.createTreeWalker(item, NodeFilter.SHOW_TEXT);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node.textContent?.trim()) return node.parentElement;
    }

    return null;
};

const PIXELS_PER_POINT = 96 / 72;

const BOLD_THRESHOLD = 600;

/**
 * How the caret item's own text is drawn, expressed as marker style.
 *
 * Word draws a number in the paragraph's own font unless the numbering
 * definition overrides it, so "same as the text" is the answer most of the time
 * — and a heading whose number comes out half the size of its words is the sign
 * that some definition overrode it by accident. This is what the panel's
 * "Match text" button offers, so that mismatch can be corrected without the
 * reader having to work out what font and size the paragraph is in.
 *
 * Read from the rendered element rather than the content model: a heading's
 * size lives on its decorator as `2em`, which is meaningless on a marker whose
 * own inherited size is different. What is actually painted is the only answer
 * that transfers.
 */
export const getListLevelTextStyle = (editor: IEditor): ListLevelStyle | undefined => {
    const item = listItemAtCaret(editor);
    const text = item && firstTextElement(item);

    if (!text) return undefined;

    const style = text.ownerDocument.defaultView?.getComputedStyle(text);

    if (!style) return undefined;

    const pixels = Number.parseFloat(style.fontSize);
    const weight = Number.parseInt(style.fontWeight, 10);

    return {
        fontFamily: style.fontFamily || undefined,
        // Half-point precision, as Word states a font size.
        fontSize: Number.isFinite(pixels)
            ? `${Math.round((pixels / PIXELS_PER_POINT) * 2) / 2}pt`
            : undefined,
        // Always stated, never left to inherit: an unset weight on the marker
        // would follow the list's own, which is what the button exists to stop.
        fontWeight: Number.isFinite(weight) && weight >= BOLD_THRESHOLD ? 'bold' : 'normal',
    };
};

/** Which lists an edit reaches: the caret's own, or every list whose level is the same kind. */
export type ListLevelScope = 'list' | 'document';

const levelOf = (scheme: OutlineScheme, depth: number): OutlineLevel =>
    scheme.levels[Math.min(depth, scheme.levels.length - 1)];

/** Every marker key stated, so applying it makes another list's level match instead of keeping its own overrides. */
const EXPLICIT_MARKER: ListLevelStyle = {
    fontFamily: undefined,
    fontSize: undefined,
    fontWeight: undefined,
    textColor: undefined,
    italic: undefined,
};

/** The level put back as its built-in origin defines it; an import has none and only loses its marker font. */
const resetScheme = (base: OutlineScheme, depth: number): OutlineScheme => {
    const target = Math.min(Math.max(depth, 0), MAX_LEVELS - 1);
    const origin = OUTLINE_SCHEMES.find((scheme) => scheme.id == base.id.replace(CUSTOM_PREFIX, ''));
    const original = origin?.levels[target];

    if (!original) return editedScheme(base, depth, EXPLICIT_MARKER);

    const custom = editedScheme(base, depth, {});

    custom.levels[target] = { ...original, marker: { ...original.marker } };

    if (!original.marker) delete custom.levels[target].marker;

    return custom;
};

const collectListItems = (
    group: ReadonlyContentModelBlockGroup,
    into: ReadonlyContentModelListItem[]
) => {
    for (const block of group.blocks) {
        if (block.blockType == 'BlockGroup') {
            if (block.blockGroupType == 'ListItem') into.push(block);
            else collectListItems(block, into);
        } else if (block.blockType == 'Table') {
            block.rows.forEach((row) => row.cells.forEach((cell) => collectListItems(cell, into)));
        }
    }
};

/* A thread excludes items shallower than its start, so stamp from the root-level item above the caret to reach every depth. */
const outlineItems = (
    model: ReadonlyContentModelBlockGroup,
    item: ReadonlyContentModelListItem
): ReadonlyContentModelListItem[] => {
    const all: ReadonlyContentModelListItem[] = [];

    collectListItems(model, all);

    let root = item;

    for (let index = all.indexOf(item); index >= 0; index--) {
        if (all[index].levels.length <= 1) {
            root = all[index];
            break;
        }
    }

    const items = findListItemsInSameThread(model, root);

    return items.includes(item) ? items : [...items, item];
};

/**
 * The numbering thread of every item, in document order: a restart or a change of list type begins
 * a new one, and paragraphs between items do not, as RoosterJS numbers them.
 */
const listThreads = (model: ReadonlyContentModelBlockGroup) => {
    const all: ReadonlyContentModelListItem[] = [];
    const threads = new Map<ReadonlyContentModelListItem, number>();
    let thread = 0;

    collectListItems(model, all);

    all.forEach((item, index) => {
        const level = item.levels[0];
        const previous = all[index - 1]?.levels[0];

        if (!previous || level?.format.startNumberOverride !== undefined || previous.listType != level?.listType) {
            thread++;
        }

        threads.set(item, thread);
    });

    return threads;
};

/**
 * The list an item belongs to: its Word instance when it has one, otherwise its numbering thread. The
 * scheme cannot stand in, since separate lists made from one scheme would then count as a single list.
 */
const listOf = (item: ReadonlyContentModelListItem, threads: Map<ReadonlyContentModelListItem, number>) =>
    item.levels[0]?.dataset[INSTANCE_KEY] ?? `thread:${threads.get(item) ?? 0}`;

interface MatchingItem {
    item: ReadonlyContentModelListItem;
    scheme: OutlineScheme;
    list: string;
}

/**
 * Items of the other lists that have a level at this depth in the same number format as the
 * caret's, so editing "a)" reaches every "a)" list and leaves the "1.1" headings alone.
 */
const matchingItems = (
    model: ReadonlyContentModelBlockGroup,
    base: OutlineScheme,
    depth: number,
    skip: Set<ReadonlyContentModelListItem>
): MatchingItem[] => {
    const key = levelFormatKey(levelOf(base, depth), depth);
    const all: ReadonlyContentModelListItem[] = [];
    const parsed = new Map<string, OutlineScheme | undefined>();
    const threads = listThreads(model);

    collectListItems(model, all);

    const found: MatchingItem[] = [];
    const reached = new Set<string>();

    for (const item of all) {
        const dataset = item.levels[0]?.dataset;
        const raw = `${dataset?.editingInfo ?? ''}|${dataset?.kvmbOutline ?? ''}`;

        if (!parsed.has(raw)) parsed.set(raw, readSchemeForItem(item));

        const scheme = parsed.get(raw);

        if (!scheme || levelFormatKey(levelOf(scheme, depth), depth) != key) continue;

        const list = listOf(item, threads);

        if (item.levels.length - 1 == depth) reached.add(list);

        found.push({ item, scheme, list });
    }

    return found.filter((entry) => !skip.has(entry.item) && reached.has(entry.list));
};

/** How many lists an edit at this level would reach in document scope, the caret's own included. */
export const countListsAtLevel = (editor: IEditor, depth: number): number => {
    let count = 1;

    editor.formatContentModel(
        (model) => {
            const item = getFirstSelectedListItem(model);
            const base = item && readSchemeForItem(item);

            if (!item || !base) return false;

            const own = new Set(outlineItems(model, item));
            const threads = listThreads(model);
            const lists = new Set([...own].map((each) => listOf(each, threads)));
            const others = matchingItems(model, base, depth, own).filter(
                (entry) => !lists.has(entry.list)
            );

            count = 1 + new Set(others.map((entry) => entry.list)).size;

            return false;
        },
        { apiName: 'countListsAtLevel' }
    );

    return count;
};

/**
 * Stamps an edited scheme on the caret's whole outline and, in document scope, on every list
 * whose level at this depth was the same kind. `edit` builds each list's new scheme from its own.
 */
const restampOutlines = (
    editor: IEditor,
    base: OutlineScheme,
    depth: number,
    scope: ListLevelScope,
    edit: (scheme: OutlineScheme, caretList: boolean) => OutlineScheme,
    apiName: string
) => {
    editor.formatContentModel(
        (model) => {
            const item = getFirstSelectedListItem(model);

            if (!item) return false;

            const own = new Set(outlineItems(model, item));
            const mine = edit(base, true);

            own.forEach((each) => stampOutlineScheme(mutateBlock(each), mine));

            if (scope == 'document' && readSchemeForItem(item)) {
                const edited = new Map<string, OutlineScheme>();

                for (const { item: other, scheme } of matchingItems(model, base, depth, own)) {
                    const key = `${scheme.id}|${other.levels[0]?.dataset.editingInfo ?? ''}`;
                    const next = edited.get(key) ?? edit(scheme, false);

                    edited.set(key, next);
                    stampOutlineScheme(mutateBlock(other), next);
                }
            }

            normalizeContentModel(model);

            return true;
        },
        { apiName }
    );
};

/**
 * Writes the style onto one level of the caret's list, and in document scope onto the same
 * level of every list in the same number format. Every item of an outline is restamped
 * because the scheme lives on the root and `stampOutlineScheme` is what writes it.
 */
export const setListLevelStyle = (
    editor: IEditor,
    depth: number,
    style: ListLevelStyle,
    scope: ListLevelScope = 'list'
) => {
    editor.focus();

    restampOutlines(
        editor,
        schemeAtCaret(editor),
        depth,
        scope,
        (scheme, caretList) =>
            editedScheme(scheme, depth, caretList ? style : { ...EXPLICIT_MARKER, ...style }),
        'setListLevelStyle'
    );
};

/** Puts a level back as its built-in scheme defines it — number format, indents and marker. */
export const resetListLevelStyle = (
    editor: IEditor,
    depth: number,
    scope: ListLevelScope = 'list'
) => {
    editor.focus();

    restampOutlines(
        editor,
        schemeAtCaret(editor),
        depth,
        scope,
        (scheme) => resetScheme(scheme, depth),
        'resetListLevelStyle'
    );
};

/** Nudges the caret level's marker and text indent together, in inches. */
export const nudgeListLevelIndent = (editor: IEditor, deltaInches: number) => {
    const current = getListLevelStyle(editor);
    const depth = getSelectedListLevel(editor);

    if (!current || depth === undefined) return false;

    const indentAt = Math.max(0, (current.indentAt ?? 0) + deltaInches);
    const gap =
        current.textIndent !== undefined && current.indentAt !== undefined
            ? Math.max(0, current.textIndent - current.indentAt)
            : LEVEL_STEP_INCHES;

    setListLevelStyle(editor, depth, { indentAt, textIndent: indentAt + gap });

    return true;
};
