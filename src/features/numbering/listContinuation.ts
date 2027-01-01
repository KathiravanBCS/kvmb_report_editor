// Word's list numbering commands over the editor's list identity: numbering a paragraph continues the numbered list
// above it, Continue numbering joins a list onto the one above, and a restart begins a new sequence from an item on.
import {
    NumberingListType,
    createListLevel,
    getFirstSelectedListItem,
    getOrderedListNumberStr,
    mutateBlock,
} from 'roosterjs-content-model-dom';
import { findListItemsInSameThread, setListType } from 'roosterjs-content-model-api';
import type {
    ContentModelListLevel,
    IEditor,
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelDocument,
    ReadonlyContentModelListItem,
    ReadonlyContentModelListLevel,
} from 'roosterjs-content-model-types';

import { INSTANCE_KEY, RESTART_KEY, formatRestart } from './listInstance';
import { listLevelLimit, listLevelNumbering, parseListMarker, previewListMarker } from './multilevelNumbering';

interface PlacedItem {
    item: ReadonlyContentModelListItem;
    parent: ReadonlyContentModelBlockGroup;
}

/** Every list item in document order, with the group it sits in. */
const listItemsIn = (group: ReadonlyContentModelBlockGroup, found: PlacedItem[] = []): PlacedItem[] => {
    for (const block of group.blocks) {
        if (block.blockType == 'BlockGroup') {
            if (block.blockGroupType == 'ListItem') found.push({ item: block, parent: group });
            listItemsIn(block, found);
        } else if (block.blockType == 'Table') {
            block.rows.forEach((row) => row.cells.forEach((cell) => listItemsIn(cell, found)));
        }
    }

    return found;
};

/** The nearest list item above `item` in its own group, passing over any in `skip`. */
const listItemAbove = (
    { item, parent }: PlacedItem,
    skip: ReadonlySet<ReadonlyContentModelListItem> = new Set()
): ReadonlyContentModelListItem | null => {
    for (let index = parent.blocks.indexOf(item) - 1; index >= 0; index--) {
        const block = parent.blocks[index];

        if (block.blockType == 'BlockGroup' && block.blockGroupType == 'ListItem' && !skip.has(block)) return block;
    }

    return null;
};

const instanceOfItem = (item: ReadonlyContentModelListItem): string | undefined =>
    item.levels[0]?.dataset[INSTANCE_KEY];

/** A top level that carries on `level`'s sequence: same list and style, without a start of its own. */
const continuingLevel = (level: ReadonlyContentModelListLevel): ContentModelListLevel => {
    const format = { ...level.format };
    const dataset = { ...level.dataset };

    delete format.startNumberOverride;
    delete dataset[RESTART_KEY];

    return createListLevel(level.listType, format, dataset);
};

const joinTopLevel = (item: ReadonlyContentModelListItem, above: ReadonlyContentModelListItem) => {
    const mutable = mutateBlock(item);

    mutable.levels = [continuingLevel(above.levels[0]), ...mutable.levels.slice(1)];
};

const isNumbered = (item: ReadonlyContentModelListItem | null): item is ReadonlyContentModelListItem =>
    item?.levels[0]?.listType == 'OL';

/** `current` and the items after it that belong to its own sequence. */
const sequenceFrom = (model: ReadonlyContentModelDocument, all: PlacedItem[], at: number): PlacedItem[] => {
    const current = all[at].item;
    const instance = instanceOfItem(current);

    if (instance) return all.slice(at).filter(({ item }) => instanceOfItem(item) == instance);

    const thread = new Set<ReadonlyContentModelListItem>(findListItemsInSameThread(model, current));

    return all.slice(at).filter(({ item }) => thread.has(item));
};

/** Numbered list: a paragraph that becomes numbered continues the numbered list above it, as Word's button does. */
export const toggleNumberedList = (editor: IEditor) => {
    editor.focus();
    editor.formatContentModel(
        (model, context) => {
            context.newPendingFormat = 'preserve';

            const before = new Set(listItemsIn(model).map(({ item }) => item));
            if (!setListType(model, 'OL')) return false;

            const created = listItemsIn(model).filter(({ item }) => !before.has(item));
            const fresh = new Set(created.map(({ item }) => item));

            // Joined at the list's top level, so a heading after "5.3" becomes "6.", not "5.4".
            for (const placed of created) {
                const above = listItemAbove(placed, fresh);
                if (isNumbered(above)) joinTopLevel(placed.item, above);
            }

            return true;
        },
        { apiName: 'toggleNumbering' }
    );
};

/** Word's Continue Numbering: the selected item's list, from it on, carries on the numbered list above. */
export const continueNumbering = (editor: IEditor) => {
    editor.focus();
    editor.formatContentModel(
        (model) => {
            const current = getFirstSelectedListItem(model);
            if (!current) return false;

            const all = listItemsIn(model);
            const at = all.findIndex(({ item }) => item == current);
            const run = sequenceFrom(model, all, at);
            const above = listItemAbove(all[at], new Set(run.map(({ item }) => item)));

            if (!isNumbered(above)) return false;

            const instance = instanceOfItem(current);
            const alreadyContinues = instance
                ? instanceOfItem(above) == instance
                : !instanceOfItem(above) && findListItemsInSameThread(model, current).includes(above);
            if (alreadyContinues) return false;

            run.forEach(({ item }) => joinTopLevel(item, above));
            return true;
        },
        { apiName: 'continueNumbering' }
    );
};

let restartSeq = 0;

/** Whether the list carries a multilevel scheme, whose numbers the editor works out itself. */
const isOutline = (item: ReadonlyContentModelListItem): boolean =>
    (item.levels[0]?.dataset.editingInfo ?? '').includes('kvmbOutline');

/**
 * The number of each level down to the selected item's own, as its marker shows them: 1.2.3 gives [1, 2, 3].
 * A marker with no digits to read (a, i, a bullet) gives 1 for its level.
 */
export const readListNumbers = (editor: IEditor): number[] => readListStart(editor).numbers;

export interface ListStartInfo {
    numbers: number[];
    /** How the marker reads for the given numbers ("III." for 3 in a roman list), when that can be told. */
    preview(numbers: number[]): string | undefined;
    /** The largest number each level can start at. */
    limit(level: number): number;
    /** A level's number as the list writes it: 12 is "12", "L", "l", "XII" or "xii". */
    format(level: number, value: number): string;
    /** The number a level's typed text stands for ("xii" gives 12), or undefined when it is none within the limit. */
    parse(level: number, text: string): number | undefined;
}

/** The marker text a list item paints, or '' when the browser numbers it. */
const markerTextOf = (item: Element): string => {
    const painted = (item as HTMLElement).style.getPropertyValue('--kvmb-marker') || (item as HTMLElement).style.listStyleType || '';

    return /^\s*["']/.test(painted) ? painted.replace(/^\s*["']|["']\s*$/g, '').replace(/\\(["\\])/g, '$1').trim() : '';
};

/**
 * A marker that shows only its own level ("B.") leaves the levels above unread. Each is taken from the nearest item
 * above at that level, whose own marker shows it.
 */
const fillFromItemsAbove = (read: (number | undefined)[], item: Element, editingInfo: string | undefined): void => {
    const root = item.closest('[contenteditable="true"]');
    if (!root) return;

    const depthOf = (li: Element) => {
        let depth = 0;

        for (let node = li.parentElement; node && node !== root; node = node.parentElement) {
            if (node.tagName == 'OL' || node.tagName == 'UL') depth++;
        }

        return depth - 1;
    };
    const items = [...root.querySelectorAll('li')];
    const at = items.indexOf(item as HTMLLIElement);

    for (let level = read.length - 2; level >= 0; level--) {
        if (read[level] !== undefined) continue;

        for (let index = at - 1; index >= 0; index--) {
            if (depthOf(items[index]) != level) continue;

            const above = parseListMarker(editingInfo, level, markerTextOf(items[index]));
            above?.forEach((value, slot) => (read[slot] ??= value));
            break;
        }
    }
};

/** What the Start numbering value dialog needs: the item's own numbers, and a way to show them as its marker. */
export const readListStart = (editor: IEditor): ListStartInfo => {
    let depth = 0;
    let outline = false;
    let editingInfo: string | undefined;

    editor.formatContentModel((model) => {
        const item = getFirstSelectedListItem(model);

        depth = item?.levels.length ?? 0;
        outline = !!item && isOutline(item);
        if (item) editingInfo = (outline ? item.levels[0] : item.levels[depth - 1])?.dataset.editingInfo;

        return false;
    });

    const range = editor.getDOMSelection();
    const node = range?.type == 'range' ? range.range.startContainer : null;
    const item = (node && 'closest' in node ? (node as Element) : node?.parentElement)?.closest('li');
    const marker = item ? markerTextOf(item) : '';
    const found = marker.match(/\d+/g)?.map(Number) ?? [];

    // Only a multilevel outline composes its levels (1.2.3). In any other list the levels above are other lists, often
    // bullets, and the item has just its own number.
    const fields = outline ? Math.max(depth, 1) : 1;
    // Read with the list's own pattern and formats, so "B.3." gives [2, 3] and not just the digits it holds.
    const read = outline && marker ? parseListMarker(editingInfo, depth - 1, marker) : undefined;
    if (read && item) fillFromItemsAbove(read, item, editingInfo);
    const numbers = Array.from({ length: fields }, (_, level) =>
        read ? (read[level] ?? 1) : found.length == fields && found[level] >= 1 ? found[level] : 1
    );
    const preview = (values: number[]) => (depth ? previewListMarker(editingInfo, depth - 1, values) : undefined);

    if (fields == 1 && !found.length) {
        const shown = marker;
        const list = item?.parentElement as HTMLOListElement | null | undefined;

        if (shown) {
            // A lettered or roman marker has no digits: the number is the one whose marker reads the same.
            const own = Array.from({ length: 999 }, (_, index) => index + 1).find((n) => preview([n]) == shown);

            if (own) numbers[0] = own;
        } else if (item && list?.tagName == 'OL') {
            // The browser numbers this list: its start, plus the items before this one.
            const before = [...list.children].slice(0, [...list.children].indexOf(item)).filter((child) => child.tagName == 'LI');

            numbers[0] = Math.max(1, (list.start || 1) + before.length);
        }
    }

    const limit = (level: number) => listLevelLimit(editingInfo, level);
    const format = (level: number, value: number) =>
        getOrderedListNumberStr(listLevelNumbering(editingInfo, level), value);
    const parse = (level: number, text: string) => {
        const typed = text.trim().toLowerCase();
        if (!typed) return undefined;

        if (listLevelNumbering(editingInfo, level) == NumberingListType.Decimal) {
            const value = /^\d+$/.test(typed) ? Number(typed) : 0;

            return value >= 1 && value <= limit(level) ? value : undefined;
        }

        for (let value = 1; value <= limit(level); value++) {
            if (format(level, value).toLowerCase() == typed) return value;
        }

        return undefined;
    };

    return { numbers, preview, limit, format, parse };
};

/**
 * Restart from the selected item on. `value` sets the item's own level and leaves the levels above as they are; an array
 * sets the number of every level down to the item's (1.1.1 is [1, 1, 1]). A list numbered by sequence (every imported Word
 * list, every multilevel list) splits there into a new sequence, as Word's Restart Numbering does; any other list takes
 * RoosterJS's own start numbers.
 */
export const setListStart = (editor: IEditor, numbers: number | number[]) => {
    editor.focus();
    editor.formatContentModel(
        (model) => {
            const current = getFirstSelectedListItem(model);
            if (!current) return false;

            const level = current.levels.length - 1;
            // A list that is not a multilevel outline has one number, the item's own.
            if (typeof numbers != 'number' && !isOutline(current)) numbers = numbers[numbers.length - 1];

            const values = typeof numbers == 'number' ? undefined : numbers.slice(0, level + 1);
            const value = typeof numbers == 'number' ? numbers : (values?.[level] ?? 1);
            if (values && values.length != level + 1) return false;

            const from = instanceOfItem(current) ?? (isOutline(current) && values ? 'new' : undefined);

            if (!from) {
                const levels = mutateBlock(current).levels;

                levels[level].format.startNumberOverride = value;
                values?.forEach((start, index) => (levels[index].format.startNumberOverride = start));
                return true;
            }

            const all = listItemsIn(model);
            const at = all.findIndex(({ item }) => item == current);
            const id = `${from}.r${Date.now().toString(36)}${(restartSeq += 1)}`;

            sequenceFrom(model, all, at).forEach(({ item }, index) => {
                const mutable = mutateBlock(item);
                const [top, ...rest] = mutable.levels;
                const dataset: Record<string, string> = { ...top.dataset, [INSTANCE_KEY]: id };

                delete dataset[RESTART_KEY];
                if (index == 0) dataset[RESTART_KEY] = formatRestart({ level, value, from, values });

                // A start of its own is what makes RoosterJS give the restarted item an <ol> of its own.
                const format = { ...top.format };
                delete format.startNumberOverride;
                if (index == 0) format.startNumberOverride = value;

                mutable.levels = [createListLevel(top.listType, format, dataset), ...rest];
            });

            return true;
        },
        { apiName: 'setListStartNumber' }
    );
};
