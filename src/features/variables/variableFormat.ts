/*
 * Character formatting for variable tags.
 *
 * A variable is a `contenteditable="false"` span, which RoosterJS models as an
 * opaque Entity. That is what keeps its `{{token}}` from being edited a letter
 * at a time — and it is also why the ribbon could not touch it. Two consequences
 * fall out of it, and this module handles both:
 *
 *  - INSERTING one over a selection dropped the replaced text's formatting.
 *    Turning a 22pt orange heading into a variable left an 11pt black tag, so
 *    the document had to be restyled by hand afterwards.
 *
 *  - FORMATTING one did nothing at all. RoosterJS's `formatSegmentWithContentModel`
 *    hands every selected Entity to `expandEntitySelections`, which bails unless
 *    the entity declares an id and a type; a bare contenteditable span is a
 *    "fake entity" and declares neither, so the segment is dropped before any
 *    format is applied and the command silently no-ops.
 *
 * The fix for both is the same, and it is the model's own mechanism rather than
 * anything written on the element: an Entity segment carries a
 * ContentModelSegmentFormat like any other segment, and `handleEntitySegment`
 * renders it by wrapping the entity in a span with those styles. So a variable
 * is styled by writing that format — copied from the replaced text on insert,
 * or patched by the ribbon afterwards — and the tag inherits it in the DOM.
 */
import { getFormatState } from 'roosterjs-content-model-api';
import { getSelectedSegmentsAndParagraphs, mutateBlock } from 'roosterjs-content-model-dom';
import type {
    ContentModelBlockGroup,
    ContentModelDocument,
    ContentModelFormatState,
    ContentModelSegment,
    ContentModelSegmentFormat,
    IEditor,
    ReadonlyContentModelDocument,
    ReadonlyContentModelSegment,
    ShallowMutableContentModelDocument,
} from 'roosterjs-content-model-types';

import { FONT_SIZE_MENU_ITEMS } from '../../core/editor.constants';

/** Matches the tag the editor inserts; see `variableTagHtml`. */
const VARIABLE_TAG_SELECTOR = '.variable-tag[data-variable]';

export const isVariableSegment = (segment: ReadonlyContentModelSegment): boolean =>
    segment.segmentType == 'Entity' && !!segment.wrapper?.matches?.(VARIABLE_TAG_SELECTOR);

/**
 * The character formatting a variable carries over from the text it replaces.
 *
 * A deliberate list rather than the whole format object: a segment format also
 * holds things that are not character styling and must not be copied onto a tag
 * — a tracked-change mark, the `contenteditable` protection flag, a link's
 * inherited colour. Everything a user can set from the Text tab is here.
 */
const CHARACTER_KEYS = [
    'fontFamily',
    'fontSize',
    'textColor',
    'backgroundColor',
    'fontWeight',
    'italic',
    'underline',
    'strikethrough',
    'superOrSubScriptSequence',
    'letterSpacing',
    'lineHeight',
] as const satisfies readonly (keyof ContentModelSegmentFormat)[];

export type CharacterFormat = Partial<
    Pick<ContentModelSegmentFormat, (typeof CHARACTER_KEYS)[number]>
>;

const characterFormatOf = (format: ContentModelSegmentFormat): CharacterFormat => {
    const copy: Record<string, unknown> = {};

    for (const key of CHARACTER_KEYS) {
        const value = format[key];
        if (value !== undefined) copy[key] = value;
    }

    return copy as CharacterFormat;
};

/**
 * The formatting the caret or selection is currently carrying — what a variable
 * dropped here should look like.
 *
 * The first selected segment answers it for a real selection, and for a collapsed
 * caret the selection marker does: RoosterJS keeps the caret's live format on the
 * marker, which is how typing at a caret picks up the style of the text beside it.
 * Both are the same read, because the marker is the first "segment" in that case.
 */
const formatAtSelection = (model: ReadonlyContentModelDocument): CharacterFormat => {
    const hits = getSelectedSegmentsAndParagraphs(model, false, true);

    for (const [segment] of hits) {
        // An already-present variable answers with its own styling, so replacing
        // one variable with another keeps the look rather than resetting it.
        if (segment.segmentType == 'SelectionMarker' && hits.length > 1) continue;

        return characterFormatOf(segment.format);
    }

    return {};
};

/**
 * Stamps `format` onto every variable in a freshly built model, so the tag that
 * is about to be merged in arrives already wearing the replaced text's styling.
 */
const styleVariablesIn = (group: ContentModelBlockGroup, format: CharacterFormat): void => {
    for (const block of group.blocks) {
        if (block.blockType == 'Paragraph') {
            for (const segment of block.segments) {
                if (isVariableSegment(segment)) Object.assign(segment.format, format);
            }
            continue;
        }

        if (block.blockType == 'BlockGroup') styleVariablesIn(block, format);
    }
};

/**
 * Prepares a variable-tag model for insertion at the current selection.
 *
 * Call inside the same `formatContentModel` pass that merges it, with the model
 * still unmodified — the format has to be read before the merge replaces the
 * selection it is being read from.
 */
export const adoptSelectionFormat = (
    model: ReadonlyContentModelDocument,
    source: ContentModelDocument
): void => styleVariablesIn(source, formatAtSelection(model));

/**
 * Guards the space after a variable tag across the merge about to run.
 *
 * Replacing text re-normalises the segment just before it, and RoosterJS reads a tag there as the
 * start of a line, so a leading space right after the tag is dropped: the earlier tag ends up glued
 * to the words after it. Call with the model still unmodified; the returned function puts the space
 * back once the merge is done.
 */
export const keepSpaceAfterVariable = (model: ShallowMutableContentModelDocument): (() => void) => {
    const [first] = getSelectedSegmentsAndParagraphs(model, false, true, true);
    const paragraph = first?.[1];
    if (!paragraph) return () => undefined;

    const { segments } = paragraph;
    const isFiller = (segment: ContentModelSegment | undefined) =>
        segment?.segmentType == 'SelectionMarker' || (segment?.segmentType == 'Text' && !segment.text);

    let at = segments.indexOf(first[0] as ContentModelSegment) - 1;
    while (at >= 0 && segments[at].segmentType == 'SelectionMarker') at--;

    const before = segments[at];
    if (before?.segmentType != 'Text' || !before.text.startsWith(' ') || !before.text.trim()) {
        return () => undefined;
    }

    let owner = at - 1;
    while (owner >= 0 && isFiller(segments[owner])) owner--;
    if (owner < 0 || !isVariableSegment(segments[owner])) return () => undefined;

    return () => {
        if (!paragraph.segments.includes(before) || before.text.startsWith(' ')) return;

        mutateBlock(paragraph);
        before.text = ` ${before.text}`;
    };
};

/**
 * Applies a character-format change to every variable in the selection.
 *
 * RoosterJS's own format APIs cannot do this (see the header), so the ribbon
 * calls this alongside them: the standard command styles the selected text and
 * this styles the selected tags, in one undo step each.
 *
 * `patch` receives the tag's current format and returns what to change, so a
 * toggle can read the present value — `bold` has to know whether it is turning
 * on or off, and it must agree with the surrounding text rather than flip each
 * tag independently.
 */
export const formatSelectedVariables = (
    editor: IEditor,
    apiName: string,
    patch: (current: CharacterFormat) => CharacterFormat | null
): void => {
    editor.formatContentModel(
        (model: ShallowMutableContentModelDocument) => {
            const hits = getSelectedSegmentsAndParagraphs(model, false, true, true);

            let changed = false;

            for (const [segment] of hits) {
                if (!isVariableSegment(segment)) continue;

                const next = patch(characterFormatOf(segment.format));
                if (!next) continue;

                for (const [key, value] of Object.entries(next)) {
                    if (value === undefined) delete (segment.format as Record<string, unknown>)[key];
                    else (segment.format as Record<string, unknown>)[key] = value;
                }

                changed = true;
            }

            return changed;
        },
        { apiName }
    );
};

/**
 * Runs a format command and applies the same change to the selection's variable
 * tags, which the command itself cannot reach.
 *
 * Every entry point goes through here — ribbon buttons and keyboard shortcuts
 * alike — so Ctrl+B and the Bold button do the same thing to a tag. The second
 * pass is skipped when the selection holds no variable, which is almost always,
 * leaving ordinary formatting exactly as it was; and a selection of nothing BUT
 * a variable still costs one undo step, because the command that could not reach
 * it writes nothing to undo.
 */
export const alsoFormatVariables = (
    editor: IEditor,
    apiName: string,
    run: () => void,
    patch: (current: CharacterFormat) => CharacterFormat | null
): void => {
    // Read before running: a command may collapse or move the selection.
    const hasVariable = selectionHasVariable(editor);

    run();

    if (hasVariable) formatSelectedVariables(editor, apiName, patch);
};

/**
 * The same, for a toggle.
 *
 * The new value is decided once, from the format state before the command runs,
 * and then forced onto every tag — never flipped per tag, which would leave a
 * mixed selection half on and disagreeing with its own text.
 */
export const toggleWithVariables = (
    editor: IEditor,
    apiName: string,
    run: () => void,
    key: 'fontWeight' | 'italic' | 'strikethrough',
    isOn: (state: ContentModelFormatState) => boolean
): void => {
    const turningOn = !isOn(getFormatState(editor));

    alsoFormatVariables(editor, apiName, run, () =>
        key == 'fontWeight'
            ? { fontWeight: turningOn ? 'bold' : undefined }
            : { [key]: turningOn || undefined }
    );
};

/**
 * The next size up or down the ribbon's own ladder, so a tag steps in step with
 * the text beside it. Undefined when the tag has no size of its own to step
 * from, which leaves it inheriting — the right answer, since it is then already
 * following the text.
 */
export const steppedFontSize = (
    current: string | undefined,
    direction: 'increase' | 'decrease'
): string | undefined => {
    const points = Number.parseFloat((current ?? '').replace(/pt$/i, ''));
    if (!Number.isFinite(points)) return undefined;

    const ladder = FONT_SIZE_MENU_ITEMS.map((item) => Number.parseFloat(item.key)).filter((size) =>
        Number.isFinite(size)
    );

    const next =
        direction == 'increase'
            ? ladder.find((size) => size > points)
            : [...ladder].reverse().find((size) => size < points);

    return next === undefined ? undefined : `${next}pt`;
};

/** Whether the selection holds at least one variable, so the ribbon can skip the
 *  extra pass — and its undo step — when there is nothing to style. */
export const selectionHasVariable = (editor: IEditor): boolean => {
    let found = false;

    editor.formatContentModel(
        (model) => {
            found = getSelectedSegmentsAndParagraphs(model, false, true).some(([segment]) =>
                isVariableSegment(segment)
            );

            // Read-only: no undo snapshot, no DOM write.
            return false;
        },
        { apiName: 'variableSelectionCheck' }
    );

    return found;
};
