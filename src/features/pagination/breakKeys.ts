// Word's keyboard rule for a manual page break: Backspace at the start of the line after it, or Delete
// at the end of the line before it, removes the break and nothing else. Section breaks and
// "page break before" paragraph settings are not manual breaks and are left alone.
import { iterateSelections, mutateBlock } from 'roosterjs-content-model-dom';
import type {
    ContentModelBlock,
    ContentModelBlockGroup,
    ContentModelDocument,
    ContentModelEntity,
    ContentModelParagraph,
    ContentModelSegment,
    EditorPlugin,
    IEditor,
    PluginEvent,
} from 'roosterjs-content-model-types';

import { BREAK_ORIGIN_ATTR, HARD_BREAK_ATTR, PARAGRAPH_BREAK_ORIGIN, isHardBreak } from './blocks';
import { SECTION_START_ATTR } from '../import/sectionBreaks';

type Direction = 'backward' | 'forward';

/** A break the author typed (Ctrl+Enter, `w:br w:type="page"`), as opposed to a section start or paragraph setting. */
export const isManualBreak = (el: Element): boolean => {
    if (!isHardBreak(el)) return false;

    const marker = el.hasAttribute(HARD_BREAK_ATTR) ? el : (el.firstElementChild ?? el);
    return (
        !marker.hasAttribute(SECTION_START_ATTR) &&
        marker.getAttribute(BREAK_ORIGIN_ATTR) != PARAGRAPH_BREAK_ORIGIN
    );
};

const isBlank = (segment: ContentModelSegment) =>
    segment.segmentType == 'SelectionMarker' ||
    (segment.segmentType == 'Text' && !segment.text.replace(/\u200B/g, ''));

const breakEntity = (block: ContentModelBlock | undefined): ContentModelEntity | null => {
    if (!block) return null;
    if (block.blockType == 'Entity') return isHardBreak(block.wrapper) ? block : null;
    if (block.blockType == 'Paragraph') {
        const content = block.segments.filter((s) => !isBlank(s) && s.segmentType != 'Br');
        const only = content.length == 1 ? content[0] : null;
        return only?.segmentType == 'Entity' && isHardBreak(only.wrapper) ? only : null;
    }
    if (block.blockType == 'BlockGroup' && block.blocks.length == 1) {
        if (block.blockGroupType == 'General' || block.blockGroupType == 'FormatContainer') {
            return breakEntity(block.blocks[0]);
        }
    }
    return null;
};

const caretAtEdge = (paragraph: ContentModelParagraph, direction: Direction) => {
    const segments = paragraph.segments;
    const at = segments.findIndex((s) => s.segmentType == 'SelectionMarker');
    if (at < 0) return false;

    if (direction == 'backward') return segments.slice(0, at).every(isBlank);

    const after = segments.slice(at + 1);
    return after.every((s, i) => isBlank(s) || (s.segmentType == 'Br' && i == after.length - 1));
};

/**
 * True when the key belongs to a page break beside the caret: a manual break is removed (one undo
 * step); a section start or paragraph setting is kept, and the key does nothing rather than delete it.
 */
export const deletePageBreak = (editor: IEditor, direction: Direction): boolean => {
    let handled = false;

    editor.formatContentModel(
        (model, context) => {
            let hits = 0;
            let path: ContentModelBlockGroup[] = [];
            let paragraph: ContentModelParagraph | null = null;

            iterateSelections(model as unknown as ContentModelDocument, (groups, _table, block, segments) => {
                hits++;
                if (
                    block?.blockType == 'Paragraph' &&
                    segments?.length == 1 &&
                    segments[0].segmentType == 'SelectionMarker'
                ) {
                    path = groups;
                    paragraph = block;
                }
            });

            if (hits != 1 || !paragraph || !caretAtEdge(paragraph, direction)) return false;

            // The first line of a list item or quote has its break outside that group.
            let line: ContentModelBlock = paragraph;
            let depth = 0;
            while (depth + 1 < path.length) {
                const group = path[depth];
                const edge =
                    direction == 'backward' ? group.blocks[0] : group.blocks[group.blocks.length - 1];
                if (
                    edge != line ||
                    (group.blockGroupType != 'ListItem' && group.blockGroupType != 'FormatContainer')
                ) {
                    break;
                }
                line = group as unknown as ContentModelBlock;
                depth++;
            }

            const parent = path[depth];
            const index = parent ? parent.blocks.indexOf(line) : -1;
            if (index < 0) return false;

            const neighbourIndex = direction == 'backward' ? index - 1 : index + 1;
            const entity = breakEntity(parent.blocks[neighbourIndex]);
            if (!entity) return false;

            handled = true;
            if (!isManualBreak(entity.wrapper)) return false;

            mutateBlock(parent).blocks.splice(neighbourIndex, 1);
            context.deletedEntities.push({
                entity,
                operation: direction == 'backward' ? 'removeFromEnd' : 'removeFromStart',
            });

            return true;
        },
        { apiName: 'deletePageBreak' }
    );

    return handled;
};

/**
 * Takes Backspace/Delete beside a page break before EditPlugin, which would unnumber a list item and
 * leave a manual break, or delete a section break outright. Any other key, selection or position is untouched.
 */
export class PageBreakKeyPlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    constructor(private readonly root: HTMLElement) {}

    getName() {
        return 'KvmbPageBreakKeys';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        const editor = this.editor;
        if (!editor || editor.isDisposed() || event.eventType != 'keyDown') return;

        const raw = event.rawEvent;
        if (raw.key != 'Backspace' && raw.key != 'Delete') return;
        if (raw.defaultPrevented || raw.isComposing || raw.shiftKey || raw.altKey || raw.metaKey) return;
        if (!this.root.isContentEditable) return;

        const selection = editor.getDOMSelection();
        if (selection?.type != 'range' || !selection.range.collapsed) return;

        if (deletePageBreak(editor, raw.key == 'Backspace' ? 'backward' : 'forward')) {
            raw.preventDefault();
        }
    }
}
