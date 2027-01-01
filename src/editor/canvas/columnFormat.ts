/* A header/footer line split into left, centre and right parts, as Word's three-column header is: one paragraph, no table. */
import {
    createSelectionMarker,
    getSelectedSegmentsAndParagraphs,
    mutateBlock,
    mutateSegment,
} from 'roosterjs-content-model-dom';
import type {
    ContentModelSegmentFormat,
    FormatApplier,
    FormatParser,
    EditorPlugin,
    IEditor,
    PluginEvent,
} from 'roosterjs-content-model-types';

export const COLUMN_ATTR = 'data-kvmb-col';

export type ColumnPosition = 'left' | 'center' | 'right';

interface ColumnFormat {
    kvmbColumn?: ColumnPosition;
}

const isColumn = (value: string | null): value is ColumnPosition =>
    value == 'left' || value == 'center' || value == 'right';

const columnParser: FormatParser<ContentModelSegmentFormat> = (format, element) => {
    const value = element.getAttribute(COLUMN_ATTR);
    if (isColumn(value)) (format as ContentModelSegmentFormat & ColumnFormat).kvmbColumn = value;
};

const columnApplier: FormatApplier<ContentModelSegmentFormat> = (format, element) => {
    const { kvmbColumn } = format as ContentModelSegmentFormat & ColumnFormat;
    if (kvmbColumn) element.setAttribute(COLUMN_ATTR, kvmbColumn);
};

export const COLUMN_DOM_TO_MODEL_OPTIONS = {
    additionalFormatParsers: { segment: [columnParser] },
};

export const COLUMN_MODEL_TO_DOM_OPTIONS = {
    additionalFormatAppliers: { elementBasedSegment: [columnApplier], segment: [columnApplier] },
};

/** Stylesheet text for the three parts: a grid, so a part left empty keeps the others where they are. */
export const COLUMN_CSS =
    ':is(div,p):has(>[data-kvmb-col]){display:grid;grid-template-columns:repeat(3,minmax(0,1fr))}' +
    '[data-kvmb-col]{min-width:0}' +
    '[data-kvmb-col="left"]{grid-column:1;text-align:left}' +
    '[data-kvmb-col="center"]{grid-column:2;text-align:center}' +
    '[data-kvmb-col="right"]{grid-column:3;text-align:right}';

export const COLUMN_PLACEHOLDER = '[Type here]';

/** Selects an untouched "[Type here]" part whole, as Word does, so the first keystroke replaces it. */
export const selectColumnPlaceholder = (editor: IEditor, part: Element | null | undefined): boolean => {
    if (!part?.hasAttribute(COLUMN_ATTR) || part.textContent != COLUMN_PLACEHOLDER) return false;

    const range = part.ownerDocument.createRange();
    const text = part.firstChild;
    if (text?.nodeType != Node.TEXT_NODE) return false;

    range.setStart(text, 0);
    range.setEnd(text, text.textContent?.length ?? 0);
    editor.setDOMSelection({ type: 'range', range, isReverted: false });

    return true;
};

/** Keeps a part that holds nothing in the document, so its column still exists to type into. */
const EMPTY_PART = '​';

/**
 * Typing over, or deleting, a selected "[Type here]" would delete its whole span and the part
 * with it. This puts the keystroke in the span instead: the first character, or nothing.
 */
export class ColumnPlaceholderPlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    getName() {
        return 'KvmbColumnPlaceholder';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        if (event.eventType != 'keyDown' || !this.editor) return;

        const { key, ctrlKey, metaKey, altKey } = event.rawEvent;
        const erase = key == 'Backspace' || key == 'Delete';
        if (ctrlKey || metaKey || altKey || (!erase && key.length != 1)) return;

        const range = this.editor.getDocument().getSelection()?.getRangeAt(0);
        const part = range?.startContainer.parentElement?.closest('[data-kvmb-col]');
        if (!range || range.collapsed || !part || part.textContent != COLUMN_PLACEHOLDER) return;

        let handled = false;

        this.editor.formatContentModel(
            (model) => {
                const hits = getSelectedSegmentsAndParagraphs(model, false);
                if (hits.length != 1) return false;

                const [segment, paragraph] = hits[0];
                if (segment.segmentType != 'Text' || segment.text != COLUMN_PLACEHOLDER || !paragraph) {
                    return false;
                }

                const at = paragraph.segments.indexOf(segment);
                const marker = createSelectionMarker(segment.format);

                mutateSegment(paragraph, segment, (text) => {
                    text.text = erase ? EMPTY_PART : key;
                    text.isSelected = false;
                });
                mutateBlock(paragraph).segments.splice(at + 1, 0, marker);
                handled = true;

                return true;
            },
            { apiName: 'columnPlaceholder' }
        );

        if (handled) event.rawEvent.preventDefault();
    }
}
