// A table's title: a centred, bold line directly above the table, marked `data-kvmb-caption` so the
// ribbon can find it again to show or replace its text. The mark is kept as paragraph format, which
// RoosterJS would otherwise drop on the next model-to-DOM write.
import {
    createParagraph,
    createText,
    getFirstSelectedTable,
    mutateBlock,
} from 'roosterjs-content-model-dom';
import type {
    ReadonlyContentModelBlock,
    ContentModelBlockFormat,
    FormatApplier,
    FormatParser,
    IEditor,
} from 'roosterjs-content-model-types';

export const CAPTION_ATTR = 'data-kvmb-caption';

type CaptionFormat = ContentModelBlockFormat & { kvmbCaption?: boolean };

const parser: FormatParser<ContentModelBlockFormat> = (format, element) => {
    if (element.hasAttribute(CAPTION_ATTR)) (format as CaptionFormat).kvmbCaption = true;
};

const applier: FormatApplier<ContentModelBlockFormat> = (format, element) => {
    if ((format as CaptionFormat).kvmbCaption) element.setAttribute(CAPTION_ATTR, '');
};

export const TABLE_TITLE_DOM_TO_MODEL_OPTIONS = { additionalFormatParsers: { block: [parser] } };
export const TABLE_TITLE_MODEL_TO_DOM_OPTIONS = { additionalFormatAppliers: { block: [applier] } };

const isCaption = (block: ReadonlyContentModelBlock | undefined) =>
    block?.blockType == 'Paragraph' && !!(block.format as CaptionFormat).kvmbCaption;

const captionText = (block: ReadonlyContentModelBlock | undefined) =>
    block?.blockType == 'Paragraph'
        ? block.segments.map((segment) => (segment.segmentType == 'Text' ? segment.text : '')).join('')
        : '';

/** The title above the selected table, or ''. */
export const readTableTitle = (editor: IEditor): string => {
    const model = editor.getContentModelCopy('disconnected');
    const [table, path] = getFirstSelectedTable(model);
    const blocks = path?.[0]?.blocks;
    const before = table && blocks ? blocks[blocks.indexOf(table) - 1] : undefined;

    return isCaption(before) ? captionText(before) : '';
};

/** Sets, replaces or (empty text) removes the title above the selected table. */
export const setTableTitle = (editor: IEditor, title: string): void => {
    editor.formatContentModel(
        (model) => {
            const [table, path] = getFirstSelectedTable(model);
            const container = path?.[0];
            if (!table || !container) return false;

            const blocks = mutateBlock(container).blocks;
            const at = blocks.indexOf(table);
            const existing = isCaption(blocks[at - 1]) ? at - 1 : -1;

            if (!title) {
                if (existing < 0) return false;
                blocks.splice(existing, 1);
                return true;
            }

            const caption = createParagraph(false, { textAlign: 'center' });
            (caption.format as CaptionFormat).kvmbCaption = true;
            caption.segments.push(createText(title, { fontWeight: 'bold' }));

            if (existing >= 0) blocks[existing] = caption;
            else blocks.splice(at, 0, caption);

            return true;
        },
        { apiName: 'tableTitle' }
    );
};
