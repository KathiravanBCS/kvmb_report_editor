/*
 * Leaves a table alone when nothing in it changed.
 *
 * RoosterJS reuses a cached element for a paragraph, but not for a table: even
 * with the table's own element in hand, `handleTable` empties it, builds a
 * fresh <tbody>, and re-appends every row and cell before descending into them.
 * So one keystroke anywhere in the document re-parents every row of every table
 * in it. On a 40-page report that was most of the DOM churn left after the
 * content-model cache was fixed — and pagination, which marks the ancestors of
 * every mutation dirty, then re-measured every one of those tables.
 *
 * A table whose model still carries a cached element for itself, every row,
 * every cell and every block inside them is a table nothing has mutated:
 * `mutateBlock` drops the cached element of whatever it touches, and it drops
 * the table's rows with it. Rebuilding such a table produces the DOM that is
 * already there, so this hands the existing element back instead.
 *
 * The conditions mirror the ones RoosterJS applies one level down, in
 * `handleParagraph`: a paragraph holding the selection, or a General segment,
 * is rewritten rather than reused, so a table containing one does not qualify
 * either and falls through to the default handler.
 *
 * Reusing the element also keeps what pagination put inside the table — the
 * section a row break splits, the repeated header rows — which the rebuild
 * would have deleted for not being in the model and the next layout pass would
 * have had to put back.
 */
import { createModelToDomContext, reuseCachedElement } from 'roosterjs-content-model-dom';

import type {
    ContentModelTable,
    ModelToDomOption,
    ReadonlyContentModelBlock,
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelTable,
} from 'roosterjs-content-model-types';

const DEFAULT_HANDLERS = createModelToDomContext().modelHandlers;

/** True when every block in the group is reusable, recursively. */
const groupIsClean = (group: ReadonlyContentModelBlockGroup): boolean =>
    group.blocks.every(blockIsClean);

const blockIsClean = (block: ReadonlyContentModelBlock): boolean => {
    switch (block.blockType) {
        case 'Paragraph':
            return (
                !!block.cachedElement &&
                block.segments.every(
                    (segment) => segment.segmentType != 'General' && !segment.isSelected
                )
            );

        case 'Divider':
            return !!block.cachedElement;

        case 'Table':
            return tableIsClean(block);

        case 'BlockGroup':
            // A FormatContainer or ListItem caches its own wrapper; a General
            // block never reports one, so it falls through as dirty.
            return (
                (block.blockGroupType == 'FormatContainer' ||
                    block.blockGroupType == 'ListItem') &&
                groupIsClean(block)
            );

        // An Entity's wrapper is its own element and handleEntity reuses it,
        // but the delimiters around it are decided outside the model, so an
        // entity is never assumed clean.
        default:
            return false;
    }
};

const tableIsClean = (table: ReadonlyContentModelTable): boolean =>
    !!table.cachedElement &&
    table.rows.every(
        (row) =>
            !!row.cachedElement &&
            row.cells.every((cell) => {
                if (cell.isSelected) return false;

                // A cell covered by a rowspan or colspan has no element of its
                // own — `handleTable` skips it — so it never carries a cached
                // one, and demanding one would exclude every merged table in
                // the document.
                if (cell.spanAbove || cell.spanLeft) return true;

                return !!cell.cachedElement && groupIsClean(cell);
            })
    );

export const TABLE_REUSE_MODEL_TO_DOM_OPTIONS: ModelToDomOption = {
    modelHandlerOverride: {
        table: (doc, parent, table, context, refNode) => {
            const cached = context.allowCacheElement ? table.cachedElement : undefined;

            if (!cached || !tableIsClean(table)) {
                return DEFAULT_HANDLERS.table(doc, parent, table, context, refNode);
            }

            const next = reuseCachedElement(parent, cached, refNode, context.rewriteFromModel);
            context.onNodeCreated?.(table as ContentModelTable, cached);

            return next;
        },
    },
};
