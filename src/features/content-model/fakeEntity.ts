/*
 * Stops RoosterJS wrapping every readonly inline span in delimiters it deletes
 * again a moment later.
 *
 * A `contenteditable="false"` element that carries no `_Entity` class parses as
 * a "fake entity": readonly, but not something RoosterJS owns. This document has
 * several — the comment range markers, for one — and on the way back out
 * `handleEntitySegment` gives every readonly entity a zero-width delimiter span
 * either side, fake or not. `EntityPlugin` then answers the very next
 * `contentChanged` by scanning for delimiters whose neighbour is not an entity
 * and removing them, which is all of these, because a fake entity is written
 * without the class the scan looks for.
 *
 * So the pair is created and destroyed on every edit, for ever. It never
 * reaches the screen, but the removals are real DOM mutations, and RoosterJS's
 * own cache observer cannot account for them: each round drops the content model
 * cache, and the next structural edit re-parses the document and rewrites every
 * block of it.
 *
 * Not creating them changes nothing a user can see — the delimiters were gone
 * before the frame was painted either way — and it keeps the caret out of a span
 * that is about to be removed from under it.
 */
import { createModelToDomContext, generateEntityClassNames } from 'roosterjs-content-model-dom';

import type { EntityInfoFormat, FormatApplier, IdFormat, ModelToDomOption } from 'roosterjs-content-model-types';

const DEFAULT_HANDLERS = createModelToDomContext().modelHandlers;

// RoosterJS's own applier, minus the writes that change nothing. It runs on every block entity on every
// edit, and with layout dirty Chrome lays the document out again for each contenteditable write (~20 ms).
const entityFormatApplier: FormatApplier<EntityInfoFormat & IdFormat> = (format, element) => {
    if (!format.isFakeEntity) {
        const className = generateEntityClassNames(format);
        if (element.className != className) element.className = className;
    }

    if (format.isReadonly) {
        if (element.getAttribute('contenteditable') != 'false') element.contentEditable = 'false';
    } else if (element.hasAttribute('contenteditable')) {
        element.removeAttribute('contenteditable');
    }
};

export const FAKE_ENTITY_MODEL_TO_DOM_OPTIONS: ModelToDomOption = {
    formatApplierOverride: { entity: entityFormatApplier },
    modelHandlerOverride: {
        entitySegment: (doc, parent, entity, context, newSegments) => {
            const format = entity.entityFormat;

            if (!format.isFakeEntity || !format.isReadonly) {
                DEFAULT_HANDLERS.entitySegment(doc, parent, entity, context, newSegments);
                return;
            }

            const previous = context.addDelimiterForEntity;
            context.addDelimiterForEntity = false;

            try {
                DEFAULT_HANDLERS.entitySegment(doc, parent, entity, context, newSegments);
            } finally {
                context.addDelimiterForEntity = previous;
            }
        },
    },
};
