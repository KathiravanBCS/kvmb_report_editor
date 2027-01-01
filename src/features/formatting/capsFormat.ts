/* Word's All Caps / Small Caps font effects. The text stays as typed; only the display is capitalised. */
import type { ContentModelSegmentFormat, FormatApplier, FormatParser } from 'roosterjs-content-model-types';

export type CapsStyle = 'caps' | 'small' | 'none';

interface CapsFormat {
    kvmbCaps?: CapsStyle;
}

const NONE = /^(none|normal)$/i;

const capsParser: FormatParser<ContentModelSegmentFormat> = (format, element) => {
    const caps = format as ContentModelSegmentFormat & CapsFormat;
    const transform = element.style.textTransform;
    const variant = element.style.fontVariantCaps || element.style.fontVariant;

    if (transform == 'uppercase') caps.kvmbCaps = 'caps';
    else if (/small-caps/.test(variant)) caps.kvmbCaps = 'small';
    else if (caps.kvmbCaps && (NONE.test(transform) || NONE.test(variant))) caps.kvmbCaps = 'none';
};

const capsApplier: FormatApplier<ContentModelSegmentFormat> = (format, element) => {
    const { kvmbCaps } = format as ContentModelSegmentFormat & CapsFormat;

    if (kvmbCaps == 'caps') element.style.textTransform = 'uppercase';
    else if (kvmbCaps == 'small') element.style.fontVariantCaps = 'small-caps';
    else if (kvmbCaps == 'none') {
        element.style.textTransform = 'none';
        element.style.fontVariantCaps = 'normal';
    }
};

// Every category a run's inline style can be read from or written to: the span, the paragraph
// or heading, and a table cell.
const CATEGORIES = ['segment', 'segmentOnBlock', 'segmentOnTableCell', 'styleBasedSegment'] as const;

export const CAPS_DOM_TO_MODEL_OPTIONS = {
    additionalFormatParsers: Object.fromEntries(CATEGORIES.map((name) => [name, [capsParser]])),
};

export const CAPS_MODEL_TO_DOM_OPTIONS = {
    additionalFormatAppliers: Object.fromEntries(CATEGORIES.map((name) => [name, [capsApplier]])),
};
