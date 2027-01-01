/* Word keep rules and justification spacing, stored as block metadata and read by the pagination engine and stylesheet. */
import type {
    ContentModelBlockFormat,
    FormatApplier,
    FormatParser,
} from 'roosterjs-content-model-types';

export const KEEP_ATTR = 'data-kvmb-keep';

export const KEEP_NEXT = 'next';
export const KEEP_LINES = 'lines';
/** Word's widow/orphan control is off: the paragraph may leave a single line on either page. */
export const KEEP_NO_WIDOW = 'nowidow';

/** How far Word closes up a justified line's spaces; styles/report-editor.css applies it as word-spacing while justified. */
export const JUSTIFY_SHRINK_VAR = '--kvmb-justify-shrink';

/**
 * An imported paragraph's own Word line rule and the line-height it was laid out by, as
 * "<line> <rule> <px>". The Word export writes the rule back while the line-height is unchanged.
 */
export const WORD_LINE_VAR = '--kvmb-word-line';

interface KeepFormat {
    kvmbKeep?: string;
    kvmbJustifyShrink?: string;
    kvmbWordLine?: string;
}

const keepFormatParser: FormatParser<ContentModelBlockFormat> = (format, element) => {
    const keep = format as ContentModelBlockFormat & KeepFormat;
    const value = element.getAttribute(KEEP_ATTR);
    const shrink = element.style.getPropertyValue(JUSTIFY_SHRINK_VAR).trim();
    const wordLine = element.style.getPropertyValue(WORD_LINE_VAR).trim();

    if (value) keep.kvmbKeep = value;
    if (shrink) keep.kvmbJustifyShrink = shrink;
    if (wordLine) keep.kvmbWordLine = wordLine;
};

const keepFormatApplier: FormatApplier<ContentModelBlockFormat> = (format, element) => {
    const keep = format as ContentModelBlockFormat & KeepFormat;

    if (keep.kvmbKeep) element.setAttribute(KEEP_ATTR, keep.kvmbKeep);
    if (keep.kvmbJustifyShrink) element.style.setProperty(JUSTIFY_SHRINK_VAR, keep.kvmbJustifyShrink);
    if (keep.kvmbWordLine) element.style.setProperty(WORD_LINE_VAR, keep.kvmbWordLine);
};

export const KEEP_DOM_TO_MODEL_OPTIONS = {
    additionalFormatParsers: {
        block: [keepFormatParser],
    },
};

export const KEEP_MODEL_TO_DOM_OPTIONS = {
    additionalFormatAppliers: {
        block: [keepFormatApplier],
    },
};
