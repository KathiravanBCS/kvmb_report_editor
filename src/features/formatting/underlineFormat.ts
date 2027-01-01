// Underline style + color, Word-style: content-model round-trip and the
// styling helpers the ribbon's split button and its "More Underlines…"
// dialog share.
//
// RoosterJS's content model only ever tracked a boolean `underline` — style
// and color were never part of it. This overrides (not adds to) its
// 'underline' format handler so a segment can carry a specific style/color
// and still fall through to the exact plain `<u>` output the editor produced
// before, for the common "just underlined, no color" case — the one
// existing saved templates rely on.
import type { CSSProperties } from 'react';
import { wrapAllChildNodes } from 'roosterjs-content-model-dom';
import type {
    ContentModelSegmentFormat,
    FormatApplier,
    FormatParser,
    IEditor,
} from 'roosterjs-content-model-types';
import { formatSegmentWithContentModel } from 'roosterjs-content-model-api';

import {
    PREVIEW_HIGHLIGHT_SELECTOR,
    clearPreview,
    highlightRanges,
    parkSelection,
    selectedElements,
    setPreview,
} from '../selection/selectionPreview';

export type UnderlineStyleKey =
    | 'single'
    | 'double'
    | 'thick'
    | 'dotted'
    | 'dashed'
    | 'dashDot'
    | 'dashDotDot'
    | 'wavy';

/** Word's own dropdown order. */
export const UNDERLINE_STYLES: { key: UnderlineStyleKey; label: string; docxValue: string }[] = [
    { key: 'single', label: 'Single underline', docxValue: 'single' },
    { key: 'double', label: 'Double underline', docxValue: 'double' },
    { key: 'thick', label: 'Thick underline', docxValue: 'thick' },
    { key: 'dotted', label: 'Dotted underline', docxValue: 'dotted' },
    { key: 'dashed', label: 'Dashed underline', docxValue: 'dash' },
    { key: 'dashDot', label: 'Dash-dot underline', docxValue: 'dotDash' },
    { key: 'dashDotDot', label: 'Dash-dot-dot underline', docxValue: 'dotDotDash' },
    { key: 'wavy', label: 'Wavy underline', docxValue: 'wave' },
];

const STYLE_BY_KEY = new Map(UNDERLINE_STYLES.map((style) => [style.key, style]));

export const isUnderlineStyleKey = (value: string): value is UnderlineStyleKey =>
    STYLE_BY_KEY.has(value as UnderlineStyleKey);

interface UnderlineExtraFormat {
    /** Absent means "single, no explicit color" — the plain `<u>` a document
     *  had before this feature, or a fresh Ctrl+U with nothing customized. */
    kvmbUnderlineStyle?: UnderlineStyleKey;
    kvmbUnderlineColor?: string;
}

const DATA_STYLE = 'kvmbUnderlineStyle';
const DATA_COLOR = 'kvmbUnderlineColor';

/** CSS `text-decoration-style` has no dash-dot value, so those two are drawn
 *  with a repeating background pattern instead of the native line. */
const BACKGROUND_STYLES = new Set<UnderlineStyleKey>(['dashDot', 'dashDotDot']);

const underlineBackgroundImage = (style: UnderlineStyleKey, color: string): string => {
    const dash = `${color} 0, ${color} 3px, transparent 3px, transparent 6px`;
    const dot = `${color} 6px, ${color} 7px, transparent 7px, transparent 10px`;
    const secondDot = `${color} 10px, ${color} 11px, transparent 11px, transparent 14px`;

    return `repeating-linear-gradient(to right, ${dash}, ${dot}${
        style == 'dashDotDot' ? `, ${secondDot}` : ''
    })`;
};

/** CSS `text-decoration-style` has no "single" or "thick" keyword — both
 *  render as its `solid`, "thick" by pairing it with a greater thickness.
 *  The two background-drawn styles never index into this (see
 *  `BACKGROUND_STYLES`), so their entries are unused placeholders. */
const CSS_DECORATION_STYLE: Record<UnderlineStyleKey, string> = {
    single: 'solid',
    thick: 'solid',
    double: 'double',
    dotted: 'dotted',
    dashed: 'dashed',
    wavy: 'wavy',
    dashDot: 'solid',
    dashDotDot: 'solid',
};

/** Inline style a "styled" underline renders with — used by both the content
 *  model applier and the ribbon's line-sample previews, so a swatch in the
 *  menu looks like what applying it actually draws. */
export const underlineSampleStyle = (
    style: UnderlineStyleKey,
    color = 'currentcolor'
): CSSProperties => {
    if (BACKGROUND_STYLES.has(style)) {
        return {
            textDecorationLine: 'none',
            backgroundImage: underlineBackgroundImage(style, color),
            backgroundRepeat: 'repeat-x',
            backgroundPosition: '0 100%',
            backgroundSize: '100% 2px',
        };
    }

    return {
        textDecorationLine: 'underline',
        textDecorationColor: color,
        textDecorationStyle: CSS_DECORATION_STYLE[style] as CSSProperties['textDecorationStyle'],
        textDecorationThickness: style == 'thick' ? '2px' : undefined,
        // A sample is a line of nothing but spaces, which Chrome's default skip-spaces (start end) leaves bare.
        ...({ textDecorationSkipSpaces: 'none' } as CSSProperties),
    };
};

const applyUnderlineVisual = (element: HTMLElement, style: UnderlineStyleKey, color: string) => {
    const resolvedColor = color || 'currentcolor';

    if (BACKGROUND_STYLES.has(style)) {
        element.style.textDecorationLine = 'none';
        element.style.backgroundImage = underlineBackgroundImage(style, resolvedColor);
        element.style.backgroundRepeat = 'repeat-x';
        element.style.backgroundPosition = '0 100%';
        element.style.backgroundSize = '100% 2px';
        return;
    }

    element.style.textDecorationLine = 'underline';
    element.style.textDecorationColor = resolvedColor;
    element.style.textDecorationStyle = CSS_DECORATION_STYLE[style];
    if (style == 'thick') element.style.textDecorationThickness = '2px';
};

/** Maps the handful of CSS `text-decoration-style` keywords Word-pasted HTML
 *  can carry (see importFromWord's `declarationsFor`) back to our style key.
 *  Anything else — including no info at all — reads as plain Single, which
 *  is what a document saved before this feature always meant. */
const styleFromCssKeyword = (cssStyle: string): UnderlineStyleKey => {
    switch (cssStyle) {
        case 'double':
        case 'dotted':
        case 'dashed':
        case 'wavy':
            return cssStyle;
        default:
            return 'single';
    }
};

/** What the `text-decoration` shorthand leaves in the colour longhand when it names no colour. */
const NO_COLOR = /^(initial|inherit|unset|currentcolor)$/i;

const underlineFormatParser: FormatParser<ContentModelSegmentFormat> = (format, element, _context, defaultStyle) => {
    const datasetStyle = element.dataset[DATA_STYLE];
    // defaultStyle carries the tag's own decoration: a <u> underlines with no inline style at all.
    const textDecoration = element.style.textDecoration || defaultStyle.textDecoration;

    if (!(textDecoration && textDecoration.indexOf('underline') >= 0) && !datasetStyle) {
        if (element.tagName == 'A' && textDecoration == 'none') format.underline = false;
        return;
    }

    format.underline = true;

    const style =
        datasetStyle && isUnderlineStyleKey(datasetStyle)
            ? datasetStyle
            : styleFromCssKeyword(element.style.textDecorationStyle);
    const declared = element.dataset[DATA_COLOR] || element.style.textDecorationColor || '';
    const color = NO_COLOR.test(declared) ? '' : declared;

    if (style != 'single' || color) {
        (format as ContentModelSegmentFormat & UnderlineExtraFormat).kvmbUnderlineStyle = style;
        if (color) (format as ContentModelSegmentFormat & UnderlineExtraFormat).kvmbUnderlineColor = color;
    }
};

const underlineFormatApplier: FormatApplier<ContentModelSegmentFormat> = (format, element, context) => {
    if (typeof format.underline === 'undefined') return;

    const blockUnderline = context.implicitFormat.underline;
    const { kvmbUnderlineStyle: style, kvmbUnderlineColor: color } =
        format as ContentModelSegmentFormat & UnderlineExtraFormat;

    if (!format.underline) {
        if (!!blockUnderline != !!format.underline) element.style.textDecoration = 'none';
        return;
    }

    if (!style && !color) {
        // Plain underline, nothing customized — the exact output the editor
        // has always produced, so existing documents render unchanged.
        if (!!blockUnderline != !!format.underline) wrapAllChildNodes(element, 'u');
        return;
    }

    applyUnderlineVisual(element, style ?? 'single', color ?? '');
    element.dataset[DATA_STYLE] = style ?? 'single';
    if (color) element.dataset[DATA_COLOR] = color;
};

export const UNDERLINE_DOM_TO_MODEL_OPTIONS = {
    formatParserOverride: { underline: underlineFormatParser },
};

export const UNDERLINE_MODEL_TO_DOM_OPTIONS = {
    formatApplierOverride: { underline: underlineFormatApplier },
};

/** The style/color a fresh Ctrl+U or a click on the "U" icon (not the arrow)
 *  applies — Word's own "remembers the last one you picked" behavior. Session
 *  memory only, same as Word forgets it too once the document is closed. */
let lastUnderline: { style: UnderlineStyleKey; color: string } = { style: 'single', color: '' };

export const getLastUnderline = () => lastUnderline;

export const setLastUnderline = (style: UnderlineStyleKey, color: string) => {
    lastUnderline = { style, color };
};

const patchUnderline = (
    editor: IEditor,
    apiName: string,
    patch: (format: ContentModelSegmentFormat & UnderlineExtraFormat) => void
) => {
    editor.focus();
    formatSegmentWithContentModel(
        editor,
        apiName,
        (format, _isTurningOn, segment) => {
            patch(format as ContentModelSegmentFormat & UnderlineExtraFormat);
            if (segment?.link) patch(segment.link.format as ContentModelSegmentFormat & UnderlineExtraFormat);
        },
        undefined,
        true
    );
};

/** Applies a specific style (and, unless cleared, a color) to the selection —
 *  what choosing a menu item does. */
export const applyUnderlineStyle = (editor: IEditor, style: UnderlineStyleKey, color: string) => {
    setLastUnderline(style, color);
    patchUnderline(editor, 'setUnderlineStyle', (format) => {
        format.underline = true;
        if (style == 'single' && !color) {
            delete format.kvmbUnderlineStyle;
            delete format.kvmbUnderlineColor;
        } else {
            format.kvmbUnderlineStyle = style;
            if (color) format.kvmbUnderlineColor = color;
            else delete format.kvmbUnderlineColor;
        }
    });
};

/** "Underline Color" picking a color without changing the current style. */
export const applyUnderlineColor = (editor: IEditor, color: string, currentStyle: UnderlineStyleKey) => {
    applyUnderlineStyle(editor, currentStyle, color);
};

const underlinesItself = (element: HTMLElement) => {
    const style = getComputedStyle(element);
    return style.textDecorationLine.includes('underline') || element.style.backgroundSize == '100% 2px';
};

/**
 * Word's live preview for Underline Color: the selection as applyUnderlineColor would leave it, every
 * part of it underlined in `currentStyle`, in `color`.
 *
 * Chrome paints any underline inside highlighted text in the text's colour, so the selection is
 * parked for the preview and its grey redrawn without a highlight over underlined text: those
 * elements get their own line recoloured and the grey as an inset shadow; the rest of the text, not
 * yet underlined, gets a custom highlight carrying both the grey and the new line.
 */
export const previewUnderlineColor = (
    editor: IEditor,
    color: string | null,
    currentStyle: UnderlineStyleKey
): void => {
    if (!color) {
        clearPreview(editor);
        return;
    }

    const range = parkSelection(editor);
    if (!range) return;

    const background = BACKGROUND_STYLES.has(currentStyle);
    // A highlight cannot draw the dash-dot pattern; dashed is the nearest native line.
    const lineStyle = background ? 'dashed' : CSS_DECORATION_STYLE[currentStyle];
    const thickness = currentStyle == 'thick' ? '2px' : 'from-font';
    const grey = 'var(--kvmb-ae-selection, rgb(0 0 0 / 20%))';
    const { selectors, outside } = selectedElements(editor, range, underlinesItself);

    highlightRanges(outside);
    setPreview(
        editor,
        `background-color: ${grey}; text-decoration: underline ${lineStyle} ${thickness} ${color}; text-underline-offset: auto;`,
        [PREVIEW_HIGHLIGHT_SELECTOR],
        `box-shadow: inset 0 0 0 100vmax ${grey} !important; ` +
            (background
                ? `background-image: ${underlineBackgroundImage(currentStyle, color)} !important;`
                : `text-decoration-color: ${color} !important; text-decoration-style: ${lineStyle} !important;`),
        selectors
    );
};

export const removeUnderline = (editor: IEditor) => {
    patchUnderline(editor, 'removeUnderline', (format) => {
        format.underline = false;
        delete format.kvmbUnderlineStyle;
        delete format.kvmbUnderlineColor;
    });
};

/** The "U" icon's own click, and Ctrl+U: toggle off if any underline is
 *  already applied, otherwise turn on with the last style/color used. */
export const toggleUnderlineLastStyle = (editor: IEditor) => {
    editor.focus();
    formatSegmentWithContentModel(
        editor,
        'toggleUnderline',
        (format, isTurningOn) => {
            const extFormat = format as ContentModelSegmentFormat & UnderlineExtraFormat;
            extFormat.underline = isTurningOn;
            if (isTurningOn) {
                const { style, color } = getLastUnderline();
                if (style == 'single' && !color) {
                    delete extFormat.kvmbUnderlineStyle;
                    delete extFormat.kvmbUnderlineColor;
                } else {
                    extFormat.kvmbUnderlineStyle = style;
                    if (color) extFormat.kvmbUnderlineColor = color;
                }
            } else {
                delete extFormat.kvmbUnderlineStyle;
                delete extFormat.kvmbUnderlineColor;
            }
        },
        (format) => !!format.underline
    );
};

/** Reads the style/color at the current selection from the live DOM, for the
 *  ribbon's active-state highlighting — simpler and just as accurate as
 *  walking the content model for a value that is, after all, rendered as
 *  real CSS on a real element right at the caret. */
export const readUnderlineAtSelection = (
    editor: IEditor
): { style: UnderlineStyleKey; color: string; active: boolean } => {
    const selection = editor.getDOMSelection();
    const range = selection?.type == 'range' ? selection.range : null;
    const node = range?.startContainer ?? null;
    const element = node instanceof HTMLElement ? node : node?.parentElement ?? null;
    const underlineHost = element?.closest<HTMLElement>(
        'u, [style*="underline" i], [data-kvmb-underline-style]'
    );

    if (!underlineHost) return { style: 'single', color: '', active: false };

    const datasetStyle = underlineHost.dataset[DATA_STYLE];
    const style =
        datasetStyle && isUnderlineStyleKey(datasetStyle)
            ? datasetStyle
            : styleFromCssKeyword(underlineHost.style.textDecorationStyle);
    const color = underlineHost.dataset[DATA_COLOR] || underlineHost.style.textDecorationColor || '';

    return { style, color, active: true };
};
