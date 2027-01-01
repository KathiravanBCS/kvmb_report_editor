/*
 * Word's paragraph geometry on the converted blocks — line heights, contextual spacing and widow
 * control — read from the package (paragraphFormat.ts), since docx-preview loses or approximates it.
 */
import { JUSTIFY_SHRINK_VAR, KEEP_ATTR, KEEP_NO_WIDOW, WORD_LINE_VAR } from '../pagination/keepFormat';
import { PT_TO_PX, RENDERED_BLOCKS, align, cssLengthPx, keyOf, renderedText, textOf } from './paragraphAlignment';
import type { ParagraphFormatResolver, WordParagraphFormat } from './paragraphFormat';
import { withoutAnchors } from './wordReferences';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export interface AlignedParagraph {
    /** The `w:p` in the package. */
    source: Element;
    /** The block rendered for it. */
    element: HTMLElement;
}

/* What content with no font of its own inherits in the editor; see styles/report-editor.css. */
const EDITOR_FONT_FAMILY = 'Calibri, Arial, Helvetica, sans-serif';
const EDITOR_FONT_SIZE_PX = 11 * PT_TO_PX;

const PROBE_SIZE_PX = 1000;
const singleLineRatios = new Map<string, number>();
const spaceRatios = new Map<string, number>();

/**
 * Word's single line as a multiple of the font size. Chrome's `normal` is the same sum of ascent,
 * descent and gap but rounded to whole pixels, so it is read at a size where rounding vanishes.
 */
const singleLineRatio = (family: string): number => {
    const cached = singleLineRatios.get(family);
    if (cached) return cached;

    const probe = document.createElement('div');
    probe.style.cssText =
        `position:absolute;left:-100000px;top:0;white-space:nowrap;` +
        `line-height:normal;font-size:${PROBE_SIZE_PX}px`;
    probe.style.fontFamily = family;
    probe.textContent = 'Hxg';
    document.body.appendChild(probe);

    const ratio = probe.getBoundingClientRect().height / PROBE_SIZE_PX || 1.15;
    probe.remove();

    singleLineRatios.set(family, ratio);
    return ratio;
};

/** A space's width as a multiple of the font size, read the same way. */
const spaceRatio = (family: string): number => {
    const cached = spaceRatios.get(family);
    if (cached) return cached;

    const width = (text: string) => {
        const probe = document.createElement('span');
        probe.style.cssText = `position:absolute;left:-100000px;top:0;white-space:pre;font-size:${PROBE_SIZE_PX}px`;
        probe.style.fontFamily = family;
        probe.textContent = text;
        document.body.appendChild(probe);
        const measured = probe.getBoundingClientRect().width;
        probe.remove();
        return measured;
    };

    const ratio = (width('a a') - width('aa')) / PROBE_SIZE_PX || 0.25;
    spaceRatios.set(family, ratio);
    return ratio;
};

/**
 * Share of a space Word closes up in a justified line to take one more word. Word weighs shrinking
 * against stretching per line; 0.2 matched its breaks best across the templates (harness/import-parity).
 */
const JUSTIFY_SHRINK = 0.2;

/** Word's line height for text in this font, under the paragraph's spacing rule. */
const lineHeightPx = (format: WordParagraphFormat, family: string, sizePx: number): number => {
    const single = singleLineRatio(family) * sizePx;
    const line = format.line;

    if (line == null) return single;
    if (format.lineRule == 'exact') return (line / 20) * PT_TO_PX;
    if (format.lineRule == 'atLeast') return Math.max((line / 20) * PT_TO_PX, single);

    return (single * line) / 240;
};

const inlineValue = (el: HTMLElement | null, prop: 'fontFamily' | 'fontSize'): string | null => {
    for (let node = el; node; node = node.parentElement) {
        const value = node.style?.[prop];
        if (value) return value;
    }

    return null;
};

const familyOf = (el: HTMLElement): string => inlineValue(el, 'fontFamily') ?? EDITOR_FONT_FAMILY;

const sizePxOf = (el: HTMLElement): number => {
    const value = inlineValue(el, 'fontSize');
    return (value && cssLengthPx(value, EDITOR_FONT_SIZE_PX)) || EDITOR_FONT_SIZE_PX;
};

const cssFamily = (name: string) => (/^[\w-]+$/.test(name) ? name : `"${name.replace(/"/g, '')}"`);

const sameFamily = (a: string, b: string) => {
    const first = (value: string) => value.split(',')[0].replace(/["']/g, '').trim().toLowerCase();
    return first(a) == first(b);
};

/** A run with no characters of its own — line breaks, or a footnote/comment sentinel (wordReferences.ts). */
const drawsNoText = (el: HTMLElement) => {
    if (el.querySelector('img')) return false;

    const text = el.textContent ?? '';
    return withoutAnchors(text) == '' && (text != '' || !!el.querySelector('br'));
};

const hasOwnText = (el: HTMLElement) =>
    Array.from(el.childNodes).some(
        (node) => node.nodeType == Node.TEXT_NODE && withoutAnchors(node.textContent ?? '').trim() != ''
    );

const points = (px: number) => `${Math.round(px * (72 / 96) * 100) / 100}pt`;
const pixels = (px: number) => `${Math.round(px * 1000) / 1000}px`;

/** Direct children that took the block's font keep it when the block takes another. */
const pinInheritedFont = (element: HTMLElement, family: string, sizePx: number) => {
    for (const node of Array.from(element.childNodes)) {
        if (node.nodeType == Node.TEXT_NODE) {
            if (!node.textContent) continue;

            const run = element.ownerDocument.createElement('span');
            run.style.fontFamily = family;
            run.style.fontSize = points(sizePx);
            node.replaceWith(run);
            run.appendChild(node);
            continue;
        }

        if (node.nodeType != Node.ELEMENT_NODE) continue;

        const child = node as HTMLElement;
        if (child.tagName == 'BR' || child.tagName == 'IMG') continue;

        if (!child.style.fontFamily) child.style.fontFamily = family;
        if (!child.style.fontSize) child.style.fontSize = points(sizePx);
    }
};

/**
 * The font for the block's own line box (CSS's strut, on every line). Word sizes a line by its text and
 * counts the paragraph mark only on an empty line, so: the smallest-lined run, or else the mark.
 */
const strutFont = (element: HTMLElement, format: WordParagraphFormat): { family: string; sizePx: number } => {
    const runs = [element, ...Array.from(element.querySelectorAll<HTMLElement>('*'))].filter(
        (el) => !['BR', 'IMG', 'SUP', 'SUB'].includes(el.tagName) && hasOwnText(el)
    );

    if (!runs.length) {
        return {
            family: format.mark.family ? cssFamily(format.mark.family) : familyOf(element),
            sizePx: format.mark.sizePt != null ? format.mark.sizePt * PT_TO_PX : sizePxOf(element),
        };
    }

    return runs
        .map((run) => ({ family: familyOf(run), sizePx: sizePxOf(run) }))
        .reduce((best, run) =>
            lineHeightPx(format, run.family, run.sizePx) < lineHeightPx(format, best.family, best.sizePx)
                ? run
                : best
        );
};

/** Every run gets Word's line height for its font; the block's strut never adds to it. */
const applyLineMetrics = (element: HTMLElement, format: WordParagraphFormat) => {
    const ownFamily = familyOf(element);
    const ownSize = sizePxOf(element);
    const { family: strutFamily, sizePx: strutSize } = strutFont(element, format);

    if (!sameFamily(strutFamily, ownFamily) || Math.abs(strutSize - ownSize) > 0.01) {
        pinInheritedFont(element, ownFamily, ownSize);
        element.style.fontFamily = strutFamily;
        element.style.fontSize = points(strutSize);
    }

    element.style.lineHeight = pixels(lineHeightPx(format, strutFamily, strutSize));
    element.style.setProperty(
        WORD_LINE_VAR,
        `${format.line ?? 240} ${format.line == null ? 'auto' : format.lineRule} ${element.style.lineHeight}`
    );

    // A line of pictures alone is exactly as tall as the tallest, as in Word.
    if (!withoutAnchors(element.textContent ?? '').trim()) {
        for (const picture of Array.from(element.querySelectorAll<HTMLElement>('img'))) {
            picture.style.verticalAlign = 'bottom';
        }
    }

    if (element.style.textAlign == 'justify') {
        const shrink = JUSTIFY_SHRINK * spaceRatio(strutFamily) * strutSize;
        element.style.setProperty(JUSTIFY_SHRINK_VAR, pixels(-shrink));
    }

    for (const inline of Array.from(element.querySelectorAll<HTMLElement>('*'))) {
        if (inline.tagName == 'BR' || inline.tagName == 'IMG') continue;

        // Raised runs and runs without text never size a line in Word.
        if (inline.tagName == 'SUP' || inline.tagName == 'SUB' || drawsNoText(inline)) {
            inline.style.lineHeight = '0px';
            continue;
        }

        inline.style.lineHeight = pixels(lineHeightPx(format, familyOf(inline), sizePxOf(inline)));
    }
};

const addKeepToken = (element: HTMLElement, token: string) => {
    const tokens = (element.getAttribute(KEEP_ATTR) ?? '').split(/\s+/).filter(Boolean);
    if (!tokens.includes(token)) element.setAttribute(KEEP_ATTR, [...tokens, token].join(' '));
};

/** Markup that can sit between two paragraphs without separating them. */
const TRANSPARENT = new Set([
    'bookmarkStart',
    'bookmarkEnd',
    'commentRangeStart',
    'commentRangeEnd',
    'permStart',
    'permEnd',
    'proofErr',
]);

/** The paragraph directly after `paragraph` in the same flow, if one is. */
const nextInFlow = (paragraph: Element): Element | null => {
    for (let node = paragraph.nextElementSibling; node; node = node.nextElementSibling) {
        if (node.namespaceURI != W_NS) continue;
        if (node.localName == 'p') return node;
        if (!TRANSPARENT.has(node.localName)) return null;
    }

    return null;
};

export const applyParagraphGeometry = (
    paragraphs: AlignedParagraph[],
    resolve: ParagraphFormatResolver
) => {
    const formats = new Map<Element, WordParagraphFormat>();
    const elements = new Map<Element, HTMLElement>();

    for (const { source, element } of paragraphs) {
        const format = resolve(source);
        formats.set(source, format);
        elements.set(source, element);

        applyLineMetrics(element, format);

        if (!format.widowControl) addKeepToken(element, KEEP_NO_WIDOW);
    }

    // Between same-style paragraphs, contextual spacing on the first drops the whole gap;
    // on the second, only its space before. Word, like CSS, keeps the larger of what remains.
    for (const { source, element } of paragraphs) {
        const next = nextInFlow(source);
        const nextElement = next && elements.get(next);
        if (!next || !nextElement) continue;

        const format = formats.get(source)!;
        const following = formats.get(next)!;
        if (format.styleId != following.styleId) continue;

        if (format.contextualSpacing) {
            element.style.marginBottom = '0px';
            nextElement.style.marginTop = '0px';
        } else if (following.contextualSpacing) {
            nextElement.style.marginTop = '0px';
        }
    }
};

/** The same geometry for a header, footer or text box whose paragraphs `html` was rendered from. */
export const applyPartParagraphGeometry = (
    html: string,
    paragraphs: Element[],
    resolve: ParagraphFormatResolver
): string => {
    if (!html || !paragraphs.length) return html;

    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    const rendered = Array.from(doc.body.querySelectorAll<HTMLElement>(RENDERED_BLOCKS));
    const source = paragraphs.map((node) => ({ node, key: keyOf(textOf(node)) }));
    const keys = rendered.map((el) => keyOf(renderedText(el)));

    applyParagraphGeometry(
        align(source, keys).map(([from, to]) => ({ source: source[from].node, element: rendered[to] })),
        resolve
    );

    return doc.body.innerHTML;
};
