/*
 * Paragraph geometry, kept as Word stated it.
 *
 * Word states almost nothing about a paragraph on the paragraph. In the sample
 * this module was built against, not one of 387 `<p>` elements carried an inline
 * font-size, and 39 carried a class and no style attribute at all. Everything —
 * typeface, size, margins, hanging indent, line height — comes from the class
 * rules in the clipboard's own `<style>` block:
 *
 *   p.MsoNormal, li.MsoNormal, div.MsoNormal
 *       {margin-bottom:.15pt; margin-left:7.6pt; text-indent:-.5pt;
 *        line-height:109%; font-size:11.0pt; font-family:"Century",serif;}
 *
 * RoosterJS does inline those rules before the model is built, so the values do
 * arrive on the element. What then happens is that its Word-specific parsers
 * rewrite them:
 *
 *   removeNegativeTextIndentParser  deletes *every* negative text-indent, which
 *                                   is every hanging indent in the document
 *   adjustPercentileLineHeight      rewrites `109%` as the unitless `1.308`,
 *                                   because it multiplies by the browser's 1.2
 *                                   default — a line 30% looser than the source
 *   adjustWordListMarginParser      subtracts 40px from a list paragraph's
 *                                   margin-left, to undo a <ul> padding that a
 *                                   paginated page never applied
 *
 * Each is reasonable for a plain contenteditable that lets the browser lay lists
 * out. This editor paginates against a fixed page and renders list geometry from
 * the outline scheme, so those corrections are applied on top of geometry that
 * was already right, and the pasted document no longer matches the source.
 *
 * The fix is a format parser, because a parser is handed both the format being
 * built and the element it came from. Registered through `additionalFormatParsers`
 * it runs after the ones above, and restores each property from the element's own
 * inline style — the value Word stated, which is still sitting there untouched.
 *
 * Nothing is invented: a property is only written when the element states it.
 */
import type {
    ContentModelBlockFormat,
    EditorPlugin,
    FormatParser,
    PluginEvent,
} from 'roosterjs-content-model-types';

import { isWordHtml } from './wordPaste';

/** A percentage line height as the ratio the model stores. */
const asRatio = (value: string): string | undefined => {
    const percent = /^([\d.]+)\s*%$/.exec(value.trim());
    if (!percent) return undefined;

    const number = Number.parseFloat(percent[1]);

    return Number.isFinite(number) ? (number / 100).toString() : undefined;
};

/*
 * Word writes a hanging indent as a negative `text-indent` against a positive
 * `margin-left` — the same pairing DOCX writes as `w:ind/@left` and `@hanging`.
 * Dropping the negative half leaves the text where the marker should be, so
 * every hanging paragraph in the document loses its shape. It is kept.
 */
export const wordBlockGeometryParser: FormatParser<ContentModelBlockFormat> = (
    format,
    element
) => {
    const style = element.style;

    if (style.lineHeight) {
        format.lineHeight = asRatio(style.lineHeight) ?? style.lineHeight;
    }

    if (style.marginTop) format.marginTop = style.marginTop;
    if (style.marginBottom) format.marginBottom = style.marginBottom;

    /*
     * A list paragraph is placed by its outline scheme, and
     * applyWordOutlineSchemes strips the margins the paste left on it for that
     * reason. Writing them back here would restore the double indent that strip
     * exists to prevent, so a list paragraph keeps only its vertical spacing —
     * whichever category it happened to be parsed under.
     */
    if (isListParagraph(element)) return;

    if (style.textIndent) format.textIndent = style.textIndent;
    if (style.marginLeft) format.marginLeft = style.marginLeft;
    if (style.marginRight) format.marginRight = style.marginRight;
};

/*
 * Word marks a numbered or bulleted paragraph two ways, and either is enough:
 * the `MsoListParagraph` style it applies to one, and the `mso-list` reference
 * that names the list and level. A paragraph inside a real list element counts
 * too, which is how an item reads once the paste has built the list around it.
 */
const isListParagraph = (element: HTMLElement): boolean =>
    /MsoListParagraph/i.test(element.className) ||
    /(?:^|;)\s*mso-list\s*:\s*l/i.test(element.getAttribute('style') ?? '') ||
    element.tagName == 'LI' ||
    !!element.parentElement?.closest?.('li');

/*
 * A list item's own geometry is the exception. The outline scheme places the
 * item — marker and text both — and the paragraph's margin would place it a
 * second time, each nested level landing further right than Word had it. So the
 * indent properties are left to the scheme and only the vertical spacing, which
 * the scheme says nothing about, is restored.
 */
export const wordListItemGeometryParser: FormatParser<ContentModelBlockFormat> = (
    format,
    element
) => {
    const style = element.style;

    if (style.lineHeight) {
        format.lineHeight = asRatio(style.lineHeight) ?? style.lineHeight;
    }

    if (style.marginTop) format.marginTop = style.marginTop;
    if (style.marginBottom) format.marginBottom = style.marginBottom;
};

/*
 * Registration.
 *
 * The parsers above only work if they run *after* the ones they correct, and
 * RoosterJS runs additional parsers in the order they were added. Both this and
 * `PastePlugin` add theirs while handling the same `beforePaste` event, so the
 * order is simply the order the two plugins are called in — which makes this a
 * separate plugin, placed after `PastePlugin`, rather than more code inside
 * WordPastePlugin, which has to run *before* it to clean the fragment.
 *
 * It is deliberately inert for anything that is not a Word paste: the paste
 * pipeline is shared, and a parser that rewrote geometry for every source would
 * change how content from every other application arrives.
 */
export class WordGeometryPlugin implements EditorPlugin {
    getName() {
        return 'KvmbWordGeometry';
    }

    initialize() {}

    dispose() {}

    onPluginEvent(event: PluginEvent) {
        if (event.eventType != 'beforePaste' || !event.domToModelOption) return;

        const isWord = isWordHtml({
            htmlAttributes: event.htmlAttributes,
            fragment: event.fragment,
            rawHtml: event.clipboardData.rawHtml,
        });

        if (!isWord) return;

        const parsers = (event.domToModelOption.additionalFormatParsers ??= {});

        (parsers.block ??= []).push(wordBlockGeometryParser);
        (parsers.listItemElement ??= []).push(wordListItemGeometryParser);
    }
}
