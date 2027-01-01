// Word clipboard support: detection, fragment cleanup, outline schemes and the
// paste plugin that drives them. Kept in one file because nothing outside this
// module uses the individual pieces.

import { ChangeSource, mutateBlock, updateListMetadata } from 'roosterjs-content-model-dom';

import type {
    EditorPlugin,
    IEditor,
    PluginEvent,
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelListItem,
    ShallowMutableContentModelListItem,
} from 'roosterjs-content-model-types';

import { OUTLINE_SCHEMES, stampOutlineScheme } from '../numbering/multilevelNumbering';
import type { OutlineScheme } from '../numbering/multilevelNumbering';
import { normalizeWordClipboard } from './wordClipboardNormalizer';
import type { NormalizedWordDocument } from './wordClipboardNormalizer';
import { hardBreakHtml } from '../pagination/blocks';
import { readWordPageSetup } from './wordPageSetup';
import type { WordPageSetup } from './wordPageSetup';

interface WordDetectInput {
    htmlAttributes: Record<string, string>;
    fragment: DocumentFragment;
    rawHtml?: string | null;
}

const WORD_NAMESPACE = /schemas-microsoft-com:office/i;
const MSO_MARKUP = /(?:^|[\s;"'])mso-[a-z-]+\s*:/i;

export const isWordHtml = ({ htmlAttributes, fragment, rawHtml }: WordDetectInput): boolean => {
    if (rawHtml && /<meta[^>]+(?:ProgId|Generator)[^>]+Word/i.test(rawHtml)) {
        return true;
    }

    for (const value of Object.values(htmlAttributes)) {
        if (WORD_NAMESPACE.test(value)) return true;
    }

    const probe = fragmentHtmlSlice(fragment);

    return (
        /class=["'][^"']*Mso/i.test(probe) ||
        /mso-list\s*:/i.test(probe) ||
        MSO_MARKUP.test(probe) ||
        /<!--\s*\[if [^\]]*mso/i.test(rawHtml ?? '')
    );
};

const fragmentHtmlSlice = (fragment: DocumentFragment): string => {
    const host = fragment.ownerDocument.createElement('div');

    for (const node of Array.from(fragment.childNodes).slice(0, 40)) {
        host.appendChild(node.cloneNode(true));
    }

    return host.innerHTML.slice(0, 4096);
};

interface WordCleanupInput {
    fragment: DocumentFragment;
    imageFiles: File[];
}

interface WordCleanupResult {
    objectUrls: string[];
    warnings: string[];
}

const OFFICE_PREFIXES = ['o', 'w', 'm', 'v', 'x'];
const MSO_DECL = /(?:^|;)\s*mso-[a-z-]+\s*:[^;]*/gi;

export const cleanupWordFragment = ({
    fragment,
    imageFiles,
}: WordCleanupInput): WordCleanupResult => {
    const doc = fragment.ownerDocument;
    const result: WordCleanupResult = { objectUrls: [], warnings: [] };

    // Ahead of the comment removal, which is what erases the boundaries that
    // mark Word's display-only list marker.
    keepEmptyListParagraphs(fragment);

    removeConditionalComments(fragment);
    convertVmlImages(fragment, doc, result);
    resolveFileImages(fragment, imageFiles, result);
    stripOfficeElements(fragment);

    // Ahead of the mso cleanup, which erases the `mso-hide` declarations that
    // say which runs Word never draws.
    removeHiddenContent(fragment);

    unwrapBookmarkAnchors(fragment);

    // Ahead of the mso cleanup, which erases the declarations that say where
    // Word's own page breaks are.
    convertWordPageBreaks(fragment, doc);

    stripMsoDeclarations(fragment);

    return result;
};

/*
 * Runs Word writes but never draws.
 *
 * A field — a table-of-contents entry, a page reference — is written twice: the
 * result Word shows, and the alternates it keeps for other renderers, marked
 * `display:none` or `mso-hide:screen`. The document this was built against
 * carries 34 such runs, and they hold a second copy of every dot leader and page
 * number in the contents.
 *
 * Nothing downstream honours the marking. `display` is a block format in the
 * content model, and these are inline runs, so the property is dropped at
 * dom-to-model and the hidden copy becomes ordinary visible text sitting beside
 * the real one. Removing them here is what keeps a pasted table of contents
 * reading like the one in Word.
 *
 * `mso-hide:screen` means hidden on screen but printed, which for an editor that
 * is also the print view is simply hidden. `mso-hide:all` is hidden everywhere.
 */
const HIDDEN_RUN = /(?:^|;)\s*(?:display\s*:\s*none|mso-hide\s*:\s*(?:all|screen))/i;

const removeHiddenContent = (root: ParentNode) => {
    for (const element of Array.from(root.querySelectorAll<HTMLElement>('[style]'))) {
        // An ancestor may already have taken this one with it.
        if (!element.isConnected) continue;

        if (HIDDEN_RUN.test(element.getAttribute('style') ?? '')) element.remove();
    }
};

/*
 * Word's bookmarks, which are not links.
 *
 * Every heading Word can cross-reference carries a bookmark, written as an
 * anchor with a name and no destination:
 *
 *   <a name="_Toc235543091">Annexure</a>
 *
 * The document this was built against holds 40 of these against just 2 real
 * links. They are not hyperlinks — there is nothing to follow — but they are
 * still `<a>` elements, and an `<a>` with no rule of its own takes the browser's
 * default link styling. So every bookmarked heading in a pasted document turns
 * blue and underlined, and the colour Word gave it is lost behind that default.
 *
 * Nothing downstream removes them: RoosterJS's link parser only clears an
 * unusable `href`, which a bookmark never had. Unwrapping keeps the text and the
 * formatting on it, and drops only the element that was miscolouring it.
 *
 * An anchor that does have a destination is a real link and is left alone.
 */
const unwrapBookmarkAnchors = (root: ParentNode) => {
    for (const anchor of Array.from(root.querySelectorAll('a'))) {
        if (anchor.getAttribute('href')) continue;

        anchor.replaceWith(...Array.from(anchor.childNodes));
    }
};

/*
 * Word's explicit page breaks.
 *
 * A break the author asked for arrives as a `page-break-before:always` (or its
 * `break-before` spelling) on the element that should start the new page, and
 * Word writes the standalone break it puts between two pages as an otherwise
 * empty paragraph holding a `mso-special-character:line-break` run carrying
 * that declaration.
 *
 * None of that can survive on its own: the content model has no page-break
 * format, so every spelling of it is dropped at dom-to-model and the pasted
 * content reflows as if the author had never asked. Rewriting the break into
 * the editor's own hard-break element hands it to the pagination engine in the
 * one representation that engine already understands.
 *
 * Only breaks the *document* states are taken. Where a page ends naturally
 * there is no declaration to find, so natural pagination is untouched.
 */
const PAGE_BREAK_BEFORE = /(?:^|;)\s*(?:page-)?break-before\s*:\s*(always|page|left|right)/i;
const PAGE_BREAK_AFTER = /(?:^|;)\s*(?:page-)?break-after\s*:\s*(always|page|left|right)/i;

/** True for an element whose only purpose was to carry the break. */
const isBreakCarrier = (element: Element): boolean =>
    !element.textContent?.trim() && !element.querySelector('img, table');

/*
 * Word does not put a page break on the block that follows it. It writes a run
 * of its own:
 *
 *   <span style='...'><br clear=all
 *        style='mso-special-character:line-break;page-break-before:always'> </span>
 *
 * and that span sits directly in the section div, with no paragraph around it.
 * So the element carrying the declaration is inline, and the block it "belongs
 * to" does not exist. Inserting the break where the declaration was found puts a
 * block-level <div contenteditable="false"> inside a <span>; the parser treats
 * that as invalid, the model builder drops it, and every page of the document
 * runs together.
 *
 * The break is therefore hoisted: from the element that declared it, walk up
 * while each ancestor exists only to carry it, and insert at the highest such
 * point, which is always a child of a real block container. That is the one
 * position where the break is both valid markup and where Word meant it.
 */
const convertWordPageBreaks = (fragment: DocumentFragment, doc: Document) => {
    const candidates = Array.from(
        fragment.querySelectorAll<HTMLElement>('[style*="break-before"], [style*="break-after"]')
    );

    for (const element of candidates) {
        const style = element.getAttribute('style') ?? '';
        const before = PAGE_BREAK_BEFORE.test(style);
        const after = PAGE_BREAK_AFTER.test(style);

        if (!before && !after) continue;

        // Already hoisted out from under an earlier candidate in the same run.
        if (!element.isConnected) continue;

        const anchor = hoistAnchor(element, fragment);

        /*
         * A break that is only a break is replaced outright, so nothing is left
         * to take up a line on the new page. One that also holds content keeps
         * the content and only loses the declaration.
         */
        if (isBreakCarrier(anchor)) {
            anchor.parentNode?.insertBefore(hardBreak(doc), anchor);
            anchor.remove();
            continue;
        }

        if (before) anchor.parentNode?.insertBefore(hardBreak(doc), anchor);
        else anchor.parentNode?.insertBefore(hardBreak(doc), anchor.nextSibling);

        clearBreakDeclarations(element);
    }
};

/*
 * The outermost ancestor that exists only to carry this break, or the element
 * itself when its parent holds real content too.
 *
 * Climbing past a wrapper that holds nothing else is what turns Word's inline
 * break run into a block-level one. Climbing stops at anything that would take
 * content with it — a paragraph with text, the section div, the fragment.
 */
const hoistAnchor = (element: Element, fragment: DocumentFragment): Element => {
    let node: Element = element;

    for (;;) {
        const parent: Element | null = node.parentElement;

        if (!parent || (parent as unknown as DocumentFragment) === fragment) return node;

        // A container holding other content must not be removed with the break.
        if (!isBreakCarrier(parent)) return node;

        // A real block that stands alone is the break: take it whole.
        node = parent;

        if (BREAKABLE_BLOCKS.has(node.tagName)) return node;
    }
};

const BREAKABLE_BLOCKS = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6']);

const clearBreakDeclarations = (element: Element) => {
    const cleaned = (element.getAttribute('style') ?? '')
        .split(';')
        .filter((declaration) => !/(?:^|\s)(?:page-)?break-(?:before|after)\s*:/i.test(declaration))
        .join(';')
        .replace(/^;+|;+$/g, '');

    if (cleaned) element.setAttribute('style', cleaned);
    else element.removeAttribute('style');
};

const hardBreak = (doc: Document): Element => {
    const template = doc.createElement('template');

    template.innerHTML = hardBreakHtml();

    return template.content.firstElementChild!;
};

/**
 * A numbered paragraph Word left empty still counts: it holds a number, and the
 * items after it are numbered relative to it. The model builder only creates a
 * block when a paragraph yields a segment, so an empty one disappears and every
 * later number shifts up.
 *
 * A line break is what the editor itself puts in an empty paragraph \u2014 see
 * normalizeParagraph \u2014 so the item survives as a real, editable, empty one. A
 * placeholder character would work too, but it would be a character: selectable,
 * and carried into copies and into DOCX and PDF export.
 */

const keepEmptyListParagraphs = (root: ParentNode) => {
    for (const element of Array.from(root.querySelectorAll<HTMLElement>('[style*="mso-list"]'))) {
        const style = element.getAttribute('style') ?? '';

        // Only the paragraph carries the list reference; the marker span inside
        // it is flagged "Ignore" and is not an item of its own.
        if (!/mso-list\s*:\s*l/i.test(style)) continue;

        /*
         * The paragraph's own text, without the marker Word painted for
         * display. That marker is always present, so the paragraph is never
         * literally empty — what matters is whether anything else is there.
         *
         * Word wraps the marker in a `[if !supportLists]` conditional and flags
         * it `mso-list:Ignore`. Removing the comments leaves the flag behind on
         * an inner span that the parser may have flattened away, so the marker
         * is identified by either sign, or by sitting between the two
         * conditional markers that the comment removal left as plain text.
         */
        if (bodyText(element).length > 0) continue;

        element.appendChild(root.ownerDocument!.createElement('br'));
    }
};

const isElement = (node: Node): node is HTMLElement => node.nodeType === 1;

const IGNORED_MARKER = /mso-list\s*:\s*ignore/i;
const CONDITIONAL_OPEN = /^\s*\[if[^\]]*\]\s*$/i;
const CONDITIONAL_CLOSE = /^\s*\[endif\]\s*$/i;

/** A list paragraph's text with Word's display-only marker left out. */
const bodyText = (element: HTMLElement): string => {
    let text = '';
    let inMarker = false;

    for (const node of Array.from(element.childNodes)) {
        const content = node.textContent ?? '';

        if (!isElement(node)) {
            if (CONDITIONAL_OPEN.test(content)) inMarker = true;
            else if (CONDITIONAL_CLOSE.test(content)) inMarker = false;
            else if (!inMarker) text += content;
            continue;
        }

        if (inMarker || IGNORED_MARKER.test(node.getAttribute('style') ?? '')) continue;
        if (node.querySelector(`[style*="mso-list"]`) && IGNORED_MARKER.test(node.innerHTML)) {
            continue;
        }

        text += content;
    }

    return text.replace(/[\s\u00a0\u200b]/g, '');
};

const removeConditionalComments = (root: ParentNode) => {
    const walker = root.ownerDocument!.createTreeWalker(root, NodeFilter.SHOW_COMMENT);
    const doomed: Comment[] = [];

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = (node as Comment).data;
        if (/\[if [^\]]*\]/i.test(text) || /\[endif\]/i.test(text) || /^\s*\[if/i.test(text)) {
            doomed.push(node as Comment);
        }
    }

    doomed.forEach((node) => node.remove());
};

const convertVmlImages = (root: ParentNode, doc: Document, result: WordCleanupResult) => {
    const shapes = root.querySelectorAll('v\\:shape, v\\:rect, v\\:group');

    shapes.forEach((shape) => {
        const data = shape.querySelector('v\\:imagedata');
        const src =
            data?.getAttribute('src') ||
            data?.getAttribute('o:href') ||
            data?.getAttribute('href');

        if (data && src) {
            const img = doc.createElement('img');
            img.setAttribute('src', src);

            const alt = shape.getAttribute('alt') || data.getAttribute('title');
            if (alt) img.setAttribute('alt', alt);

            const style = shape.getAttribute('style') || '';
            const width = /width\s*:\s*([\d.]+pt)/i.exec(style)?.[1];
            const height = /height\s*:\s*([\d.]+pt)/i.exec(style)?.[1];
            if (width) img.style.width = ptToPx(width);
            if (height) img.style.height = ptToPx(height);

            shape.replaceWith(img);
        } else {
            shape.remove();
            result.warnings.push('Removed an unsupported Word drawing.');
        }
    });
};

const resolveFileImages = (
    root: ParentNode,
    imageFiles: File[],
    result: WordCleanupResult
) => {
    const images = Array.from(root.querySelectorAll('img'));
    let nextBlob = 0;

    for (const img of images) {
        const src = img.getAttribute('src') || '';
        const isLocal = /^(?:file:|cid:|blob:https?:\/\/[^/]*\/[0-9a-f-]*$)/i.test(src);
        const isEmbedded = src.startsWith('data:');

        if (isEmbedded || (!isLocal && src)) continue;

        const file = imageFiles[nextBlob++];

        if (file) {
            const url = URL.createObjectURL(file);
            img.setAttribute('src', url);
            result.objectUrls.push(url);
        } else {
            img.remove();
            result.warnings.push('An image could not be pasted from Word.');
        }
    }
};

/*
 * Office elements that wrap real document content rather than describing it.
 *
 * `w:Sdt` is a structured document tag — the container Word puts around a
 * content control, and a table of contents is one. In the document this was
 * built against it held nine paragraphs and all eight TOC entries: removing it
 * with its children deleted the entire table of contents, which is why a pasted
 * document arrived with its contents page missing.
 *
 * These are unwrapped, not removed. Everything else with an Office prefix —
 * `w:sdtPr`, `w:data`, VML leftovers — really is metadata and still goes.
 */
const OFFICE_CONTAINERS = new Set(['w:sdt', 'w:sdtcontent', 'w:customxml']);

const stripOfficeElements = (root: ParentNode) => {
    const prefixes = OFFICE_PREFIXES.map((p) => `${p}:`);
    const all = root.querySelectorAll('*');
    const elements: Element[] = [];

    all.forEach((el) => {
        const tag = el.tagName.toLowerCase();
        if (prefixes.some((p) => tag.startsWith(p))) elements.push(el);
    });

    elements.reverse();

    for (const el of elements) {
        const tag = el.tagName.toLowerCase();
        const hasText = (el.textContent ?? '').trim().length > 0;

        /*
         * A container is replaced by what it held. `o:p` is Word's paragraph
         * mark: it carries text only when the paragraph had some, and an empty
         * one is a mark with nothing to keep.
         */
        if (OFFICE_CONTAINERS.has(tag) || (tag === 'o:p' && hasText)) {
            el.replaceWith(...Array.from(el.childNodes));
        } else {
            el.remove();
        }
    }
};

/*
 * `mso-list` is the only mso declaration anything downstream still needs: it is
 * what RoosterJS reads — from the raw style attribute — to find list paragraphs
 * and their level, and what pairs an item with its normalized definition. It is
 * kept verbatim and everything else goes.
 */
const MSO_LIST_DECL = /(?:^|;)\s*mso-list\s*:\s*([^;]*)/i;

const stripMsoDeclarations = (root: ParentNode) => {
    root.querySelectorAll<HTMLElement>('[style]').forEach((el) => {
        const style = el.getAttribute('style') || '';
        if (!/mso-/i.test(style)) return;

        const msoList = MSO_LIST_DECL.exec(style)?.[1]?.trim();
        const cleaned = style.replace(MSO_DECL, '').replace(/^;+|;+$/g, '').trim();
        const kept = msoList ? `${cleaned ? `${cleaned};` : ''}mso-list:${msoList}` : cleaned;

        if (kept) {
            el.setAttribute('style', kept);
        } else {
            el.removeAttribute('style');
        }
    });
};

const parseWordLength = (value: string): number | null => {
    const match = /^(-?[\d.]+)\s*(pt|in|cm|mm|px)$/i.exec(value.trim());
    if (!match) return null;

    const n = parseFloat(match[1]);
    switch (match[2].toLowerCase()) {
        case 'in':
            return n * 96;
        case 'pt':
            return (n * 96) / 72;
        case 'cm':
            return (n * 96) / 2.54;
        case 'mm':
            return (n * 96) / 25.4;
        default:
            return n;
    }
};

const ptToPx = (value: string): string => {
    const px = parseWordLength(value);
    return px == null ? value : `${Math.round(px)}px`;
};

type MarkerKind = 'decimal' | 'lower-alpha' | 'upper-alpha' | 'lower-roman' | 'upper-roman' | 'bullet';

const NUMBERING_FAMILY: Record<number, MarkerKind> = {
    1: 'decimal', 2: 'decimal', 3: 'decimal', 4: 'decimal',
    5: 'lower-alpha', 6: 'lower-alpha', 7: 'lower-alpha', 8: 'lower-alpha',
    9: 'upper-alpha', 10: 'upper-alpha', 11: 'upper-alpha', 12: 'upper-alpha',
    13: 'lower-roman', 14: 'lower-roman', 15: 'lower-roman', 16: 'lower-roman',
    17: 'upper-roman', 18: 'upper-roman', 19: 'upper-roman', 20: 'upper-roman',
};

const SCHEME_SIGNATURES: { id: string; sig: MarkerKind[] }[] = OUTLINE_SCHEMES.map((scheme) => ({
    id: scheme.id,
    sig: scheme.levels.slice(0, 3).map((level) =>
        level.type === 'bullet' ? 'bullet' : NUMBERING_FAMILY[level.numbering ?? 1] ?? 'decimal'
    ),
}));

const markerFromCssType = (value: string | undefined): MarkerKind | null => {
    if (!value) return null;
    const v = value.toLowerCase();

    if (/\$\{lowerroman\}|lower-roman/.test(v)) return 'lower-roman';
    if (/\$\{upperroman\}|upper-roman/.test(v)) return 'upper-roman';
    if (/\$\{loweralpha\}|lower-alpha|lower-latin/.test(v)) return 'lower-alpha';
    if (/\$\{upperalpha\}|upper-alpha|upper-latin/.test(v)) return 'upper-alpha';
    if (/\$\{number\}|decimal/.test(v)) return 'decimal';
    if (/disc|circle|square|"["•▪◦‣·o–-]/.test(v) || v.startsWith('"')) return 'bullet';

    return null;
};

const markerFromMetadata = (editingInfo: string | undefined): MarkerKind | null => {
    if (!editingInfo) return null;
    try {
        const meta = JSON.parse(editingInfo) as {
            orderedStyleType?: number;
            unorderedStyleType?: number;
        };
        if (typeof meta.orderedStyleType === 'number') {
            return NUMBERING_FAMILY[meta.orderedStyleType] ?? 'decimal';
        }
        if (typeof meta.unorderedStyleType === 'number') return 'bullet';
    } catch {
        // Ignore non-JSON metadata.
    }
    return null;
};

const levelMarker = (
    level: ReadonlyContentModelListItem['levels'][number]
): MarkerKind => {
    const fmt = level.format as { listStyleType?: string };

    return (
        markerFromCssType(fmt.listStyleType) ??
        markerFromMetadata(level.dataset?.editingInfo) ??
        (level.listType === 'UL' ? 'bullet' : 'decimal')
    );
};

/**
 * The Word list an item actually belongs to: the one named on its own deepest
 * level.
 *
 * A nested item carries its ancestors' levels too, and when one Word list
 * interrupts another — an a) b) c) block inside a numbered outline — RoosterJS
 * leaves the interrupting list's id on the outer level after it ends. Reading
 * the outermost id would then hand the items that follow to the wrong list, so
 * they take the interrupting list's numbering and levels. The innermost level
 * is the item's own, and it is the one that identifies it.
 */
const ownWordList = (item: ReadonlyContentModelListItem): string | undefined => {
    for (let depth = item.levels.length - 1; depth >= 0; depth--) {
        const id = (item.levels[depth].format as { wordList?: string }).wordList;
        if (id) return id;
    }

    return undefined;
};

const collectWordList = (
    items: ReadonlyContentModelListItem[],
    start: number,
    wordListId: string
): { items: ReadonlyContentModelListItem[]; markers: MarkerKind[] } => {
    const group: ReadonlyContentModelListItem[] = [];
    const markers: MarkerKind[] = [];

    for (let i = start; i < items.length; i++) {
        const item = items[i];
        if (ownWordList(item) !== wordListId) break;

        group.push(item);

        const depth = item.levels.length - 1;
        if (depth >= 0 && markers[depth] === undefined) {
            markers[depth] = levelMarker(item.levels[depth]);
        }
    }

    return { items: group, markers };
};

const matchScheme = (markers: MarkerKind[]): string => {
    const probe = markers.slice(0, 3);
    let best = 'decimal';
    let bestScore = -1;

    for (const { id, sig } of SCHEME_SIGNATURES) {
        let score = 0;
        for (let i = 0; i < probe.length; i++) {
            if (probe[i] === undefined) continue;
            if (probe[i] === sig[i]) score += 2;
            else if ((probe[i] === 'bullet') === (sig[i] === 'bullet')) score += 1;
        }
        if (score > bestScore) {
            bestScore = score;
            best = id;
        }
    }

    return best;
};

const flattenListItems = (group: ReadonlyContentModelBlockGroup): ReadonlyContentModelListItem[] => {
    const out: ReadonlyContentModelListItem[] = [];

    const visit = (g: ReadonlyContentModelBlockGroup) => {
        for (const block of g.blocks) {
            if (block.blockType !== 'BlockGroup') continue;
            if (block.blockGroupType === 'ListItem') out.push(block);
            visit(block);
        }
    };

    visit(group);
    return out;
};

/**
 * The scheme for one pasted Word list. A definition read from the clipboard's
 * own `@list` rules wins; only a list Word described nothing about falls through
 * to matching its markers against the built-in gallery.
 */
const schemeForWordList = (
    wordListId: string,
    markers: MarkerKind[],
    normalized: NormalizedWordDocument | null
): string | OutlineScheme => {
    const native = normalized?.lists.get(wordListId)?.scheme;

    return native ?? matchScheme(markers);
};

/** Fonts that only ever encoded a bullet glyph, never body text. */
const SYMBOL_FONT = /^\s*"?\s*(?:symbol|wingdings|webdings)/i;

/**
 * Settles the formatting RoosterJS lifted from Word's display-only marker span.
 *
 * That span is where Word draws the number or bullet, so RoosterJS copies its
 * character formatting onto the item's formatHolder. Two things then go wrong.
 *
 * The font can be a symbol font that merely encoded a bullet glyph; the glyph
 * is real Unicode by the time the normalizer is done, so keeping Symbol or
 * Wingdings would re-encode it into a different character. Only those fonts are
 * dropped — the item's real typeface lives in the same place and must stay.
 *
 * The weight is worse: the formatHolder also becomes the implicit format for
 * the item's own content, so a bold marker makes RoosterJS treat the text as
 * already bold and emit no bold at all, and the heading renders flat. Copying
 * the weight onto the segments themselves gives it somewhere to render.
 */
const reconcileMarkerFormat = (
    item: ShallowMutableContentModelListItem,
    scheme: string | OutlineScheme
) => {
    const holder = item.formatHolder.format;
    const depth = item.levels.length - 1;
    const declared =
        typeof scheme == 'string' ? undefined : scheme.levels[depth]?.marker?.fontFamily;

    if (declared) {
        holder.fontFamily = declared;
    } else if (holder.fontFamily && SYMBOL_FONT.test(holder.fontFamily)) {
        delete holder.fontFamily;
    }

    if (holder.fontWeight != 'bold') return;

    /*
     * The weight has to move rather than be copied: while it sits on the
     * formatHolder it is the implicit format for the item's content, and the
     * bold that matches the implicit format is the bold that never gets
     * written. Moved onto the segments it has somewhere to render.
     */
    delete holder.fontWeight;

    for (const block of item.blocks) {
        if (block.blockType != 'Paragraph') continue;

        for (const segment of mutateBlock(block).segments) {
            segment.format.fontWeight ??= 'bold';
        }
    }
};

/**
 * Word counts each of its lists independently, and a list keeps counting when
 * another one interrupts it. The renderer instead keeps one counter per depth
 * for the whole document and truncates the deeper ones whenever a list starts
 * at a shallower depth — so an a) b) c) block dropped into a numbered outline
 * resets the outline, and the items after it start again from one.
 *
 * Replaying Word's own counting per list gives each run the number it should
 * resume at, which the renderer honours as a start override.
 */
class WordListCounters {
    private readonly counts = new Map<string, number[]>();

    /** Advances `listId` at `depth` and returns the item's number. */
    next(listId: string, depth: number): number {
        const counts = this.counts.get(listId) ?? [];

        // An item deeper than its list has been so far still sits under an
        // implied first parent, exactly as Word renders 1.1 for a list whose
        // first paragraph is at level 2.
        for (let level = 0; level < depth; level++) counts[level] ??= 1;

        counts[depth] = (counts[depth] ?? 0) + 1;

        // Only what is deeper than this item restarts; its ancestors stand.
        counts.length = depth + 1;
        this.counts.set(listId, counts);

        return counts[depth];
    }

    /** Where `listId` currently stands at `depth`, without advancing it. */
    current(listId: string, depth: number): number {
        return this.counts.get(listId)?.[depth] ?? 0;
    }
}

/**
 * Replays Word's counting over one run of a list and, where the run is picking
 * up a list that was interrupted, states the number each depth resumes at.
 *
 * The override is only written where it is needed: on the run's first item at
 * each depth, and only for a run that is not the first of its list. Writing it
 * everywhere would pin every item to a fixed number and stop the list
 * renumbering itself once the user edits it.
 */
const resumeNumbering = (
    group: ReadonlyContentModelListItem[],
    wordListId: string,
    counters: WordListCounters,
    canResume: boolean
) => {
    const seen = new Set<number>();

    for (const item of group) {
        const depth = item.levels.length - 1;
        if (depth < 0) continue;

        counters.next(wordListId, depth);

        if (!canResume || seen.has(depth)) continue;
        seen.add(depth);

        /*
         * The first item of this run at this depth. Every level it sits under
         * has to say where the list had got to, not just its own: a cumulative
         * marker like %1.%2.%3 prints its ancestors, and the interruption reset
         * those counters too.
         */
        const levels = mutateBlock(item).levels;

        for (let level = 0; level <= depth; level++) {
            /*
             * Every level is pinned, including the ones standing at one. The
             * renderer keeps a single counter per depth for the whole document,
             * so a level left unstated would keep whatever the interrupting
             * list happened to leave there rather than restarting at one.
             */
            (levels[level].format as { startNumberOverride?: number }).startNumberOverride =
                counters.current(wordListId, level) || 1;
        }
    }
};

export const applyWordOutlineSchemes = (
    model: ReadonlyContentModelBlockGroup,
    normalized: NormalizedWordDocument | null = null
): boolean => {
    const items = flattenListItems(model);
    const counters = new WordListCounters();
    let changed = false;
    let i = 0;

    while (i < items.length) {
        const item = items[i];
        const wordListId = ownWordList(item);

        if (!wordListId) {
            i++;
            continue;
        }

        const { items: group, markers } = collectWordList(items, i, wordListId);
        const scheme = schemeForWordList(wordListId, markers, normalized);

        resumeNumbering(group, wordListId, counters, i > 0);

        group.forEach((groupItem) => {
            const mutable = mutateBlock(groupItem) as ShallowMutableContentModelListItem;
            stampOutlineScheme(mutable, scheme);

            /*
             * Word states a list paragraph's indent twice: once in the level
             * definition, and again as an absolute margin on the paragraph
             * itself, which RoosterJS carries onto the item. The scheme now owns
             * the geometry and renders it on the enclosing list, so leaving the
             * paragraph's own margin behind would add the indent a second time —
             * each nested level landing further right than Word had it.
             */
            delete (mutable.format as { marginLeft?: string }).marginLeft;
            delete (mutable.format as { marginRight?: string }).marginRight;
            delete (mutable.format as { textIndent?: string }).textIndent;

            reconcileMarkerFormat(mutable, scheme);

            mutable.levels.forEach((level) => {
                const fmt = level.format as { wordList?: string };
                delete fmt.wordList;
                updateListMetadata(level, (meta) => {
                    if (!meta) return meta;
                    const next = { ...meta };
                    delete next.orderedStyleType;
                    delete next.unorderedStyleType;
                    return next;
                });
            });
        });

        changed = true;
        i += group.length;
    }

    return changed;
};

export interface WordPasteOptions {
    /**
     * Called with the page Word laid the pasted content out on, when the
     * clipboard states one. The host owns page setup, so it decides what to do
     * with it; the paste itself never changes the page.
     */
    onWordPageSetup?(setup: WordPageSetup): void;
}

export class WordPastePlugin implements EditorPlugin {
    private editor: IEditor | null = null;
    private wordPastePending = false;
    private reconciling = false;
    /** The list definitions read from the clipboard being pasted right now. */
    private normalized: NormalizedWordDocument | null = null;
    private readonly objectUrls = new Set<string>();

    constructor(private readonly options: WordPasteOptions = {}) {}

    getName() {
        return 'KvmbWordPaste';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
        this.objectUrls.forEach((url) => URL.revokeObjectURL(url));
        this.objectUrls.clear();
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor) return;

        if (event.eventType === 'beforePaste') {
            const isWord = isWordHtml({
                htmlAttributes: event.htmlAttributes,
                fragment: event.fragment,
                rawHtml: event.clipboardData.rawHtml,
            });

            this.wordPastePending = isWord;
            this.normalized = null;

            if (!isWord) return;

            /*
             * Word's numbering lives in the clipboard's own <style> block, which
             * never reaches the fragment. It has to be read here, from the raw
             * HTML, before cleanup removes the mso markup that points at it.
             */
            this.normalized = normalizeWordClipboard(event.clipboardData.rawHtml);

            /*
             * Word's own page geometry, which decides where its lines wrap and
             * so where its pages break. It reaches us only here: the clipboard's
             * `@page` rule is dropped by the time the global CSS is handed to
             * the paste, and the fragment never carries it.
             */
            const pageSetup = readWordPageSetup(event.clipboardData.rawHtml);
            if (pageSetup) this.options.onWordPageSetup?.(pageSetup);

            const imageFiles = [
                ...(event.clipboardData.image ? [event.clipboardData.image] : []),
                ...(event.clipboardData.files ?? []).filter((f) => f.type.startsWith('image/')),
            ];

            const { objectUrls } = cleanupWordFragment({
                fragment: event.fragment,
                imageFiles,
            });

            objectUrls.forEach((url) => this.objectUrls.add(url));
            return;
        }

        if (
            event.eventType === 'contentChanged' &&
            event.source === ChangeSource.Paste &&
            this.wordPastePending &&
            !this.reconciling
        ) {
            this.wordPastePending = false;
            this.reconciling = true;

            const normalized = this.normalized;
            this.normalized = null;

            try {
                this.editor.formatContentModel(
                    (model) => applyWordOutlineSchemes(model, normalized),
                    { apiName: 'wordPasteOutline' }
                );
            } finally {
                this.reconciling = false;
            }
        }
    }
}
