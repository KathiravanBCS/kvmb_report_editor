// .docx to self-contained HTML: off-screen render, flatten classes to inline
// styles, materialize list numbers, unwrap chrome. Fixes two docx-preview
// cascade bugs (w:docDefaults treated as top-level; w:rFonts East-Asian slot
// folded into the Latin list). WMF/EMF images and page geometry are not handled
// here — wordPackage.ts reads geometry separately.
import type { Options } from 'docx-preview';

import { applyRunSpacing } from '../../features/import/runSpacing';

interface WordImportResult {
    html: string;
    /** Content that could not be carried over faithfully. */
    warnings: string[];
}

interface WordImportOptions {
    /** Render width in px; percentage tables are resolved against it. */
    layoutWidthPx?: number;
}

/**
 * Class docx-preview scopes its generated stylesheet with. Exported because a
 * reference render made elsewhere needs the same corrections — see
 * `relaxDocumentDefaults` and `withWordFontSlots`.
 */
const WORD_RENDER_CLASS = 'kvmb-docx';

// breakPages so explicit breaks become <section>s; ignoreWidth/Height drop the
// page box; ignoreLastRenderedPageBreak lets the editor re-flow.
const RENDER_OPTIONS: Partial<Options> = {
    className: WORD_RENDER_CLASS,
    inWrapper: true,
    ignoreWidth: true,
    ignoreHeight: true,
    ignoreFonts: false,
    breakPages: true,
    ignoreLastRenderedPageBreak: true,
    renderHeaders: false,
    renderFooters: false,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: false,
    renderChanges: false,
    trimXmlDeclaration: true,
    experimental: true,
    // Embedded, not blob: URLs, so pictures survive a save and reload.
    useBase64URL: true,
};

/**
 * Marks a page boundary the *document* asked for (a `w:br w:type="page"`, a
 * page-break-before style, or a section break) — not the editor's own hard-break
 * markup. The import layer swaps these for real editor breaks in
 * `import/pageBreaks.ts`; other consumers can ignore them.
 */
export const PAGE_BREAK_ATTR = 'data-kvmb-docx-break';

/** Fallback layout width: 8.5in at 96dpi, the usual portrait page. */
const DEFAULT_LAYOUT_WIDTH_PX = 816;

/** docx-preview's own class on every tab it renders. See `awaitTabStops`. */
const TAB_STOP_CLASS = `${RENDER_OPTIONS.className}-tab-stop`;

// Flattening before docx-preview resolves tab widths (async, ~500ms) freezes
// them at 1em and collapses TOC leaders. Zero-cost when there are no tabs.
const TAB_STOP_TIMEOUT_MS = 1200;

const PAGE_TOKEN = /{{pages?}}/g;

/**
 * Lets a page-number token measure as the two-digit number it prints as, not as eight characters of
 * braces, so a tab that right-aligns it leaves the right gap. Returns the call that puts the tokens back.
 */
const measurePageTokensAsNumbers = (host: HTMLElement): (() => void) => {
    const swapped: { node: Text; original: string }[] = [];
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = node as Text;

        if (!PAGE_TOKEN.test(text.data)) continue;

        PAGE_TOKEN.lastIndex = 0;
        swapped.push({ node: text, original: text.data });
        text.data = text.data.replace(PAGE_TOKEN, '00');
    }

    PAGE_TOKEN.lastIndex = 0;

    return () => {
        for (const { node, original } of swapped) node.data = original;
    };
};

/**
 * docx-preview renders a tab as one em space, then sizes a right or centre tab so the text ends at the stop
 * as though the tab were already its final width: the text stops short by an em less a space. Starting each
 * tab as the space it ends up as removes that. Returns the call that gives a tab no stop resolved for its em back.
 */
const startTabsAsSpaces = (host: HTMLElement): (() => void) => {
    const tabs = Array.from(host.querySelectorAll<HTMLElement>(`.${TAB_STOP_CLASS}`));

    for (const tab of tabs) tab.textContent = ' ';

    return () => {
        for (const tab of tabs) if (!tab.style.wordSpacing) tab.textContent = ' ';
    };
};

const awaitTabStops = async (host: HTMLElement) => {
    const tabs = Array.from(host.querySelectorAll<HTMLElement>(`.${TAB_STOP_CLASS}`));
    if (tabs.length == 0) return;

    const deadline = Date.now() + TAB_STOP_TIMEOUT_MS;

    // `updateTabStop` writes nothing for a tab with no stop beyond it, so wait on
    // the batch: any one span written means the batch has run.
    while (Date.now() < deadline) {
        if (tabs.some((tab) => tab.style.wordSpacing)) return;
        await new Promise((resolve) => setTimeout(resolve, 40));
    }
};

// Marks a materialized numbering marker (CSS counter to literal text), so a
// later pass can rebuild real <ol> structure.
export const MARKER_ATTR = 'data-kvmb-marker';

// contenteditable=false: RoosterJS keeps attributes only on non-editable
// entities, and it is the correct UX.
const MARKER_EDITABLE = 'false';

// Captured from docx-preview's numbering classes (num-<numId>-<ilvl>) before
// classes are stripped, so the import can rebuild real lists.
export const LIST_ID_ATTR = 'data-kvmb-list';
export const LIST_LEVEL_ATTR = 'data-kvmb-level';

const NUMBERING_CLASS = /-num-(\d+)-(\d+)$/;

interface ListRef {
    numId: string;
    level: number;
}

const listRefOf = (element: Element): ListRef | undefined => {
    for (const name of Array.from(element.classList)) {
        const found = NUMBERING_CLASS.exec(name);
        if (found) return { numId: found[1], level: Number.parseInt(found[2], 10) };
    }

    return undefined;
};

// Inherited properties, written only where they differ from the parent.
const INHERITED_PROPS = [
    'border-collapse',
    'color',
    'direction',
    'font-family',
    'font-size',
    'font-style',
    'font-variant-caps',
    'font-weight',
    'letter-spacing',
    'line-height',
    'list-style-position',
    'list-style-type',
    'text-align',
    'text-indent',
    'text-transform',
    'white-space',
    'word-spacing',
];

/** Everything else, written only where it differs from the CSS initial value. */
const RESET_PROPS: Record<string, string> = {
    'background-color': 'rgba(0, 0, 0, 0)',
    'break-after': 'auto',
    'break-before': 'auto',
    'break-inside': 'auto',
    clear: 'none',
    float: 'none',
    'margin-bottom': '0px',
    'margin-left': '0px',
    'margin-right': '0px',
    'margin-top': '0px',
    // Word's empty paragraphs are real blank lines; without a height they
    // collapse to nothing once the stylesheet is gone.
    'min-height': '0px',
    'padding-bottom': '0px',
    'padding-left': '0px',
    'padding-right': '0px',
    'padding-top': '0px',
    'table-layout': 'auto',
    'text-decoration-line': 'none',
    'vertical-align': 'baseline',
};

const EDITOR_CONTENT_CLASS = 'kvmb-ae-content';

// Also stated inline: the class alone only works with the editor stylesheet
// loaded. Keep in sync with styles/report-editor.css.
const EDITOR_CONTENT_STYLE =
    'font-family: Calibri, Arial, Helvetica, sans-serif; font-size: 11pt; line-height: 1.4; color: #000000;';

// Compared against the editor's own defaults, not CSS initial values; measured
// because the answer depends on the editor stylesheet plus the UA sheet.
interface DestinationDefaults {
    /** Computed value a bare element of this tag settles on. */
    forTag(tag: string, prop: string): string;
    /** Computed value an element inherits when it is at the top level. */
    inherited: { getPropertyValue(prop: string): string };
    dispose(): void;
}

const MEASURED_PROPS = () => [
    ...INHERITED_PROPS,
    ...Object.keys(RESET_PROPS),
];

const measureDestination = (doc: Document): DestinationDefaults => {
    const host = doc.createElement('div');

    host.className = EDITOR_CONTENT_CLASS;
    host.setAttribute('aria-hidden', 'true');
    // Off-screen, not `display:none`: a hidden element reports no layout and
    // every measurement here would come back empty.
    host.style.cssText = `position:fixed;top:0;left:-20000px;width:800px;${EDITOR_CONTENT_STYLE}`;
    doc.body.appendChild(host);

    const inheritedStyle = window.getComputedStyle(host);
    const inherited: Record<string, string> = {};
    for (const prop of INHERITED_PROPS) inherited[prop] = inheritedStyle.getPropertyValue(prop);

    const cache = new Map<string, Record<string, string>>();

    const forTagAll = (tag: string) => {
        const hit = cache.get(tag);
        if (hit) return hit;

        // A table part only lays out inside a table, so each probe gets the
        // ancestry its tag needs.
        const probe = doc.createElement(tag);
        let mount: Element = host;

        if (['td', 'th', 'tr', 'tbody', 'thead', 'tfoot', 'caption', 'col', 'colgroup'].includes(tag)) {
            const table = doc.createElement('table');
            const body = doc.createElement('tbody');
            const row = doc.createElement('tr');

            table.appendChild(body);
            if (tag == 'tr') mount = body;
            else if (['tbody', 'thead', 'tfoot', 'caption', 'colgroup'].includes(tag)) mount = table;
            else {
                body.appendChild(row);
                mount = row;
            }
            host.appendChild(table);
        }

        mount.appendChild(probe);

        const style = window.getComputedStyle(probe);
        const values: Record<string, string> = {};
        for (const prop of MEASURED_PROPS()) values[prop] = style.getPropertyValue(prop);

        cache.set(tag, values);
        return values;
    };

    return {
        forTag: (tag, prop) => forTagAll(tag)[prop] ?? RESET_PROPS[prop] ?? '',
        inherited: { getPropertyValue: (prop) => inherited[prop] ?? '' },
        dispose: () => host.remove(),
    };
};


/** Properties a tag has no use for, whatever the cascade computed. */
const TAG_SKIPPED_PROPS: Record<string, string[]> = {
    col: ['vertical-align'],
    colgroup: ['vertical-align'],
    table: ['vertical-align'],
    tbody: ['vertical-align'],
    tfoot: ['vertical-align'],
    thead: ['vertical-align'],
};

const BORDER_SIDES = ['top', 'right', 'bottom', 'left'];

// UA `display` per tag; written only when the document moved an element off it
// (most often list-item for numbered paragraphs).
const DEFAULT_DISPLAY: Record<string, string> = {
    a: 'inline',
    article: 'block',
    b: 'inline',
    br: 'inline',
    caption: 'table-caption',
    col: 'table-column',
    colgroup: 'table-column-group',
    div: 'block',
    em: 'inline',
    figure: 'block',
    footer: 'block',
    h1: 'block',
    h2: 'block',
    h3: 'block',
    h4: 'block',
    h5: 'block',
    h6: 'block',
    header: 'block',
    hr: 'block',
    i: 'inline',
    img: 'inline',
    li: 'list-item',
    ol: 'block',
    p: 'block',
    section: 'block',
    span: 'inline',
    strong: 'inline',
    sub: 'inline',
    sup: 'inline',
    table: 'table',
    tbody: 'table-row-group',
    td: 'table-cell',
    tfoot: 'table-footer-group',
    th: 'table-cell',
    thead: 'table-header-group',
    tr: 'table-row',
    u: 'inline',
    ul: 'block',
};

/** Text formatting a numbering marker may carry beyond the paragraph's own. */
const MARKER_TEXT_PROPS = [
    'color',
    'font-family',
    'font-size',
    'font-style',
    'font-weight',
    'letter-spacing',
    'vertical-align',
];

/** How a picture bullet is drawn. Only written when there is a picture. */
const MARKER_IMAGE_PROPS = [
    'background-image',
    'background-position',
    'background-repeat',
    'background-size',
    'height',
    'width',
];

/**
 * Renaming a paragraph to `<h1>`…`<h6>` brings the browser's heading defaults,
 * so the properties those defaults would change are pinned to what the document
 * actually renders, differ from the parent or not.
 */
const HEADING_PINNED_PROPS = [
    'font-size',
    'font-style',
    'font-weight',
    'margin-bottom',
    'margin-left',
    'margin-right',
    'margin-top',
];

/**
 * Properties the flattening derives itself. An authored declaration for any of
 * them is dropped, not appended — keeping both leaves two declarations fighting
 * over one property.
 */
const DERIVED_PROPS = new Set([
    ...INHERITED_PROPS,
    ...Object.keys(RESET_PROPS),
    'display',
    'text-decoration-color',
    'text-decoration-style',
    // Only ever the `initial` the `text-decoration` shorthand leaves behind.
    'text-decoration-thickness',
    ...BORDER_SIDES.flatMap((side) => [
        `border-${side}-color`,
        `border-${side}-style`,
        `border-${side}-width`,
    ]),
]);

/** Logical forms of the physical properties above; docx-preview writes these. */
const LOGICAL_ALIASES: Record<string, string> = {
    'margin-block-end': 'margin-bottom',
    'margin-block-start': 'margin-top',
    'margin-inline-end': 'margin-right',
    'margin-inline-start': 'margin-left',
    'padding-block-end': 'padding-bottom',
    'padding-block-start': 'padding-top',
    'padding-inline-end': 'padding-right',
    'padding-inline-start': 'padding-left',
};

interface MarkerPlan {
    text: string;
    /** What the marker changes about the paragraph it sits in. */
    declarations: string[];
    /**
     * The marker's character format in full, not as a difference. The
     * materialised span inherits from the paragraph; a real `<li>` does not (the
     * paragraph becomes its child), so it needs the whole format. See
     * `reviveLists`.
     */
    absolute: string[];
}

interface ElementPlan {
    declarations: string[];
    marker?: MarkerPlan;
    /** Set when the paragraph carries a Word Heading style. */
    headingTag?: string;
    /** Set when the paragraph is a Word list item. */
    listRef?: ListRef;
}

/**
 * Everything is read before anything is written: inserting marker spans and
 * renaming headings changes the tree, and a half-mutated tree reports styles for
 * elements that no longer sit where the counters were simulated.
 */
type PlanMap = Map<Element, ElementPlan>;

/** Counter scopes in effect at an element, as `computeCounterState` returns them. */
type CounterScopes = Record<string, number>[];

type ContentRenderer = (
    content: string,
    el: Element,
    scopes: CounterScopes
) => string | null;



/**
 * `min-height` exists only to keep Word's empty paragraphs from collapsing, so
 * it is worth writing only on an element with no text to give it a height.
 */
const skipsProp = (element: Element, tag: string, prop: string) =>
    TAG_SKIPPED_PROPS[tag]?.includes(prop) ||
    (prop == 'min-height' && !!element.textContent?.trim());

/** `kvmb-docx_Heading2` → `h2`. */
const headingTagOf = (element: Element): string | undefined => {
    for (const name of Array.from(element.classList)) {
        const level = /heading[ _-]?([1-6])$/i.exec(name)?.[1];
        if (level) return `h${level}`;
    }

    return undefined;
};

interface StyleReader {
    getPropertyValue(prop: string): string;
}

/**
 * Font sizes go out in points, the unit Word wrote them in. `getComputedStyle`
 * answers in px, so 10.5pt arrives as 14px and the ribbon's size box shows the
 * wrong value and a Word export round-trips a pixel count. Rounded to two
 * decimals: keeps every half-point exact, cannot shift a size by more than 1/200pt.
 */
const PT_PER_PX = 0.75;

const inPoints = (prop: string, value: string) => {
    if (prop != 'font-size' || !value.endsWith('px')) return value;

    const points = Number.parseFloat(value) * PT_PER_PX;

    return Number.isFinite(points) ? `${Math.round(points * 100) / 100}pt` : value;
};

const declarationsFor = (
    element: Element,
    style: CSSStyleDeclaration,
    parent: StyleReader | null,
    pinned: string[],
    defaults: DestinationDefaults
) => {
    const tag = element.tagName.toLowerCase();
    const declarations: string[] = [];

    for (const prop of INHERITED_PROPS) {
        const value = style.getPropertyValue(prop);
        if (!value) continue;
        // Compared as computed, written as authored: the comparison must use the
        // same unit the parent reports.
        if (!pinned.includes(prop) && parent && parent.getPropertyValue(prop) == value) continue;

        declarations.push(`${prop}:${inPoints(prop, value)}`);
    }

    for (const prop of Object.keys(RESET_PROPS)) {
        // Written as the shorthand instead — see below.
        if (prop == 'text-decoration-line') continue;

        const value = style.getPropertyValue(prop);
        if (!value || skipsProp(element, tag, prop)) continue;
        // Against what the editor gives this tag, not the CSS initial value —
        // see DestinationDefaults.
        if (!pinned.includes(prop) && value == defaults.forTag(tag, prop)) continue;

        declarations.push(`${prop}:${value}`);
    }

    // A row's height is never derived: Word sizes a row to its content unless the row
    // states w:trHeight, which docx-preview writes inline and authoredDeclarations
    // keeps. A height read off the render would freeze every row at its preview size.

    // Borders go out per side in shorthand, so a side is either fully described
    // or absent — a lone `border-top-color` would mean nothing.
    for (const side of BORDER_SIDES) {
        const lineStyle = style.getPropertyValue(`border-${side}-style`);
        const width = style.getPropertyValue(`border-${side}-width`);

        if (!lineStyle || lineStyle == 'none' || !width || parseFloat(width) == 0) continue;

        declarations.push(
            `border-${side}:${width} ${lineStyle} ${style.getPropertyValue(`border-${side}-color`)}`
        );
    }

    // Text decoration goes out as the shorthand only: the content model reads
    // `element.style.textDecoration`, and the CSSOM serialises a shorthand only
    // when every component is set, so writing the longhands leaves it empty and
    // the underline vanishes on entering the editor.
    const line = style.textDecorationLine;
    const defaultLine = defaults.forTag(tag, 'text-decoration-line');

    if (line && line != 'none') {
        declarations.push(
            `text-decoration:${line} ${style.textDecorationStyle} ${style.textDecorationColor}`
        );
    } else if (line == 'none' && defaultLine && defaultLine != 'none') {
        // The tag draws one of its own — `<u>`, `<a>` — and the document does not.
        declarations.push('text-decoration:none');
    }

    return declarations;
};

/**
 * The declarations docx-preview wrote on the element itself, minus everything
 * the flattening derives. What survives is the few properties better authored
 * than computed — percentage table widths and picture sizes in points, which
 * `getComputedStyle` would freeze to the off-screen host's pixels.
 */
const authoredDeclarations = (element: Element): string[] => {
    const style = (element as HTMLElement).style;
    const declarations: string[] = [];
    const isRow = element.tagName == 'TR';

    for (const prop of Array.from(style)) {
        if (DERIVED_PROPS.has(prop) || DERIVED_PROPS.has(LOGICAL_ALIASES[prop])) continue;

        const value = style.getPropertyValue(prop);
        declarations.push(`${prop}:${isRow && prop == 'height' ? inPixels(value) : value}`);
    }

    return declarations;
};

const PX_PER_UNIT: Record<string, number> = { px: 1, pt: 4 / 3, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };

/**
 * The content model reads a row's height with `parseInt` and takes the number as px, so Word's
 * `w:trHeight`, which docx-preview writes in points, came out a quarter short.
 */
const inPixels = (value: string): string => {
    const match = /^(-?[\d.]+)([a-z]+)$/.exec(value.trim());
    const factor = match ? PX_PER_UNIT[match[2]] : undefined;

    return match && factor ? `${Math.round(Number(match[1]) * factor * 100) / 100}px` : value;
};

const COUNTER_CALL_RE = /counter\(\s*([\w-]+)\s*(?:,[^)]*)?\)/g;

/**
 * The list style each numbering counter should print in. docx-preview stamps a
 * level's own format onto every `counter()` in its text, including references to
 * a parent level, so "%1.%2)" renders "a.a)" where Word shows "1.a)". The format
 * a counter wants is the one from the level that owns it — named by that level's
 * `counter-increment`.
 */
const collectCounterFormats = (root: Element): Map<string, string> => {
    const formats = new Map<string, string>();

    for (const element of Array.from(root.querySelectorAll('*'))) {
        const before = window.getComputedStyle(element, '::before');
        const owned = /[\w-]+/.exec(before.counterIncrement)?.[0];

        if (!owned || formats.has(owned)) continue;

        COUNTER_CALL_RE.lastIndex = 0;
        for (let match; (match = COUNTER_CALL_RE.exec(before.content)) !== null; ) {
            if (match[1] != owned) continue;

            // `counter(x)` with the style left off means decimal, as in CSS.
            formats.set(owned, /,\s*([\w-]+)\s*\)$/.exec(match[0])?.[1] ?? 'decimal');
            break;
        }
    }

    return formats;
};

const withCounterFormats = (content: string, formats: Map<string, string>) =>
    content.replace(COUNTER_CALL_RE, (match, name: string) => {
        const format = formats.get(name);
        return format ? `counter(${name}, ${format})` : match;
    });

/**
 * A list level that has not started yet counts as 1, not 0. docx-preview only
 * increments the owning level, so an outline whose first item is at level 2
 * leaves level 1 at 0 and the marker renders "0.1". Word resolves an unstarted
 * level to `w:start` (1 by default) and never numbers an item 0, so lifting zero
 * to one reproduces Word; the just-incremented owning level is never lifted.
 */
const withStartedCounters = (scopes: CounterScopes): CounterScopes =>
    scopes.map((scope) => {
        const started: Record<string, number> = {};

        for (const [name, value] of Object.entries(scope)) started[name] = value || 1;

        return started;
    });

/**
 * Fonts Word draws bullets with. Their glyphs are private-use codepoints or
 * ordinary letters standing in for a shape (a Courier New "o" is a hollow circle).
 */
const SYMBOL_FONTS =
    /^(symbol|wingdings(\s?[23])?|webdings|marlett|courier new|segoe ui symbol)$/i;

/**
 * Word's bullet characters → the Unicode the editor's bullet schemes use. Keyed
 * by codepoint, since the same shape arrives under several fonts. An unmapped
 * private-use codepoint still becomes a bullet rather than a hollow box.
 */
const BULLET_GLYPHS: Record<number, string> = {
    0xf0a7: '▪', // Wingdings, small filled square — the most common
    0xf0b7: '•', // Symbol, bullet
    0xf0d8: '➢', // Wingdings, arrowhead
    0xf06c: '●', // Wingdings, filled circle
    0xf075: '◆', // Wingdings, diamond
    0xf0fc: '✓', // Wingdings "ü", check mark
    0xf0fb: '✗', // Wingdings "û", ballot X
    0xf0fe: '☑', // Wingdings "þ", ticked box
    0xf0fd: '☒', // Wingdings "ý", crossed box
    0xf06e: '■', // Wingdings, filled square
    0xf071: '❑', // Wingdings, shadowed square
    0xf076: '❖', // Wingdings, diamond with a cross
    0xf0e8: '➔', // Wingdings, arrow
    0xf0a8: '▫', // small hollow square
    0x00a7: '▪', // Symbol § as a square bullet
    0x00b7: '•', // Symbol · middle dot
    0x006f: '○', // Courier New "o", hollow circle
    0x002d: '–', // hyphen used as a dash bullet
    0x2014: '–', // em dash trimmed to an en dash
};

/**
 * A single Word bullet character as the Unicode the editor uses, or null when it
 * is not a bullet. Only a *single* character is considered, so a lower-alpha
 * "o)" is not mistaken for one. Shared with the numbering translator.
 */
export const wordBulletToUnicode = (glyph: string, fontName: string): string | null => {
    if (Array.from(glyph).length != 1) return null;

    const codePoint = glyph.codePointAt(0)!;
    const privateUse = codePoint >= 0xe000 && codePoint <= 0xf8ff;
    const primaryFont = (fontName.split(',')[0] ?? '').replace(/["']/g, '').trim();

    // A literal character only counts as a bullet when a bullet font drew it.
    if (!privateUse && !SYMBOL_FONTS.test(primaryFont)) return null;

    return BULLET_GLYPHS[codePoint] ?? (privateUse ? '•' : null);
};

/**
 * The marker with its bullet character translated, or null when it is not a
 * bullet. Surrounding whitespace (Word writes the gap as a tab) is kept.
 */
const translateBulletGlyph = (text: string, fontFamily: string): string | null => {
    const glyph = text.trim();
    const mapped = wordBulletToUnicode(glyph, fontFamily);

    return mapped ? text.replace(glyph, mapped) : null;
};

/**
 * The generated content on a numbered paragraph's `::before`, resolved to text.
 * Nothing for elements with no `::before`, which is most of them.
 */
const readMarker = (
    element: Element,
    style: CSSStyleDeclaration,
    scopes: CounterScopes,
    renderContentValue: ContentRenderer,
    counterFormats: Map<string, string>
): MarkerPlan | undefined => {
    const before = window.getComputedStyle(element, '::before');
    const content = before.content;

    if (!content || content == 'none' || content == 'normal') return undefined;

    const rendered = renderContentValue(
        withCounterFormats(content, counterFormats),
        element,
        withStartedCounters(scopes)
    );
    const image = before.backgroundImage;
    const hasImage = !!image && image != 'none';

    // A marker is either text or a bullet picture; an empty one is neither.
    if (!rendered?.trim() && !hasImage) return undefined;

    // Word draws bullets from Symbol/Wingdings, whose private-use glyphs render
    // as a hollow box with no such font; the editor's schemes are plain Unicode.
    const bullet = rendered ? translateBulletGlyph(rendered, before.fontFamily) : null;
    const text = bullet ?? rendered;

    // The marker inherits from the paragraph, so `declarations` holds only what
    // it changes (a translated bullet also drops the symbol font). `absolute` is
    // the same reading without the comparison, for the `<li>`, which inherits
    // nothing from the paragraph.
    const declarations: string[] = [];
    const absolute: string[] = [];

    for (const prop of MARKER_TEXT_PROPS) {
        if (bullet && prop == 'font-family') continue;

        const value = before.getPropertyValue(prop);
        if (!value) continue;

        const authored = `${prop}:${inPoints(prop, value)}`;

        absolute.push(authored);
        if (value != style.getPropertyValue(prop)) declarations.push(authored);
    }

    if (hasImage) {
        declarations.push('display:inline-block');
        for (const prop of MARKER_IMAGE_PROPS) {
            const value = before.getPropertyValue(prop);
            if (value) declarations.push(`${prop}:${value}`);
        }
    }

    const marginRight = before.getPropertyValue('margin-right');
    if (marginRight && parseFloat(marginRight) != 0) declarations.push(`margin-right:${marginRight}`);

    // Word writes the gap after a number as a tab or hard space; both survive
    // only when the span does not collapse whitespace.
    declarations.push('white-space:pre-wrap');

    return { text: text ?? ' ', declarations, absolute };
};

const planElement = (
    element: Element,
    style: CSSStyleDeclaration,
    parentStyle: StyleReader | null,
    scopes: CounterScopes,
    renderContentValue: ContentRenderer,
    counterFormats: Map<string, string>,
    defaults: DestinationDefaults
): ElementPlan => {
    const marker = readMarker(element, style, scopes, renderContentValue, counterFormats);
    const headingTag = headingTagOf(element);
    const pinned = [
        ...(headingTag ? HEADING_PINNED_PROPS : []),
        // The paragraph is about to become the child of an `<li>` carrying the
        // marker's format, so a property left to inheritance would come from the
        // marker. Word's numbers routinely differ in colour or size, so state them.
        ...(marker ? MARKER_TEXT_PROPS : []),
    ];

    const declarations = [
        ...declarationsFor(element, style, parentStyle, pinned, defaults),
        ...authoredDeclarations(element),
    ];

    const tag = element.tagName.toLowerCase();
    // A materialised marker replaces the one `display:list-item` would draw, so
    // the paragraph goes back to an ordinary block.
    const display = marker && style.display == 'list-item' ? 'block' : style.display;

    if (display && display != DEFAULT_DISPLAY[headingTag ?? tag]) {
        declarations.push(`display:${display}`);
    }

    return { declarations, marker, headingTag, listRef: listRefOf(element) };
};

/** Reads the whole subtree without touching it. */
const planSubtree = (
    root: Element,
    counterState: Map<Element, CounterScopes>,
    renderContentValue: ContentRenderer,
    defaults: DestinationDefaults,
    lifted: Set<Element>
): PlanMap => {
    const plans: PlanMap = new Map();
    const counterFormats = collectCounterFormats(root);

    const walk = (element: Element, parentStyle: StyleReader | null) => {
        const style = window.getComputedStyle(element);

        plans.set(
            element,
            planElement(
                element,
                style,
                // An element that ends up at the top level loses the wrapper it
                // was measured under, so compare it against what the editor hands it.
                lifted.has(element) ? defaults.inherited : parentStyle,
                counterState.get(element) ?? [],
                renderContentValue,
                counterFormats,
                defaults
            )
        );

        // An SVG shape is self-describing and its children answer to a different
        // set of properties; flattening inside would corrupt it.
        if (element.tagName.toLowerCase() == 'svg') return;

        for (const child of Array.from(element.children)) walk(child, style);
    };

    walk(root, window.getComputedStyle(root.parentElement ?? document.body));
    return plans;
};

/** Blocks whose empty form is a blank line in Word rather than nothing. */
const BLANK_LINE_TAGS = new Set(['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']);

/**
 * Whether a paragraph draws a blank line and nothing else. Only browser-collapsed
 * whitespace counts as blank; a non-breaking space or Word's tab is content that
 * draws a line of its own, and treating it as blank would turn one line into two.
 */
const isBlankLine = (el: HTMLElement) =>
    (el.textContent ?? '').replace(/[\t\n\r ]+/g, '') == '' &&
    !el.querySelector('br, img, svg, table, canvas, object');

/**
 * The element a blank line's break belongs in: the innermost run, so the line
 * takes that run's font and line-height. Word writes a blank line's height on the
 * run, not the paragraph, so a paragraph-level break would give it the wrong height.
 */
const blankLineTarget = (el: HTMLElement): HTMLElement => {
    let target: HTMLElement = el;

    while (target.lastElementChild) target = target.lastElementChild as HTMLElement;

    return target;
};

/**
 * Gives an empty paragraph a `<br>`, so it stays a blank line. Word spaces
 * documents with hundreds of blank paragraphs; docx-preview keeps them visible
 * with `min-height`, which the content model drops (not a kept block format),
 * taking every blank line with it. A `<br>` is what an empty line *is* here, so
 * it survives the model, a save/reload, and Backspace/Enter.
 */
const fillBlankLines = (root: Element) => {
    for (const el of Array.from(root.querySelectorAll<HTMLElement>('p, h1, h2, h3, h4, h5, h6'))) {
        if (!BLANK_LINE_TAGS.has(el.tagName.toLowerCase())) continue;
        if (!isBlankLine(el)) continue;

        blankLineTarget(el).appendChild(el.ownerDocument.createElement('br'));
    }
};

/** The last node that draws something, ignoring empty text. */
const lastDrawnNode = (el: Node): Node | null => {
    for (let node = el.lastChild; node; node = node.previousSibling) {
        if (node.nodeType == Node.TEXT_NODE) {
            if (node.textContent) return node;
            continue;
        }

        if (node.nodeType != Node.ELEMENT_NODE) continue;
        if ((node as Element).tagName == 'BR') return node;

        const inner = lastDrawnNode(node);
        if (inner) return inner;
    }

    return null;
};

/**
 * A line break that ends a paragraph opens a new, empty line in Word; in HTML a
 * trailing `<br>` draws nothing. A second break gives that line its height.
 */
const keepTrailingBreaks = (root: Element) => {
    for (const el of Array.from(root.querySelectorAll('p, h1, h2, h3, h4, h5, h6'))) {
        if (isBlankLine(el as HTMLElement)) continue;

        const last = lastDrawnNode(el);
        if (last?.nodeName != 'BR' || !el.textContent?.trim()) continue;

        last.parentNode?.insertBefore(el.ownerDocument.createElement('br'), last.nextSibling);
    }
};

const applyPlans = (root: Element, plans: PlanMap) => {
    const renames: [Element, ElementPlan][] = [];

    for (const [element, plan] of plans) {
        if (plan.marker) {
            const span = document.createElement('span');

            // Carries the marker's own format so the list-rebuild pass can put it
            // on the `<li>` before removing this span.
            span.setAttribute(MARKER_ATTR, plan.marker.absolute.join(';'));
            span.setAttribute('contenteditable', MARKER_EDITABLE);
            span.setAttribute('style', plan.marker.declarations.join(';'));
            span.textContent = plan.marker.text;
            element.insertBefore(span, element.firstChild);
        }

        if (plan.listRef) {
            element.setAttribute(LIST_ID_ATTR, plan.listRef.numId);
            element.setAttribute(LIST_LEVEL_ATTR, String(plan.listRef.level));
        }

        const css = plan.declarations.join(';');

        if (css) element.setAttribute('style', css);
        else element.removeAttribute('style');

        element.removeAttribute('class');

        if (plan.headingTag) renames.push([element, plan]);
    }

    // Done last: replacing an element detaches it, and the loop above still needs
    // the tree it planned against.
    for (const [element, plan] of renames) {
        const heading = document.createElement(plan.headingTag!);

        heading.setAttribute('style', plan.declarations.join(';'));
        // A heading can also be a list item (Word links outline levels to
        // Heading 1-9), so the list bookkeeping has to survive the rename.
        for (const name of [LIST_ID_ATTR, LIST_LEVEL_ATTR]) {
            const value = element.getAttribute(name);
            if (value != null) heading.setAttribute(name, value);
        }

        while (element.firstChild) heading.appendChild(element.firstChild);
        element.replaceWith(heading);
    }

    root.removeAttribute('class');
};

/**
 * Elements `extractContent` leaves at the top level of the result — the ones
 * that lose an ancestor (wrapper, section, usually the article) and its inherited
 * values. Mirrors `extractContent`'s own walk so the two cannot disagree.
 */
const liftedElements = (wrapper: Element): Set<Element> => {
    const lifted = new Set<Element>();

    for (const section of Array.from(wrapper.children)) {
        for (const child of Array.from(section.children)) {
            if (child.tagName.toLowerCase() != 'article') {
                lifted.add(child);
                continue;
            }

            // A multi-column article is kept whole, so it is the lifted one.
            if (/column-count/.test(child.getAttribute('style') ?? '')) lifted.add(child);
            else for (const block of Array.from(child.children)) lifted.add(block);
        }
    }

    return lifted;
};

/**
 * A page boundary between two sections. `contenteditable="false"` so the content
 * model carries it as an entity rather than dropping an attribute it has no
 * format for — the same mechanism the numbering markers use.
 */
const breakHtml = () =>
    `<div ${PAGE_BREAK_ATTR}="page" contenteditable="false" aria-hidden="true"></div>`;

const extractContent = (wrapper: Element): string => {
    const parts: string[] = [];

    for (const section of Array.from(wrapper.children)) {
        const before = parts.length;
        const sectionParts: string[] = [];

        for (const child of Array.from(section.children)) {
            if (child.tagName.toLowerCase() != 'article') {
                // Footnote and endnote lists sit next to the articles.
                sectionParts.push(child.outerHTML);
                continue;
            }

            // A multi-column section only stays multi-column with its container.
            if (/column-count/.test(child.getAttribute('style') ?? '')) {
                const div = document.createElement('div');

                div.setAttribute('style', child.getAttribute('style') ?? '');
                div.innerHTML = child.innerHTML;
                sectionParts.push(div.outerHTML);
                continue;
            }

            sectionParts.push(child.innerHTML);
        }

        // Every section after the first begins on a new page (the splitter only
        // ends a section on a forced break). Emitted only ahead of a section with
        // content, so an empty trailing section adds no blank page.
        if (before > 0 && sectionParts.some((part) => part.trim())) parts.push(breakHtml());

        parts.push(...sectionParts);
    }

    return parts.join('');
};

/**
 * Content Word lays out no space for. docx-preview renders three invisible things
 * as `display:none` — a vertical-merge cell's continuation rows, `w:vanish` text,
 * a `w:tblHidden` table. Left in place they come back visible (the content model
 * has no `display` for a cell or segment), and a stray merge placeholder shifts
 * every later cell a column right and overflows RoosterJS's rectangular grid.
 * Removed while the render is live, since `display` is computed.
 */
const dropHiddenContent = (root: Element) => {
    const walk = (element: Element) => {
        // An SVG's internals answer to a different set of properties and are
        // never Word content in their own right.
        if (element.tagName.toLowerCase() == 'svg') return;

        for (const child of Array.from(element.children)) {
            if (window.getComputedStyle(child).display == 'none') child.remove();
            else walk(child);
        }
    };

    walk(root);
};

/** Pictures Word stores as Windows metafiles, which no browser can decode. */
const dropUndisplayableImages = (root: Element, warnings: Set<string>) => {
    for (const image of Array.from(root.querySelectorAll('img'))) {
        if (!/^data:image\/(x-)?(emf|wmf)/i.test(image.getAttribute('src') ?? '')) continue;

        warnings.add(
            'Windows metafile pictures (EMF/WMF) cannot be shown in a browser; each keeps its ' +
                'space on the page as a blank area.'
        );
        image.remove();
    }
};

/** The browser's `smaller` step, which a `<sup>`/`<sub>` takes by default. */
const SCRIPT_SIZE_RATIO = 5 / 6;

/**
 * A superscript or subscript at the browser's own size drops the size the flatten pinned on it: the
 * content model reads a script run only while its font-size is `smaller`, and loses `<sup>` otherwise.
 */
const keepScriptDefaultSize = (root: Element) => {
    for (const script of Array.from(root.querySelectorAll<HTMLElement>('sup, sub'))) {
        if (!script.style.fontSize || !script.parentElement) continue;

        const own = parseFloat(getComputedStyle(script).fontSize);
        const parent = parseFloat(getComputedStyle(script.parentElement).fontSize);

        if (Math.abs(own - parent * SCRIPT_SIZE_RATIO) < 0.1) script.style.removeProperty('font-size');
    }
};

/** A transparent pixel, scaled to stand in for a picture the browser cannot draw. */
const BLANK_PICTURE =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

const BLOCK_TAGS = 'p, h1, h2, h3, h4, h5, h6';

/**
 * docx-preview frames inline pictures in a `<div>`, at which the HTML parser closes the paragraph.
 * The `<img>` takes the frame's place; a skipped metafile keeps its size as a blank picture.
 */
const unwrapInlinePictures = (root: Element) => {
    for (const frame of Array.from(root.querySelectorAll<HTMLElement>('div'))) {
        const style = frame.style;
        if (style.display != 'inline-block' || style.position != 'relative') continue;
        if (!frame.parentElement?.closest(BLOCK_TAGS)) continue;

        const children = Array.from(frame.children);
        if (children.length > 1 || children.some((child) => child.tagName != 'IMG')) continue;

        const image = (children[0] as HTMLImageElement | undefined) ?? document.createElement('img');

        if (!children.length) {
            image.src = BLANK_PICTURE;
            image.alt = 'Picture Word stored as a Windows metafile (not displayed)';
        }

        image.style.width ||= style.width;
        image.style.height ||= style.height;
        frame.replaceWith(image);
    }
};

/**
 * Character properties `w:docDefaults` contributes, all inherited. Character-level
 * only on purpose: `w:pPrDefault` is a default for the paragraph *box*, which a
 * rule matching `p` already expresses; only the run-level half is misplaced.
 */
const DOC_DEFAULT_CHARACTER_PROPS = new Set([
    'color',
    'direction',
    'font-family',
    'font-size',
    'font-style',
    'font-variant',
    'font-variant-caps',
    'font-weight',
    'letter-spacing',
    'text-decoration',
    'text-decoration-color',
    'text-decoration-line',
    'text-decoration-style',
    'text-transform',
    'word-spacing',
]);

/**
 * `.kvmb-docx span` — the one selector Word's run-level defaults render as, and
 * the only one this lifts declarations out of. Narrow on purpose: the same
 * `.<class> <tag>` shape is also how docx-preview writes its own defaults (e.g.
 * `.kvmb-docx a { color: inherit }`), which must not be lifted.
 */
const documentWideSelector = (className: string) =>
    new RegExp(`^\\.${className}\\s+span$`, 'i');

/**
 * Puts Word's document defaults back at the bottom of the cascade.
 * `w:docDefaults/w:rPrDefault` is the lowest character layer, but docx-preview
 * renders it as a rule on `span` that *matches the run itself*, beating any font
 * a paragraph style supplies by inheritance — so Century silently becomes
 * Calibri. The declarations are moved onto the document element instead (where a
 * default belongs); the rules keep their other declarations.
 */
const relaxDocumentDefaults = (
    styleHost: HTMLElement,
    className: string = WORD_RENDER_CLASS
) => {
    const isDocumentWide = documentWideSelector(className);
    const moved = new Map<string, string>();
    const split: string[] = [];

    for (const element of Array.from(styleHost.querySelectorAll('style'))) {
        let rules: CSSRule[];

        try {
            rules = Array.from(element.sheet?.cssRules ?? []);
        } catch {
            // A sheet the document cannot read is not one docx-preview wrote.
            continue;
        }

        for (const rule of rules) {
            if (!(rule instanceof CSSStyleRule)) continue;

            const parts = rule.selectorText.split(',').map((part) => part.trim());
            const wide = parts.filter((part) => isDocumentWide.test(part));

            if (!wide.length) continue;

            const taken = Array.from(rule.style).filter((prop) =>
                DOC_DEFAULT_CHARACTER_PROPS.has(prop)
            );

            if (!taken.length) continue;

            const rest = parts.filter((part) => !wide.includes(part));

            for (const prop of taken) moved.set(prop, rule.style.getPropertyValue(prop));

            if (!rest.length) {
                for (const prop of taken) rule.style.removeProperty(prop);
                continue;
            }

            // The rule also serves a named style: that half keeps everything,
            // only the document-wide half is split off minus what was lifted.
            const kept = Array.from(rule.style)
                .filter((prop) => !DOC_DEFAULT_CHARACTER_PROPS.has(prop))
                .map((prop) => `${prop}:${rule.style.getPropertyValue(prop)}`)
                .join(';');

            rule.selectorText = rest.join(', ');
            if (kept) split.push(`${wide.join(', ')}{${kept}}`);
        }
    }

    if (!moved.size && !split.length) return;

    const sheet = document.createElement('style');
    const defaults = Array.from(moved, ([prop, value]) => `${prop}:${value}`).join(';');

    // Appended last so it outranks docx-preview's own `.docx { color: black }`.
    sheet.textContent = `${split.join('')}${defaults ? `.${className}{${defaults}}` : ''}`;
    styleHost.appendChild(sheet);
};

/**
 * `w:rFonts` has four font slots and only one draws Latin text (`w:ascii`).
 * docx-preview flattens them into one CSS list, so a run naming only `w:eastAsia`
 * — which Word leaves in the paragraph's Latin font — comes out overriding it.
 * Which slot a name came from is only knowable in the package, so the East Asian
 * slot is stripped on the way in. Nothing is lost: docx-preview has no
 * per-character font selection, so it applied that font to everything anyway.
 */
const RFONTS_TAG = /<w:rFonts\b[^>]*\/?>/g;
const EAST_ASIA_ATTR = /\s+w:eastAsia="[^"]*"/g;

/** The parts a font slot can appear in. Anything else is copied through. */
const FONT_PARTS = ['word/document.xml', 'word/styles.xml', 'word/numbering.xml'];

const withoutEastAsianFontSlot = (
    parts: Record<string, Uint8Array>,
    decode: (data: Uint8Array) => string,
    encode: (text: string) => Uint8Array
): Record<string, Uint8Array> | null => {
    const patched: Record<string, Uint8Array> = { ...parts };
    let changed = false;

    for (const path of FONT_PARTS) {
        const part = parts[path];
        if (!part) continue;

        const source = decode(part);
        // Scoped to `w:rFonts`: `w:eastAsia` is also a `w:lang` attribute, where
        // it names a language, not a font.
        const rewritten = source.replace(RFONTS_TAG, (tag) => tag.replace(EAST_ASIA_ATTR, ''));

        if (rewritten == source) continue;

        patched[path] = encode(rewritten);
        changed = true;
    }

    return changed ? patched : null;
};

/**
 * The document with the non-Latin font slot removed. Returns the file unchanged
 * when it has none or is not a readable zip — reporting that is `renderAsync`'s job.
 */
const withWordFontSlots = async (file: Blob): Promise<Blob> => {
    try {
        const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');
        const patched = withoutEastAsianFontSlot(
            unzipSync(new Uint8Array(await file.arrayBuffer())),
            strFromU8,
            strToU8
        );

        // Stored, not deflated: read once by the render that follows.
        return patched ? new Blob([zipSync(patched, { level: 0 })]) : file;
    } catch {
        return file;
    }
};

/**
 * Converts a .docx file to HTML.
 *
 * @throws if the file is not a readable Word document (a .doc renamed to .docx
 *         is the usual cause).
 */
export const convertDocxToHtml = async (
    file: Blob,
    { layoutWidthPx = DEFAULT_LAYOUT_WIDTH_PX }: WordImportOptions = {}
): Promise<WordImportResult> => {
    // All large and only needed once someone imports a document.
    const [{ renderAsync }, { computeCounterState, renderContentValue }, source] =
        await Promise.all([
            import('docx-preview'),
            import('./engine/css-engine.js'),
            // Corrected on the way in: the font slots stop being distinguishable
            // once docx-preview flattens them.
            withWordFontSlots(file),
        ]);

    const warnings = new Set<string>();

    // Rendered so getComputedStyle can see the styles, just off-screen.
    // `visibility` and `display` are left alone: either would flatten onto the
    // content as the computed value of every element inside.
    const host = document.createElement('div');
    const styleHost = document.createElement('div');

    host.setAttribute('aria-hidden', 'true');
    host.style.cssText = `position:fixed;top:0;left:-${layoutWidthPx * 2}px;width:${layoutWidthPx}px;pointer-events:none;z-index:-1;`;

    document.body.append(host, styleHost);

    try {
        try {
            await renderAsync(source, host, styleHost, RENDER_OPTIONS);
        } catch (error) {
            throw new Error(
                error instanceof Error && /zip|signature|end of central/i.test(error.message)
                    ? 'This file could not be opened as a Word document. Save it as .docx in Word and try again.'
                    : 'This file is not a Word (.docx) document. Save it as .docx in Word and try again.'
            );
        }

        // Right away, before docx-preview measures its tab stops: a spaced run is wider than its letters alone.
        applyRunSpacing(host);
        const restorePageTokens = measurePageTokensAsNumbers(host);
        const restoreTabs = startTabsAsSpaces(host);

        // Before anything is read: docx-preview writes Word's document defaults
        // as a rule matching every run, reversing the OOXML cascade.
        relaxDocumentDefaults(styleHost, RENDER_OPTIONS.className!);

        // Word's cells have no top or bottom margin unless the document sets one;
        // docx-preview leaves the browser's 1px. First in the cascade, so any margin
        // the document does set (a table style, w:tcMar) still wins.
        const cellDefaults = document.createElement('style');
        cellDefaults.textContent = `.${RENDER_OPTIONS.className} :is(td, th) { padding-top: 0; padding-bottom: 0; }`;
        styleHost.prepend(cellDefaults);

        const wrapper = host.firstElementChild;

        if (!wrapper || !wrapper.childElementCount) {
            throw new Error('This Word document appears to be empty or damaged.');
        }


        // Before anything is measured: content Word draws no space for must not
        // be measured as though it did, and must never reach the content model.
        dropHiddenContent(wrapper);

        // A row's w:jc places the row in the table; docx-preview writes it as the row's text-align,
        // which every cell would inherit. Word aligns cell text by each paragraph's own w:jc only.
        for (const row of Array.from(wrapper.querySelectorAll<HTMLElement>('tr'))) row.style.removeProperty('text-align');

        // Also before measuring — an unresolved tab measures one em.
        await awaitTabStops(host);
        restorePageTokens();
        restoreTabs();

        // Numbering is drawn by CSS counters, which no DOM API reports resolved,
        // so simulate them over the rendered tree — reading reset/set/increment
        // from the element and its `::before`, where docx-preview puts them.
        const counterState = computeCounterState(wrapper, {
            getComputedStyle: (element: Element) => {
                const own = window.getComputedStyle(element);
                const before = window.getComputedStyle(element, '::before');

                const merge = (prop: string) =>
                    [own.getPropertyValue(prop), before.getPropertyValue(prop)]
                        .filter((value) => value && value != 'none')
                        .join(' ');

                return {
                    'counter-reset': merge('counter-reset'),
                    'counter-set': merge('counter-set'),
                    'counter-increment': merge('counter-increment'),
                };
            },
        });

        // Probe carries the editor's own class, so "matches the default, leave it
        // out" means the default the content will actually meet.
        const defaults = measureDestination(document);

        try {
            applyPlans(
                wrapper,
                planSubtree(
                    wrapper,
                    counterState,
                    renderContentValue,
                    defaults,
                    liftedElements(wrapper)
                )
            );
        } finally {
            defaults.dispose();
        }

        dropUndisplayableImages(wrapper, warnings);
        unwrapInlinePictures(wrapper);
        keepScriptDefaultSize(wrapper);

        // After the plans, so a paragraph that was empty only until its marker
        // was materialised is not called blank.
        fillBlankLines(wrapper);
        keepTrailingBreaks(wrapper);

        const html = extractContent(wrapper);

        if (!html.trim()) throw new Error('This Word document appears to be empty or damaged.');

        return { html, warnings: Array.from(warnings) };
    } finally {
        host.remove();
        styleHost.remove();
    }
};
