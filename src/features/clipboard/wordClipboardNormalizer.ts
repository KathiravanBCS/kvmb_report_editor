/*
 * Word clipboard normalization layer.
 *
 * Word puts its real numbering definitions in the clipboard's <style> block, as
 * `@list l0:level1 { ... }` rules, and tags each paragraph with `mso-list: l0
 * level1 lfo1`. RoosterJS reads three of those properties and drops the rest, so
 * by the time a pasted list reaches the content model its bullets, patterns,
 * start values and indentation are gone.
 *
 * This module reads the clipboard HTML directly and turns each Word list into an
 * OutlineScheme — the same representation the DOCX importer produces from
 * numbering.xml. Nothing here touches RoosterJS: it consumes an HTML string and
 * returns plain data, which wordPaste.ts then stamps onto the model with the
 * editor's existing stampOutlineScheme().
 *
 * The mapping to DOCX import is close to one-to-one:
 *
 *   w:numFmt            → mso-level-number-format
 *   w:lvlText           → mso-level-text
 *   w:start             → mso-level-start-at
 *   w:ind/@left,@hanging→ margin-left, text-indent
 *   w:rFonts            → font-family
 *
 * What the clipboard does not carry (paragraph styles behind a level, full
 * abstract/concrete numbering indirection) simply stays absent, and the caller
 * falls back to the editor's existing matchScheme().
 */
import { NumberingListType } from 'roosterjs-content-model-dom';

import { wordBulletToUnicode } from '../../export/word/importFromWord';

import { MAX_LEVELS, OUTLINE_SCHEMES } from '../numbering/multilevelNumbering';
import type {
    OutlineLevel,
    OutlineMarkerFormat,
    OutlineScheme,
} from '../numbering/multilevelNumbering';

/** Word's list id and level for one paragraph, from its `mso-list` declaration. */
export interface WordListRef {
    /** The list id, e.g. `l0`. */
    listId: string;
    /** Zero-based depth; Word writes `level1` for the top level. */
    level: number;
}

/** One `@list` rule's declarations, keyed by property name. */
type ListRule = Record<string, string>;

/* ── clipboard CSS ──────────────────────────────────────────────────────────── */

/*
 * Word's rules look like `@list l0:level1 { mso-level-number-format: ... }`, with
 * a plain `@list l0 { ... }` carrying list-wide defaults. The values can contain
 * quoted strings holding braces or semicolons ("%1." or a Wingdings glyph), so
 * the scan tracks quoting rather than splitting the text outright.
 */
const LIST_RULE_START = /@list\s+([A-Za-z0-9_-]+)(?::level(\d+))?\s*\{/gi;

/** The declaration block starting at `open`, honouring quoted values. */
const readBlock = (css: string, open: number): { body: string; end: number } | null => {
    let quote: string | null = null;

    for (let i = open; i < css.length; i++) {
        const char = css[i];

        if (quote) {
            if (char == '\\') i++;
            else if (char == quote) quote = null;
            continue;
        }

        if (char == '"' || char == "'") quote = char;
        else if (char == '}') return { body: css.slice(open + 1, i), end: i };
    }

    return null;
};

/** Splits a declaration block into properties, honouring quoted values. */
const readDeclarations = (body: string): ListRule => {
    const rule: ListRule = {};
    let quote: string | null = null;
    let start = 0;

    const take = (end: number) => {
        const text = body.slice(start, end).trim();
        start = end + 1;

        if (!text) return;

        const colon = text.indexOf(':');
        if (colon < 0) return;

        const name = text.slice(0, colon).trim().toLowerCase();
        const value = text.slice(colon + 1).trim();

        if (name && value) rule[name] = value;
    };

    for (let i = 0; i < body.length; i++) {
        const char = body[i];

        if (quote) {
            if (char == '\\') i++;
            else if (char == quote) quote = null;
            continue;
        }

        if (char == '"' || char == "'") quote = char;
        else if (char == ';') take(i);
    }

    take(body.length);

    return rule;
};

/** Every `@list` rule in the clipboard HTML, keyed `l0` and `l0:level1`. */
export const readListRules = (html: string): Map<string, ListRule> => {
    const rules = new Map<string, ListRule>();

    LIST_RULE_START.lastIndex = 0;

    for (let match = LIST_RULE_START.exec(html); match; match = LIST_RULE_START.exec(html)) {
        const block = readBlock(html, LIST_RULE_START.lastIndex - 1);
        if (!block) break;

        const [, listId, level] = match;
        const key = level ? `${listId}:level${level}` : listId;

        rules.set(key, readDeclarations(block.body));
        LIST_RULE_START.lastIndex = block.end + 1;
    }

    return rules;
};

/** The `mso-list` reference on a paragraph's style, e.g. `l0 level2 lfo1`. */
export const parseListRef = (msoList: string | null | undefined): WordListRef | null => {
    if (!msoList) return null;

    const text = msoList.trim();
    if (!text || text.toLowerCase() == 'ignore') return null;

    const match = /^([A-Za-z0-9_-]+)(?:\s+level(\d+))?/i.exec(text);
    if (!match) return null;

    const level = Number.parseInt(match[2] ?? '1', 10);

    return {
        listId: match[1],
        level: Number.isFinite(level) && level > 0 ? level - 1 : 0,
    };
};

/* ── lengths ────────────────────────────────────────────────────────────────── */

const INCHES: Record<string, number> = {
    in: 1,
    pt: 1 / 72,
    pc: 1 / 6,
    cm: 1 / 2.54,
    mm: 1 / 25.4,
    px: 1 / 96,
};

const round = (inches: number) => Math.round(inches * 1000) / 1000;

/** A CSS length in inches, or undefined when it is not one Word writes. */
export const toInches = (value: string | undefined): number | undefined => {
    if (!value) return undefined;

    const match = /^(-?(?:\d+\.?\d*|\.\d+))\s*(in|pt|pc|cm|mm|px)$/i.exec(value.trim());
    if (!match) return undefined;

    const number = Number.parseFloat(match[1]);
    if (!Number.isFinite(number)) return undefined;

    return round(number * INCHES[match[2].toLowerCase()]);
};

/*
 * Word states a level's geometry the same way the DOCX `w:ind` element does:
 * `margin-left` is where the text sits and a negative `text-indent` pulls the
 * marker back from it. The editor's OutlineLevel wants the two absolute
 * positions instead, which is exactly what geometryOf() derives on the import
 * side — indentAt is the marker, textIndent the text.
 */
const geometryOf = (rule: ListRule): Pick<OutlineLevel, 'indentAt' | 'textIndent'> => {
    const text = toInches(rule['margin-left']);
    if (text === undefined) return {};

    const hanging = toInches(rule['text-indent']) ?? 0;

    return { indentAt: round(text + Math.min(hanging, 0)), textIndent: text };
};

/* ── markers ────────────────────────────────────────────────────────────────── */

/*
 * Word's bullet glyphs arrive double-encoded.
 *
 * The clipboard declares `charset=utf-8`, but Word writes the symbol-font glyph
 * in `mso-level-text` as raw Windows-1252 bytes. Read as UTF-8 — which is what
 * the declared charset asks for — the Symbol bullet U+F0B7 arrives as the three
 * characters `ï‚·`: its bytes EF 82 B7 each taken as one Latin-1/CP1252
 * character. Every symbol bullet in the document is affected.
 *
 * The damage is exactly reversible, because the mapping from those bytes to
 * those characters is one-to-one: encode each character back to the byte it came
 * from, then decode the result as the UTF-8 it always was. A sequence that is
 * not valid UTF-8 is left alone, so text that merely looks like this is never
 * rewritten.
 */
const CP1252_FROM_UNICODE: Record<number, number> = {
    0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85,
    0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a,
    0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92,
    0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97,
    0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b, 0x0153: 0x9c,
    0x017e: 0x9e, 0x0178: 0x9f,
};

/** True once every character maps to a single byte, so the text can be bytes. */
const asBytes = (text: string): Uint8Array | null => {
    const bytes = new Uint8Array(text.length);

    for (let i = 0; i < text.length; i++) {
        const code = text.charCodeAt(i);
        const byte = CP1252_FROM_UNICODE[code] ?? code;

        if (byte > 0xff) return null;

        bytes[i] = byte;
    }

    return bytes;
};

const repairMojibake = (text: string): string => {
    // Nothing above Latin-1 means nothing was mis-decoded.
    if (!/[-ÿŒœŠšŸŽžƒˆ˜–—‘-„†‡•…‰‹›€™]/.test(text)) {
        return text;
    }

    const bytes = asBytes(text);
    if (!bytes) return text;

    try {
        const decoded = new TextDecoder('utf-8', { fatal: true }).decode(bytes);

        return decoded.length < text.length ? decoded : text;
    } catch {
        // Not UTF-8 after all: the characters meant themselves.
        return text;
    }
};

/** `mso-level-number-format` as the editor's numbering type. */
const NUMBER_FORMATS: Record<string, number> = {
    decimal: NumberingListType.Decimal,
    'decimal-leading-zero': NumberingListType.Decimal,
    'alpha-lower': NumberingListType.LowerAlpha,
    'alpha-upper': NumberingListType.UpperAlpha,
    'roman-lower': NumberingListType.LowerRoman,
    'roman-upper': NumberingListType.UpperRoman,
};

/** Formats that are ordered but have no editor equivalent; treated as decimal. */
const ORDERED_FALLBACK = new Set(['ordinal', 'ordinal-text', 'cardinal-text', 'chosung']);

const unquote = (value: string | undefined): string => {
    if (!value) return '';

    const text = value.trim();
    const quoted = /^"(.*)"$/s.exec(text) ?? /^'(.*)'$/s.exec(text);

    return (quoted ? quoted[1] : text).replace(/\\(?=.)/g, '');
};

/**
 * Word writes a level's marker text with the counter as `%1`…`%9`, the same
 * placeholder the editor's own patterns use, so the text carries over as-is once
 * it is unquoted. A level with no `mso-level-text` gets the plain counter.
 */
const patternFor = (rule: ListRule, depth: number): string => {
    // A pattern can carry literal text around the counter — a dash, a bracket, a
    // non-breaking space — which reaches us mis-decoded the same way a bullet does.
    const text = repairMojibake(unquote(rule['mso-level-text']));

    return text || `%${depth + 1}.`;
};

const FONT_STACK = /^\s*"?([^",]+)"?/;

/*
 * Word writes a theme or hint placeholder where a level inherits its font
 * rather than naming one. These are not typefaces, and stamping one on the
 * marker makes the browser fall back to a font nobody chose.
 */
const PLACEHOLDER_FONTS = new Set(['default', 'auto', 'inherit', 'initial', 'none']);

/*
 * Word states a level's character formatting under whichever spelling the
 * property came from. `font-family` and `font-size` are only written when the
 * level names a font outright; where the level inherits one from the paragraph
 * — which is the common case — the same value arrives as `mso-ascii-font-family`
 * or `mso-ansi-font-size`. Reading only the plain spellings leaves most levels
 * with no marker format at all, and the marker then renders in whatever the
 * formatHolder happened to pick up, which is what makes a list's numbers change
 * size and typeface partway down.
 */
const FONT_FAMILY_KEYS = [
    'font-family',
    'mso-ascii-font-family',
    'mso-hansi-font-family',
    'mso-bidi-font-family',
    'mso-fareast-font-family',
];

const FONT_SIZE_KEYS = ['font-size', 'mso-ansi-font-size', 'mso-bidi-font-size'];

const firstOf = (rule: ListRule, keys: string[]): string | undefined => {
    for (const key of keys) {
        const value = rule[key]?.trim();
        if (value) return value;
    }

    return undefined;
};

const markerFormatFor = (rule: ListRule): OutlineMarkerFormat | undefined => {
    const marker: Partial<OutlineMarkerFormat> = {};

    const font = FONT_STACK.exec(firstOf(rule, FONT_FAMILY_KEYS) ?? '')?.[1]?.trim();
    if (font && !PLACEHOLDER_FONTS.has(font.toLowerCase()) && !/^(?:major|minor)-/i.test(font)) {
        marker.fontFamily = font;
    }

    const size = firstOf(rule, FONT_SIZE_KEYS);
    if (size) marker.fontSize = size;

    const color = rule['color'];
    if (color && color != 'auto' && color != 'windowtext') marker.textColor = color;

    const weight = rule['font-weight'] ?? rule['mso-ansi-font-weight'];
    if (weight == 'bold' || weight == '700') marker.fontWeight = 'bold';

    if ((rule['font-style'] ?? rule['mso-ansi-font-style']) == 'italic') marker.italic = true;

    return Object.keys(marker).length ? (marker as OutlineMarkerFormat) : undefined;
};

/**
 * One `@list` level as an OutlineLevel. Mirrors readLevel() on the DOCX import
 * side: a bullet keeps its glyph and drops the symbol font that drew it, and a
 * number keeps its format, pattern and start value.
 */
const readLevel = (
    rule: ListRule,
    depth: number,
    rendered?: ListRule
): OutlineLevel => {
    const format = (rule['mso-level-number-format'] ?? 'decimal').toLowerCase();
    const geometry = geometryOf(rule);

    /*
     * The declaration wins where Word made one; the rendered marker fills in
     * everything the definition left to inheritance. Merging the rules rather
     * than the results keeps that precedence in one place and lets a single
     * property — a size, say — come from the marker while the font still comes
     * from the definition.
     */
    const marker = markerFormatFor(rendered ? { ...rendered, ...rule } : rule);

    if (format == 'bullet') {
        // The glyph reaches us as UTF-8 read through Windows-1252; until that is
        // undone it is three characters, and no bullet is one of those.
        const text = repairMojibake(unquote(rule['mso-level-text']).trim());
        const font = marker?.fontFamily ?? '';
        const translated = wordBulletToUnicode(text, font);

        /*
         * A translated glyph is already the Unicode the editor renders, so the
         * symbol font that encoded it would only corrupt it. An untranslated one
         * keeps its font, since that is what makes it legible.
         */
        if (translated && marker) delete marker.fontFamily;

        return {
            type: 'bullet',
            bullet: translated ?? text ?? '•',
            ...geometry,
            ...(marker && Object.keys(marker).length ? { marker } : {}),
        };
    }

    const numbering = NUMBER_FORMATS[format];
    const start = Number.parseInt(rule['mso-level-start-at'] ?? '', 10);

    return {
        type: 'number',
        numbering:
            numbering ??
            (ORDERED_FALLBACK.has(format) ? NumberingListType.Decimal : NumberingListType.Decimal),
        pattern: patternFor(rule, depth),
        ...(Number.isFinite(start) ? { startAt: start } : {}),
        ...geometry,
        ...(marker ? { marker } : {}),
    };
};

/* ── rendered markers ───────────────────────────────────────────────────────── */

/*
 * What Word actually drew, as opposed to what its `@list` rules declare.
 *
 * The `@list` block is a numbering *definition*, and a level only states a font
 * or a size there when the definition overrides one. Everything a level inherits
 * from the paragraph style behind it — which in a real document is most of it —
 * is absent. In the sample this module was built against, only 12 of 63 level
 * rules carried any size at all.
 *
 * Word does, however, paint the marker into the fragment for display, inside a
 * `[if !supportLists]` conditional:
 *
 *   <span style='font-size:15.0pt;font-family:"Century",serif'>
 *     <span style='mso-list:Ignore'>1.1<span style='font:7.0pt "Times New Roman"'>…</span></span>
 *   </span>
 *
 * The outer span carries the marker's real character formatting, and the
 * paragraph it sits in says which list and level it belongs to. So the rendered
 * markers are a complete, per-level record of how the numbers actually looked —
 * the same information `w:rPr` carries on the DOCX side, which the clipboard's
 * CSS simply does not reproduce.
 *
 * These are read as a *fallback*: an explicit declaration in the `@list` rule is
 * still the stronger statement and wins. Only the first marker seen at a given
 * list and depth is kept, since later ones may carry a local override the author
 * applied to one item rather than the level's own formatting.
 */
/*
 * The marker does not always sit directly inside the paragraph: Word wraps it in
 * whatever inline run the item begins with — a `<span>` for a styled item, an
 * `<a>` for a table-of-contents entry. Anything between the paragraph and the
 * conditional is therefore skipped, as long as it is only opening inline tags;
 * a nested block would mean the conditional belongs to a different paragraph.
 */
const MARKER_BLOCK =
    /<(p|h[1-6])\b([^>]*)>((?:\s|<\/?(?:span|a|b|i|u|strong|em|font)\b[^>]*>)*)(?:<!\[if\s*!supportLists\]>|<!--\s*\[if\s*!supportLists\]\s*-->)([\s\S]*?)(?:<!\[endif\]>|<!--\s*\[endif\]\s*-->)/gi;

const STYLE_ATTR = /style\s*=\s*(?:"([^"]*)"|'([^']*)')/i;

/** The `style` attribute of the outermost span in a marker's markup. */
const OUTER_SPAN = /<span\b([^>]*)>/i;

/** Word's marker spacer run; never the marker's own formatting. */
const SPACER_FONT = /^\s*[\d.]+pt\b/;

const declarationsOf = (styleText: string): ListRule =>
    readDeclarations(styleText);

/** The last `<span>` opened in a marker's lead-in, if it is still open. */
const lastOpenSpan = (lead: string): RegExpExecArray | null => {
    const opens = [...lead.matchAll(/<span\b([^>]*)>/gi)];
    const closes = (lead.match(/<\/span\b/gi) ?? []).length;

    return opens.length > closes ? (opens[opens.length - 1] as RegExpExecArray) : null;
};

/**
 * Marker formatting per list and depth, keyed `l0:2`, read from the fragment's
 * rendered markers. Returns an empty map for clipboard HTML with none.
 */
export const readRenderedMarkerFormats = (html: string): Map<string, ListRule> => {
    const found = new Map<string, ListRule>();

    MARKER_BLOCK.lastIndex = 0;

    for (let match = MARKER_BLOCK.exec(html); match; match = MARKER_BLOCK.exec(html)) {
        const [, , attrs, lead, markup] = match;

        const paragraphStyle = STYLE_ATTR.exec(attrs);
        const ref = parseListRef(
            declarationsOf(paragraphStyle?.[1] ?? paragraphStyle?.[2] ?? '')['mso-list']
        );

        if (!ref) continue;

        const key = `${ref.listId}:${ref.level}`;
        if (found.has(key)) continue;

        /*
         * The span carrying the marker's formatting is the one the marker is
         * actually inside: normally the first inside the conditional, but for an
         * item whose run opened before it, the last one opened outside.
         */
        const span = OUTER_SPAN.exec(markup) ?? lastOpenSpan(lead);
        if (!span) continue;

        const spanStyle = STYLE_ATTR.exec(span[1]);
        const rule = declarationsOf(spanStyle?.[1] ?? spanStyle?.[2] ?? '');

        /*
         * The nested `font:7.0pt "Times New Roman"` run is the gap Word puts
         * between the marker and the text, not the marker. It only ever appears
         * on the inner span, but a shorthand that reached the outer one would
         * misreport the marker's size, so it is dropped.
         */
        if (SPACER_FONT.test(rule['font'] ?? '')) delete rule['font'];

        if (Object.keys(rule).length) found.set(key, rule);
    }

    return found;
};

/* ── schemes ────────────────────────────────────────────────────────────────── */

/** Repeats the deepest declared level out to the editor's nine, as import does. */
const padLevels = (levels: OutlineLevel[]): OutlineLevel[] => {
    const padded = levels.slice(0, MAX_LEVELS);
    const last = padded[padded.length - 1] ?? {
        type: 'number' as const,
        numbering: NumberingListType.Decimal,
        pattern: '%1.',
    };

    while (padded.length < MAX_LEVELS) padded.push({ ...last });

    return padded;
};

/*
 * The same gallery test the DOCX importer applies: only the first three levels'
 * markers are compared, so a Word list that reads like a built-in scheme adopts
 * its id and its name shows up in the ribbon. Anything else keeps a definition
 * of its own.
 */
const markerSignature = (levels: OutlineLevel[]) =>
    JSON.stringify(
        levels
            .slice(0, 3)
            .map((level) => [level.type, level.numbering ?? null, level.pattern ?? level.bullet])
    );

/*
 * A gallery id is not just a label: the ribbon reads it back, and re-applying a
 * scheme by id replaces the list's definition with the gallery's — geometry
 * included. So an id may only be adopted when the gallery scheme would also lay
 * the list out where Word put it. A gallery scheme states no geometry of its
 * own, taking the editor's default quarter-inch staircase, which is only right
 * for a Word list that happens to use those same positions. Anything else —
 * notably the near-flat outlines common in legal and report styles — keeps its
 * own definition, so nothing downstream can silently restyle it.
 */
const LEVEL_STEP_INCHES = 0.25;
const POSITION_TOLERANCE_INCHES = 0.02;

const matchesDefaultGeometry = (levels: OutlineLevel[]): boolean =>
    levels.slice(0, 3).every((level, depth) => {
        const marker = level.indentAt;
        const text = level.textIndent;

        // A level that states no geometry cannot contradict the default.
        if (marker === undefined && text === undefined) return true;

        const expectedMarker = LEVEL_STEP_INCHES * (depth + 1);

        return (
            Math.abs((marker ?? expectedMarker) - expectedMarker) <= POSITION_TOLERANCE_INCHES &&
            Math.abs((text ?? expectedMarker + LEVEL_STEP_INCHES) - (expectedMarker + LEVEL_STEP_INCHES)) <=
                POSITION_TOLERANCE_INCHES
        );
    });

const galleryIdFor = (levels: OutlineLevel[]): string | undefined => {
    if (!matchesDefaultGeometry(levels)) return undefined;

    return OUTLINE_SCHEMES.find(
        (scheme) => markerSignature(scheme.levels) == markerSignature(levels)
    )?.id;
};

const previewOf = (levels: OutlineLevel[]) =>
    levels
        .slice(0, 3)
        .map((level) => (level.type == 'bullet' ? (level.bullet ?? '•') : (level.pattern ?? '')))
        .join('   ');

/**
 * A level carries real information when Word said what kind of marker it is.
 * Levels that only inherited geometry are not evidence of a numbering
 * definition, and a list made only of those is left to the caller's fallback.
 */
const isDeclared = (rule: ListRule | undefined): boolean =>
    !!rule && ('mso-level-number-format' in rule || 'mso-level-text' in rule);

export interface NormalizedWordList {
    /** Word's list id, as it appears in `mso-list`. */
    listId: string;
    scheme: OutlineScheme;
    /** Levels Word actually declared, before padding. */
    declaredLevels: number;
}

export interface NormalizedWordDocument {
    /** Normalized lists by Word list id. Empty when the clipboard had none. */
    lists: Map<string, NormalizedWordList>;
}

/**
 * Word's clipboard HTML as normalized list definitions. Lists whose levels carry
 * no marker information are omitted, so the caller can tell "Word said nothing"
 * from "Word said this" and only then fall back to guessing.
 */
export const normalizeWordClipboard = (
    html: string | null | undefined
): NormalizedWordDocument => {
    const lists = new Map<string, NormalizedWordList>();

    if (!html) return { lists };

    const rules = readListRules(html);
    if (!rules.size) return { lists };

    /* How the markers actually rendered, for the levels the CSS left implicit. */
    const rendered = readRenderedMarkerFormats(html);

    /* Group the level rules under their list id, keeping the list-wide defaults. */
    const byList = new Map<string, { defaults: ListRule; levels: Map<number, ListRule> }>();

    for (const [key, rule] of rules) {
        const [listId, level] = key.split(':level');
        const entry = byList.get(listId) ?? { defaults: {}, levels: new Map() };

        if (level === undefined) Object.assign(entry.defaults, rule);
        else {
            const depth = Number.parseInt(level, 10) - 1;
            if (depth >= 0) entry.levels.set(depth, rule);
        }

        byList.set(listId, entry);
    }

    let generated = 0;

    for (const [listId, { defaults, levels }] of byList) {
        const depths = Array.from(levels.keys()).sort((a, b) => a - b);
        if (!depths.length) continue;

        const deepest = depths[depths.length - 1];
        const declared: OutlineLevel[] = [];
        let hasDeclaration = false;

        for (let depth = 0; depth <= Math.min(deepest, MAX_LEVELS - 1); depth++) {
            const rule = levels.get(depth);

            hasDeclaration = hasDeclaration || isDeclared(rule);
            declared.push(
                readLevel({ ...defaults, ...rule }, depth, rendered.get(`${listId}:${depth}`))
            );
        }

        /* Word named the list but never said what its markers are. */
        if (!hasDeclaration) continue;

        const padded = padLevels(declared);
        const galleryId = galleryIdFor(padded);

        lists.set(listId, {
            listId,
            declaredLevels: declared.length,
            scheme: {
                id: galleryId ?? `word-paste-${(generated += 1)}`,
                label: galleryId
                    ? OUTLINE_SCHEMES.find((scheme) => scheme.id == galleryId)!.label
                    : 'Pasted list',
                category: padded[0].type == 'bullet' ? 'bullet' : 'number',
                preview: previewOf(padded),
                levels: padded,
            },
        });
    }

    return { lists };
};
