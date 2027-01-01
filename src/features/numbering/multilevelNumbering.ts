/*
 * Multilevel numbering for Word-style ordered lists.
 * Keeps the outline scheme and markers in sync.
 */
import {
    ChangeSource,
    ListMetadataDefinition,
    NumberingListType,
    OrderedListStyleMap,
    UnorderedListStyleMap,
    getAutoListStyleType,
    getFirstSelectedListItem,
    getOrderedListNumberStr,
    isElementOfType,
    isNodeOfType,
    mutateBlock,
    normalizeContentModel,
    updateListMetadata,
} from 'roosterjs-content-model-dom';
import { findListItemsInSameThread, setListType } from 'roosterjs-content-model-api';

import { advance, instanceOf, restartOf } from './listInstance';
import type { ListRestart } from './listInstance';

import type {
    ContentModelListItemFormat,
    ContentModelListItemLevelFormat,
    ContentModelSegmentFormat,
    EditorPlugin,
    FormatApplier,
    FormatParser,
    IEditor,
    ListMetadataFormat,
    MetadataApplier,
    ModelToDomContext,
    PluginEvent,
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelListItem,
    ShallowMutableContentModelListItem,
} from 'roosterjs-content-model-types';

type OutlineLevelKind = 'number' | 'bullet';

export type OutlineMarkerFormat = Pick<
    ContentModelSegmentFormat,
    'fontFamily' | 'fontSize' | 'textColor' | 'fontWeight' | 'italic'
>;

export interface OutlineLevel {
    type: OutlineLevelKind;
    numbering?: number;
    pattern?: string;
    minimumDigits?: number;
    startAt?: number;
    bullet?: string;
    indentAt?: number;
    textIndent?: number;
    marker?: OutlineMarkerFormat;
    headingLevel?: number;
}

export type OutlineCategory = 'number' | 'bullet' | 'mixed';

export interface OutlineScheme {
    id: string;
    label: string;
    category: OutlineCategory;
    preview: string;
    levels: OutlineLevel[];
}

export const MAX_LEVELS = 9;

const { Decimal, LowerAlpha, UpperAlpha, LowerRoman, UpperRoman } = NumberingListType;

const num = (
    numbering: number,
    pattern: string,
    extra?: Omit<OutlineLevel, 'type' | 'numbering' | 'pattern'>
): OutlineLevel => ({ type: 'number', numbering, pattern, ...extra });

const bullet = (glyph: string): OutlineLevel => ({ type: 'bullet', bullet: glyph });

const FLUSH_TEXT_INCHES = 1;

const levels = (table: OutlineLevel[]): OutlineLevel[] => {
    if (table.length != MAX_LEVELS) {
        throw new Error(`An outline scheme must define all ${MAX_LEVELS} levels`);
    }
    return table;
};

const cumulative = (depth: number, suffix: string) =>
    Array.from({ length: depth + 1 }, (_, i) => `%${i + 1}`).join('.') + suffix;

const byDepth = (make: (depth: number) => OutlineLevel) =>
    levels(Array.from({ length: MAX_LEVELS }, (_, depth) => make(depth)));

const bullets = (glyphs: string[]) =>
    byDepth((depth) => bullet(glyphs[depth % glyphs.length]));

export const OUTLINE_SCHEMES: OutlineScheme[] = [
    {
        id: 'decimal',
        label: 'Decimal outline',
        category: 'number',
        preview: '1   1.1   1.1.1',
        levels: byDepth((depth) => num(Decimal, cumulative(depth, ''))),
    },
    {
        id: 'decimalFlush',
        label: 'Decimal, flush left',
        category: 'number',
        preview: '1   1.1   1.1.1  (no indent)',
        levels: byDepth((depth) =>
            num(Decimal, cumulative(depth, ''), { indentAt: 0, textIndent: FLUSH_TEXT_INCHES })
        ),
    },
    {
        id: 'legal',
        label: 'Legal',
        category: 'number',
        preview: '1.   1.1.   1.1.1.',
        levels: byDepth((depth) => num(Decimal, cumulative(depth, '.'))),
    },
    {
        id: 'decimalDotted',
        label: 'Decimal, dotted top level',
        category: 'number',
        preview: '1.   1.1   1.1.1',
        levels: byDepth((depth) => num(Decimal, depth == 0 ? '%1.' : cumulative(depth, ''))),
    },
    {
        id: 'decimalAlphaRoman',
        label: 'Number / letter / roman',
        category: 'number',
        preview: '1.   a.   i.',
        levels: levels([
            num(Decimal, '%1.'),
            num(LowerAlpha, '%2.'),
            num(LowerRoman, '%3.'),
            num(Decimal, '(%4)'),
            num(LowerAlpha, '(%5)'),
            num(LowerRoman, '(%6)'),
            num(Decimal, '%7.'),
            num(LowerAlpha, '%8.'),
            num(LowerRoman, '%9.'),
        ]),
    },
    {
        id: 'numberAlphaRoman',
        label: 'Number / letter / roman, parenthesised',
        category: 'number',
        preview: '1)   a)   i)',
        levels: levels([
            num(Decimal, '%1)'),
            num(LowerAlpha, '%2)'),
            num(LowerRoman, '%3)'),
            num(Decimal, '(%4)'),
            num(LowerAlpha, '(%5)'),
            num(LowerRoman, '(%6)'),
            num(Decimal, '%7.'),
            num(LowerAlpha, '%8.'),
            num(LowerRoman, '%9.'),
        ]),
    },
    {
        id: 'parenthesised',
        label: 'Parenthesised',
        category: 'number',
        preview: '(1)   (a)   (i)',
        levels: levels([
            num(Decimal, '(%1)'),
            num(LowerAlpha, '(%2)'),
            num(LowerRoman, '(%3)'),
            num(UpperAlpha, '(%4)'),
            num(UpperRoman, '(%5)'),
            num(Decimal, '%6.'),
            num(LowerAlpha, '%7.'),
            num(LowerRoman, '%8.'),
            num(UpperAlpha, '%9.'),
        ]),
    },
    {
        id: 'romanOutline',
        label: 'Roman outline',
        category: 'number',
        preview: 'I.   A.   1.',
        levels: levels([
            num(UpperRoman, '%1.'),
            num(UpperAlpha, '%2.'),
            num(Decimal, '%3.'),
            num(LowerAlpha, '%4)'),
            num(Decimal, '(%5)'),
            num(LowerAlpha, '(%6)'),
            num(LowerRoman, '(%7)'),
            num(LowerAlpha, '(%8)'),
            num(LowerRoman, '(%9)'),
        ]),
    },
    {
        id: 'chapter',
        label: 'Chapter',
        category: 'number',
        preview: 'Chapter 1   1.1   1.1.1',
        levels: byDepth((depth) =>
            num(Decimal, depth == 0 ? 'Chapter %1' : cumulative(depth, ''))
        ),
    },
    {
        id: 'article',
        label: 'Article / Section',
        category: 'number',
        preview: 'Article I.   Section 1.01   (a)',
        levels: levels([
            num(UpperRoman, 'Article %1.'),
            num(Decimal, 'Section %1:d.%2', { minimumDigits: 2 }),
            num(LowerAlpha, '(%3)'),
            num(LowerRoman, '(%4)'),
            num(Decimal, '%5)'),
            num(LowerAlpha, '%6)'),
            num(LowerRoman, '%7)'),
            num(LowerAlpha, '%8.'),
            num(LowerRoman, '%9.'),
        ]),
    },
    {
        id: 'headingNumbers',
        label: 'Heading numbers',
        category: 'number',
        preview: '1  Heading 1   1.1  Heading 2',
        levels: byDepth((depth) =>
            num(Decimal, cumulative(depth, ''), {
                headingLevel: depth + 1,
                indentAt: 0,
                textIndent: FLUSH_TEXT_INCHES,
            })
        ),
    },
    {
        id: 'bulletSimple',
        label: 'Bullet hierarchy',
        category: 'bullet',
        preview: '•   ○   ▪',
        levels: bullets(['•', '○', '▪', '▫', '■', '□', '◆', '◇', '–']),
    },
    {
        id: 'bulletArrow',
        label: 'Arrow / diamond bullets',
        category: 'bullet',
        preview: '◆   ➢   ▪',
        levels: bullets(['◆', '➢', '▪', '•', '○', '▫', '»', '–', '—']),
    },

    {
        id: 'numberBulletMixed',
        label: 'Number / bullet',
        category: 'mixed',
        preview: '1.   •   a.',
        levels: levels([
            num(Decimal, '%1.'),
            bullet('•'),
            num(LowerAlpha, '%3.'),
            bullet('▪'),
            num(LowerRoman, '%5.'),
            bullet('○'),
            num(Decimal, '(%7)'),
            bullet('◆'),
            num(LowerAlpha, '(%9)'),
        ]),
    },
    {
        id: 'romanBulletMixed',
        label: 'Roman / bullet',
        category: 'mixed',
        preview: 'I.   ◆   1.',
        levels: levels([
            num(UpperRoman, '%1.'),
            bullet('◆'),
            num(Decimal, '%3.'),
            bullet('○'),
            num(LowerAlpha, '%5.'),
            bullet('▪'),
            num(Decimal, '(%7)'),
            bullet('»'),
            num(LowerAlpha, '(%9)'),
        ]),
    },
    {
        id: 'bulletNumberMixed',
        label: 'Bullet / number',
        category: 'mixed',
        preview: '•   1.   ○',
        levels: levels([
            bullet('•'),
            num(Decimal, '%2.'),
            bullet('○'),
            num(UpperAlpha, '%4.'),
            bullet('▪'),
            num(LowerRoman, '%6.'),
            bullet('▫'),
            num(LowerAlpha, '%8.'),
            bullet('–'),
        ]),
    },
];

const findOutlineScheme = (id: string | undefined | null): OutlineScheme | undefined =>
    id ? OUTLINE_SCHEMES.find((scheme) => scheme.id == id) : undefined;

const PLACEHOLDER = /%([1-9])(?::([daAiI]))?/g;

const OVERRIDES: Record<string, number> = {
    d: NumberingListType.Decimal,
    a: NumberingListType.LowerAlpha,
    A: NumberingListType.UpperAlpha,
    i: NumberingListType.LowerRoman,
    I: NumberingListType.UpperRoman,
};

const at = (scheme: OutlineScheme, depth: number) =>
    scheme.levels[Math.min(depth, scheme.levels.length - 1)];

export const renderOutlineMarker = (
    scheme: OutlineScheme,
    depth: number,
    counts: number[]
): string => {
    const own = at(scheme, depth);

    if (own.type == 'bullet') {
        return own.bullet ?? '•';
    }

    return (own.pattern ?? '').replace(
        PLACEHOLDER,
        (_, digit: string, override: string | undefined) => {
            const index = Number(digit) - 1;
            const level = at(scheme, index);
            const raw = counts[index];
            const numbering = override
                ? OVERRIDES[override]
                : level.type == 'number'
                  ? (level.numbering ?? NumberingListType.Decimal)
                  : NumberingListType.Decimal;

            const text = getOrderedListNumberStr(numbering, raw > 0 ? raw : 1);

            return level.minimumDigits ? text.padStart(level.minimumDigits, '0') : text;
        }
    );
};

const LEVEL_STEP_INCHES = 0.25;

const round = (inches: number) => Math.round(inches * 1000) / 1000;

interface OutlineGeometry {
    marker: number;
    text: number;
}

export const outlineGeometry = (scheme: OutlineScheme, depth: number): OutlineGeometry => {
    const level = at(scheme, depth);
    const marker = level.indentAt ?? LEVEL_STEP_INCHES * (depth + 1);

    return {
        marker,
        text: level.textIndent ?? marker + LEVEL_STEP_INCHES,
    };
};

const MAX_HEADING_LEVEL = 6;

const outlineHeadingTag = (scheme: OutlineScheme, depth: number): string | null => {
    const level = at(scheme, depth).headingLevel;

    return level ? `h${Math.min(level, MAX_HEADING_LEVEL)}` : null;
};

const toCssString = (text: string) =>
    `"${text.replace(/\\/g, '\\\\').replace(/"/g, '\\"')} "`;

const OUTLINE_KEY = 'kvmbOutline';
const OUTLINE_DEF_KEY = 'kvmbOutlineDef';

type OutlineMetadata = ListMetadataFormat & {
    [OUTLINE_KEY]?: string;
    [OUTLINE_DEF_KEY]?: OutlineScheme;
};

const isUsableDefinition = (value: unknown): value is OutlineScheme => {
    const scheme = value as OutlineScheme | undefined;

    return (
        !!scheme &&
        Array.isArray(scheme.levels) &&
        scheme.levels.length > 0 &&
        scheme.levels.every((level) => level?.type == 'number' || level?.type == 'bullet')
    );
};

const readScheme = (
    metadata: ListMetadataFormat | null | undefined
): OutlineScheme | undefined => {
    const stored = metadata as OutlineMetadata | null | undefined;

    if (isUsableDefinition(stored?.[OUTLINE_DEF_KEY])) return stored[OUTLINE_DEF_KEY];

    return findOutlineScheme(stored?.[OUTLINE_KEY]);
};

const parseMetadata = (editingInfo: string | undefined): ListMetadataFormat | null => {
    try {
        return editingInfo ? JSON.parse(editingInfo) : null;
    } catch {
        return null;
    }
};

/**
 * The scheme governing the level being written, and the depth its own root sits
 * at in the node stack.
 *
 * A document may nest one Word numbering definition inside another — a "1.1.1"
 * outline whose items carry a lettered sub-list, say. Each definition brings its
 * own indents, so the one that applies is the *nearest* enclosing list that
 * declares a scheme, not the outermost. Reading the stack from the inside out
 * also gives the depth that scheme starts at, which is what turns an absolute
 * Word indent into an offset from the right parent.
 */
const schemeInScope = (
    context: ModelToDomContext,
    metadata: ListMetadataFormat | null
): { scheme: OutlineScheme; rootIndex: number } | undefined => {
    const { nodeStack, currentLevel } = context.listFormat;

    // nodeStack[0] is the container the list sits in, so real levels start at 1.
    for (let index = Math.min(currentLevel + 1, nodeStack.length - 1); index >= 1; index--) {
        const scheme = readScheme(parseMetadata(nodeStack[index]?.dataset?.editingInfo));
        if (scheme) return { scheme, rootIndex: index };
    }

    const own = readScheme(metadata);

    return own ? { scheme: own, rootIndex: Math.max(currentLevel + 1, 1) } : undefined;
};

const TEMPLATE_PLACEHOLDER = /\$\{(\w+)\}/;

const isPerItemStyle = (styleType: number, listType: 'OL' | 'UL') => {
    const style = listType == 'OL' ? OrderedListStyleMap[styleType] : UnorderedListStyleMap[styleType];

    return (style?.indexOf('"') ?? -1) >= 0;
};

const getListStyleValue = (listType: 'OL' | 'UL', styleType: number, listNumber?: number) => {
    if (listType != 'OL') {
        return UnorderedListStyleMap[styleType];
    }

    const template = OrderedListStyleMap[styleType];

    return template
        ? template.replace(
              TEMPLATE_PLACEHOLDER,
              getOrderedListNumberStr(styleType, listNumber ?? 1)
          )
        : undefined;
};

/**
 * Sequence counters for one model-to-DOM pass, keyed by list INSTANCE.
 *
 * This is render-pass scratch state, not the source of truth — §48. The
 * authority is the document itself: the instance attribute on each <ol> says
 * which sequence an item belongs to, its position among its siblings says where
 * in that sequence it falls, and the scheme says what a number at that level
 * looks like. Everything here is rederived from those three on every write, so
 * losing it costs nothing and nothing can drift out of step with the document.
 *
 * It exists only so that one pass over a document can carry a counter across the
 * many <ol> fragments Word split a single outline into. The counters restart
 * with each pass, which is exactly right: the whole point is that the numbers
 * are a function of the current document, so an edit anywhere is reflected the
 * next time the affected lists are written.
 */
interface PassState {
    counts: Map<string, number[]>;
}

const passStates = new WeakMap<object, PassState>();

const stateFor = (context: ModelToDomContext): PassState => {
    let state = passStates.get(context);

    if (!state) {
        state = { counts: new Map() };
        passStates.set(context, state);
    }

    return state;
};

/**
 * The instance governing the level being written, read from the <ol> chain that
 * RoosterJS has already built in the DOM.
 *
 * Read from the stack rather than remembered, so it is always the instance of
 * the list actually being written — including after an edit has moved an item
 * between lists.
 */
const instanceInScope = (
    context: ModelToDomContext
): { id: string; restart?: ListRestart } | undefined => {
    const { nodeStack, currentLevel } = context.listFormat;

    for (let index = Math.min(currentLevel + 1, nodeStack.length - 1); index >= 1; index--) {
        const node = nodeStack[index]?.node;

        if (node && isNodeOfType(node, 'ELEMENT_NODE')) {
            const id = instanceOf(node as Element);
            if (id) return { id, restart: restartOf(node as Element) };
        }
    }

    return undefined;
};

/**
 * Where a level of a given instance begins.
 *
 * The instance's own restart wins over the definition's start, for the same
 * reason it does at import: w:startOverride is specific to this sequence, while
 * w:start describes every list built from the definition.
 */
export const startAtFor = (scheme: OutlineScheme, level: number): number =>
    at(scheme, level).startAt ?? 1;

/**
 * The number this item takes, as a path from the outline root.
 *
 * One counter per instance means the sequence survives whatever interrupted it —
 * a table, a picture, a heading — because the fragment after the interruption
 * carries the same instance and therefore finds the same counter. Two lists that
 * merely look alike carry different instances and never meet.
 */
const nextInSequence = (
    context: ModelToDomContext,
    instance: { id: string; restart?: ListRestart },
    scheme: OutlineScheme,
    level: number,
    struck = false
): number[] => {
    const state = stateFor(context);
    const { restart } = instance;
    const first = !state.counts.has(instance.id);
    // A restarted sequence takes the numbers above the level it restarts (the ones the user set, else the sequence
    // it split from), and only its first item takes the value.
    const above = restart?.values?.slice(0, restart.level) ?? (restart ? (state.counts.get(restart.from) ?? []).slice(0, restart.level) : []);
    const counts = state.counts.get(instance.id) ?? above;
    const before = [...counts];

    state.counts.set(instance.id, counts);

    const path = advance(counts, level, (depth) =>
        first && restart && depth == restart.level ? restart.value : startAtFor(scheme, depth)
    );

    // A struck item takes its number but leaves the sequence where it was.
    if (struck) {
        counts.splice(0, counts.length, ...before);
        if (first) state.counts.delete(instance.id);
    }

    return path;
};

/**
 * Marks a list item removed pending review (a tracked deletion of the whole
 * item, set by a host extension). Like Word, it keeps showing the number it had
 * while the items after it renumber as if it were already gone.
 */
export interface StruckListItemFormat {
    kvmbStruckItem?: boolean;
}

const isStruck = (format: ContentModelListItemFormat) =>
    !!(format as StruckListItemFormat).kvmbStruckItem;

/** The number a struck item in a browser-numbered list was given in its place. */
interface StruckMarkerFormat {
    kvmbStruckMarker?: string;
    /** That number once taken back: the reused <li> still shows it until outlineMarkerApplier clears it. */
    kvmbStaleMarker?: string;
}

const KEYWORD_TYPES: Record<string, number> = {
    decimal: Decimal,
    'lower-alpha': LowerAlpha,
    'lower-latin': LowerAlpha,
    'upper-alpha': UpperAlpha,
    'upper-latin': UpperAlpha,
    'lower-roman': LowerRoman,
    'upper-roman': UpperRoman,
};

const outlineListItemApplier: MetadataApplier<
    ListMetadataFormat,
    ContentModelListItemFormat
> = {
    metadataDefinition: ListMetadataDefinition,
    applierFunction: (metadata, format, context) => {
        const { currentLevel: depth, nodeStack, threadItemCounts } = context.listFormat;

        if (depth < 0) return;

        const listType = nodeStack[depth + 1]?.listType ?? 'OL';
        const inScope = schemeInScope(context, metadata);
        const struck = isStruck(format);

        // The thread counter already counted this item; a struck one gives its count back once numbered.
        const releaseThreadCount = () => {
            if (struck && threadItemCounts[depth] > 0) threadItemCounts[depth]--;
        };

        if (inScope) {
            // Levels count from the scheme's own root: a nested definition starts
            // again at its level 0, whatever depth it sits at in the document.
            const level = Math.max(0, depth - (inScope.rootIndex - 1));

            /*
             * Every item is numbered the same way, imported or typed: advance
             * the counter of the sequence this item belongs to, then render that
             * number through the level's own pattern.
             *
             * `threadItemCounts` cannot be used for an outline, because it counts
             * within one list THREAD and a Word outline is rarely one thread — a
             * table, a picture or a plain paragraph ends the run and the document
             * continues the same outline in a fresh <ol>, where the thread counts
             * have restarted. The instance counter spans those fragments, because
             * the instance is recorded on each of them.
             *
             * Nothing is pinned: insert a line in the middle and everything below
             * it renumbers on the next write, exactly as it would in Word.
             */
            const instance = instanceInScope(context);

            if (instance) {
                const path = nextInSequence(context, instance, inScope.scheme, level, struck);

                format.listStyleType = toCssString(
                    renderOutlineMarker(inScope.scheme, level, path)
                );
                releaseThreadCount();
                return;
            }

            /*
             * A list the editor itself created carries a scheme but no instance;
             * it is a single <ol>, so the thread counts describe it exactly. They
             * count from 1 regardless of the level's start value, so the start is
             * folded in here — the instance path above has it already, applied by
             * advance().
             */
            const counted = inScope.scheme.levels.map((_, depth) =>
                threadItemCounts[depth] > 0
                    ? threadItemCounts[depth] + startAtFor(inScope.scheme, depth) - 1
                    : threadItemCounts[depth]
            );

            format.listStyleType = toCssString(
                renderOutlineMarker(inScope.scheme, level, counted)
            );
            releaseThreadCount();
            return;
        }

        const styleType = getAutoListStyleType(listType, metadata ?? {}, depth);
        const struckFormat = format as StruckMarkerFormat;

        // Taken back once the item is no longer struck, without touching a marker the item had of its own.
        if (struckFormat.kvmbStruckMarker && format.listStyleType == struckFormat.kvmbStruckMarker) {
            delete format.listStyleType;
            struckFormat.kvmbStaleMarker = struckFormat.kvmbStruckMarker;
        }
        delete struckFormat.kvmbStruckMarker;

        if (styleType !== undefined && isPerItemStyle(styleType, listType)) {
            format.listStyleType = getListStyleValue(listType, styleType, threadItemCounts[depth]);
        } else if (struck && listType == 'OL') {
            // The browser's counter skips a struck item (outlineMarkerApplier), so it states its own number.
            const type = styleType ?? KEYWORD_TYPES[nodeStack[depth + 1]?.format?.listStyleType ?? ''] ?? Decimal;

            format.listStyleType = `"${getOrderedListNumberStr(type, threadItemCounts[depth])}. "`;
            struckFormat.kvmbStruckMarker = format.listStyleType;
        } else if (styleType !== undefined) {
            delete format.listStyleType;
        }

        releaseThreadCount();
    },
};

const outlineListLevelApplier: MetadataApplier<
    ListMetadataFormat,
    ContentModelListItemLevelFormat
> = {
    metadataDefinition: ListMetadataDefinition,
    applierFunction: (metadata, format, context) => {
        const { currentLevel: depth, nodeStack, threadItemCounts } = context.listFormat;

        if (depth < 0) return;

        const listType = nodeStack[depth + 1]?.listType ?? 'OL';

        const inScope = schemeInScope(context, metadata);

        if (inScope) {
            delete format.listStyleType;

            const { scheme: outline, rootIndex } = inScope;
            const level = Math.max(0, depth - (rootIndex - 1));

            // Word states a level's indent absolutely, from the page margin. A
            // nested <ol> sits inside its parent's content box, so the offset is
            // expressed against wherever that parent put its text — and at the
            // scheme's own root there is no such parent to subtract, even when
            // the list is nested inside another definition's item.
            const { marker, text } = outlineGeometry(outline, level);
            const parent = level > 0 ? outlineGeometry(outline, level - 1).text : 0;

            format.marginLeft = `${round(marker - parent)}in`;
            format.paddingLeft = `${round(text - marker)}in`;
            return;
        }

        const styleType = getAutoListStyleType(listType, metadata ?? {}, depth);

        if (styleType !== undefined) {
            if (isPerItemStyle(styleType, listType)) {
                delete format.listStyleType;
            } else {
                const count = threadItemCounts[depth];
                const value = getListStyleValue(listType, styleType, count > 0 ? count : 1);

                if (value) {
                    format.listStyleType = value;
                }
            }
        }
    },
};

/*
 * Word draws a numbered paragraph's marker LEFT-ALIGNED at the level's own
 * indent and tabs the text across to the text indent, so every marker in a level
 * stands in one column however wide its numbers grow and the hanging gap between
 * number and text is Word's, not a single space.
 *
 * A CSS `::marker` cannot draw that. `list-style-position: outside` places the
 * marker box against the item's content edge, RIGHT-aligned against it, so
 * "1.1" and "1.1.10" end together instead of starting together and the gap
 * collapses to whatever the marker string ends with. On an imported document
 * whose hanging indent is half an inch, every number ends up hard against its
 * own text and no two levels line up — which is exactly what Word did not do.
 *
 * The marker is therefore painted by the stylesheet instead, as a `::before` in
 * the item's first line that hangs into the gap — see styles/report-editor.css. The
 * applier below hands that rule the two things CSS cannot read for itself: the
 * marker text, which is already a CSS string, and the width of the gap, which
 * is the list's own padding.
 *
 * `list-style-type` is still written to the item exactly as before. It stays the
 * record of what the item shows: the DOCX exporter reads each marker back out of
 * that inline declaration, and markup rendered without the editor's stylesheet
 * still numbers itself, only in the browser's own place rather than Word's.
 */
export const MARKER_TEXT_VAR = '--kvmb-marker';
export const MARKER_GAP_VAR = '--kvmb-marker-gap';

/** Whether a `list-style-type` is a rendered marker rather than a CSS keyword. */
const isMarkerString = (value: string | undefined): value is string =>
    !!value && /^\s*["']/.test(value);

/**
 * The width of the hanging gap this item's level reserves — its list's own
 * padding, which `outlineListLevelApplier` has already written by the time an
 * item is handled (handleListItem builds the <ol> chain before touching the
 * <li>).
 *
 * Nothing when the level hangs nothing. A level whose text indent equals its
 * marker indent has no gap to draw the number in: Word runs the number INTO the
 * text there, and painting it at a zero-width offset would stack it on top of
 * the first word. Those levels keep the browser's own marker, which is what
 * they have always used.
 */
const hangingGapOf = (li: HTMLElement): string | undefined => {
    const gap = (li.parentElement as HTMLElement | null)?.style.paddingLeft;

    return gap && Number.parseFloat(gap) > 0 ? gap : undefined;
};

/*
 * The holder's font, for a marker painted inside the item's first paragraph. RoosterJS writes
 * a bold or italic holder as a <b>/<i> around the item's children, which the marker never sees.
 * handleListItem runs `segment` appliers on the <li> with that holder; on spans this one does nothing.
 */
const markerFontVars = (format: ContentModelSegmentFormat): [string, string | undefined][] => {
    const { kvmbMarkerFontWeight, kvmbMarkerItalic } = format as MarkerOnlyFormat;
    const italic = kvmbMarkerItalic ?? format.italic;

    return [
        ['--kvmb-marker-font-family', format.fontFamily],
        ['--kvmb-marker-font-size', format.fontSize],
        ['--kvmb-marker-font-weight', kvmbMarkerFontWeight ?? format.fontWeight],
        ['--kvmb-marker-font-style', italic === undefined ? undefined : italic ? 'italic' : 'normal'],
        ['--kvmb-marker-color', format.textColor],
    ];
};

const MARKER_FONT_VAR_NAMES = markerFontVars({}).map(([name]) => name);

const markerFontApplier: FormatApplier<ContentModelSegmentFormat> = (format, element) => {
    if (element.tagName != 'LI') return;

    for (const [name, value] of markerFontVars(format)) {
        if (value) element.style.setProperty(name, value);
        else element.style.removeProperty(name);
    }
};

/*
 * The marker's own weight and slant, read back from the saved <li>. Nothing else in the markup holds them,
 * so a reopened document drew a bold number plain until its first edit. Kept on the item's format, since
 * RoosterJS strips a key of its own from the format holder; the reconcile takes over at that edit.
 */
const SAVED_MARKER_VARS = ['--kvmb-marker-font-weight', '--kvmb-marker-font-style'];

interface SavedMarkerFormat {
    kvmbSavedMarkerVars?: [string, string][];
}

const markerFontParser: FormatParser<ContentModelListItemFormat> = (format, element) => {
    const saved = SAVED_MARKER_VARS.map((name): [string, string] => [
        name,
        element.style.getPropertyValue(name).trim(),
    ]).filter(([, value]) => !!value);

    if (saved.length) (format as SavedMarkerFormat).kvmbSavedMarkerVars = saved;
};

export const MULTILEVEL_DOM_TO_MODEL_OPTIONS = {
    additionalFormatParsers: {
        listItemElement: [markerFontParser],
    },
};

const outlineMarkerApplier: FormatApplier<ContentModelListItemFormat> = (format, element) => {
    const gap = isMarkerString(format.listStyleType) ? hangingGapOf(element) : undefined;

    // A struck item must not advance the browser's own counter either; cleared on a reused <li>.
    if (isStruck(format)) element.style.setProperty('counter-increment', 'list-item 0');
    else if (element.style.counterIncrement) element.style.removeProperty('counter-increment');

    const stale = (format as StruckMarkerFormat).kvmbStaleMarker;
    if (stale) {
        if (!format.listStyleType) element.style.removeProperty('list-style-type');
        delete (format as StruckMarkerFormat).kvmbStaleMarker;
    }

    /*
     * Cleared rather than left alone when there is nothing to paint: <li>
     * elements are cached and reused, so an item that is outdented out of an
     * outline, or moved to a level that hangs nothing, would otherwise go on
     * showing the marker it used to have.
     */
    if (gap) {
        element.style.setProperty(MARKER_TEXT_VAR, format.listStyleType as string);
        element.style.setProperty(MARKER_GAP_VAR, gap);
        for (const [name, value] of (format as SavedMarkerFormat).kvmbSavedMarkerVars ?? []) {
            if (!element.style.getPropertyValue(name)) element.style.setProperty(name, value);
        }
    } else {
        element.style.removeProperty(MARKER_TEXT_VAR);
        element.style.removeProperty(MARKER_GAP_VAR);
        MARKER_FONT_VAR_NAMES.forEach((name) => element.style.removeProperty(name));
    }
};

export const MULTILEVEL_MODEL_TO_DOM_OPTIONS = {
    metadataAppliers: {
        listItem: outlineListItemApplier,
        listLevel: outlineListLevelApplier,
    },
    // Runs after the metadata applier has chosen the marker, and after the list
    // level applier has written the geometry it hangs in — see handleListItem,
    // which orders it that way.
    additionalFormatAppliers: {
        segment: [markerFontApplier],
        listItemElement: [outlineMarkerApplier],
    },
};

const HEADING_FONT_SIZES: Record<string, string> = {
    h1: '2em',
    h2: '1.5em',
    h3: '1.17em',
    h4: '1em',
    h5: '0.83em',
    h6: '0.67em',
};

const applyHeadingLevels = (
    item: ReadonlyContentModelListItem,
    scheme: OutlineScheme | undefined
): boolean => {
    const depth = item.levels.length - 1;
    if (depth < 0) return false;

    const tag = scheme ? outlineHeadingTag(scheme, depth) : null;
    let changed = false;
    let numbered = true;

    for (const block of item.blocks) {
        if (block.blockType != 'Paragraph') continue;

        // Only the paragraph that carries the number is the heading; the ones after it are body text.
        const isFirst = numbered;
        numbered = false;

        const current = block.decorator?.tagName ?? null;
        const isHeading = !!current && /^h[1-6]$/.test(current);

        if (tag && !isFirst) {
            if (isHeading) {
                delete mutateBlock(block).decorator;
                changed = true;
            }
        } else if (tag) {
            if (current == tag) continue;

            mutateBlock(block).decorator = {
                tagName: tag,
                format: { fontWeight: 'bold', fontSize: HEADING_FONT_SIZES[tag] },
            };
            mutateBlock(block).segments.forEach((segment) => {
                delete segment.format.fontSize;
                delete segment.format.fontWeight;
            });
            changed = true;
        } else if (isHeading) {
            delete mutateBlock(block).decorator;
            changed = true;
        }
    }

    return changed;
};

const MARKER_FORMAT_KEYS: (keyof OutlineMarkerFormat)[] = [
    'fontFamily',
    'fontSize',
    'textColor',
    'fontWeight',
    'italic',
];

/*
 * A level's marker weight and slant, kept off the holder's own fontWeight/italic. The holder is
 * the implicit format of the item's text, and RoosterJS paints a holder's bold or italic only as
 * a <b>/<i> the text never ends up inside: a bold marker there made the text's own bold match
 * the implicit format and never be written, so Bold on an outline item did nothing visible.
 * Only markerFontVars reads these, for the painted marker.
 */
interface MarkerOnlyFormat {
    kvmbMarkerFontWeight?: string;
    kvmbMarkerItalic?: boolean;
}

const MARKER_ONLY_KEYS: Partial<Record<keyof OutlineMarkerFormat, keyof MarkerOnlyFormat>> = {
    fontWeight: 'kvmbMarkerFontWeight',
    italic: 'kvmbMarkerItalic',
};

/*
 * How a property renders when nothing has set it. Only the properties whose
 * absence is itself a visible state need one: an unset weight renders normal
 * and an unset italic renders upright, whereas an unset font size or family
 * inherits something this code cannot name and must be left to the holder.
 */
const IMPLICIT_DEFAULTS: Partial<Record<keyof OutlineMarkerFormat, string | boolean>> = {
    fontWeight: 'normal',
    italic: false,
};

/**
 * Gives the item's own text an explicit value for every property the marker is
 * about to set on the format holder.
 *
 * RoosterJS applies the holder to the <li> — which is what paints `::marker` —
 * but also STACKS it as the implicit format for the item's content
 * (handleListItem: applyFormat then stackFormat). A property that matches the
 * implicit format is the property that never gets written, so a 28pt bold
 * marker would otherwise render the heading text 28pt bold too, and clearing
 * the marker later would take the text's formatting with it.
 *
 * Pinning the text's current value first keeps the two independent: the marker
 * styles the number, and the text keeps whatever it already had.
 */
const pinSegmentFormat = (
    item: ReadonlyContentModelListItem,
    keys: (keyof OutlineMarkerFormat)[]
): boolean => {
    let changed = false;

    for (const block of item.blocks) {
        if (block.blockType != 'Paragraph') continue;

        // A heading's decorator already states the size and weight for its
        // segments, so pinning there would freeze the heading's own styling.
        const decorated = !!block.decorator;

        /*
         * Worked out against the readonly model first, and written only if
         * there is anything to write.
         *
         * `mutateBlock` drops the block's cached element, and a paragraph with
         * no cached element is one RoosterJS rebuilds from scratch on the next
         * model-to-DOM write. Reaching for it just to read the segments made
         * every list paragraph in the document a new element on every edit —
         * the geometry cache is keyed on the element, so the layout pass then
         * had to re-measure them all as well.
         */
        const pending: { index: number; key: keyof OutlineMarkerFormat; value: unknown }[] = [];

        block.segments.forEach((segment, index) => {
            for (const key of keys) {
                if (decorated && (key == 'fontSize' || key == 'fontWeight')) continue;
                if (segment.format[key] !== undefined) continue;

                /*
                 * What the text renders as today. Usually that is the holder's
                 * own value, but a property the holder never set still has a
                 * real rendered value — unstyled text is not bold and not
                 * italic — and leaving it unpinned is exactly how a bold marker
                 * used to drag the text bold along with it.
                 */
                const inherited = item.formatHolder.format[key] ?? IMPLICIT_DEFAULTS[key];

                if (inherited === undefined) continue;

                pending.push({ index, key, value: inherited });
            }
        });

        if (pending.length == 0) continue;

        const segments = mutateBlock(block).segments;

        for (const { index, key, value } of pending) {
            segments[index].format[key] = value as never;
        }

        changed = true;
    }

    return changed;
};

/**
 * Forces the item's paragraphs to rebuild on the next write instead of
 * reusing their cached element verbatim, which skips re-applying a
 * segment's own colour against the holder's new value.
 */
const invalidateItemParagraphs = (item: ReadonlyContentModelListItem): void => {
    for (const block of item.blocks) {
        if (block.blockType == 'Paragraph') mutateBlock(block);
    }
};

/** What every one of the item's segments agrees a property is, or undefined if they disagree or none carry it. */
const ownSegmentValue = (
    item: ReadonlyContentModelListItem,
    key: keyof OutlineMarkerFormat
): unknown => {
    let found: unknown;

    for (const block of item.blocks) {
        if (block.blockType != 'Paragraph') continue;

        for (const segment of block.segments) {
            const value = segment.format[key];
            if (value === undefined) continue;
            if (found === undefined) found = value;
            else if (found !== value) return undefined;
        }
    }

    return found;
};

/**
 * Pushes the level's marker style onto the list item's format holder, which is
 * what paints `::marker`.
 *
 * A key the level does NOT define falls back to the item's own text (e.g. a
 * colour Word put on the list item) rather than clearing outright, and any
 * such change invalidates the item's paragraphs so they re-render against it.
 */
const applyMarkerFormat = (
    item: ReadonlyContentModelListItem,
    scheme: OutlineScheme | undefined
): boolean => {
    const depth = item.levels.length - 1;
    if (depth < 0 || !scheme) return false;

    const marker = at(scheme, depth).marker;
    const format = item.formatHolder.format as Record<string, unknown>;
    // From here the holder states the marker's font, so what was read from the saved markup is dropped.
    delete (item.format as SavedMarkerFormat).kvmbSavedMarkerVars;

    // Only the keys the marker actually sets can shadow the text, and only
    // those need pinning; doing it for the rest would freeze formatting the
    // user still expects to inherit.
    const declared = MARKER_FORMAT_KEYS.filter(
        (key) => marker?.[key] !== undefined && !MARKER_ONLY_KEYS[key]
    );

    let changed = declared.length > 0 && pinSegmentFormat(item, declared);

    for (const key of MARKER_FORMAT_KEYS) {
        const value = marker?.[key];
        const own = MARKER_ONLY_KEYS[key];

        // The marker's own key only: the text never sees it, so nothing to invalidate.
        if (own) {
            if (format[own] === value) continue;

            if (value === undefined) delete (mutateBlock(item).formatHolder.format as MarkerOnlyFormat)[own];
            else (mutateBlock(item).formatHolder.format as Record<string, unknown>)[own] = value;

            changed = true;
            continue;
        }

        if (value === undefined) {
            if (format[key] === undefined) continue;

            const fallback = ownSegmentValue(item, key);

            if (fallback === undefined) delete mutateBlock(item).formatHolder.format[key];
            else if (format[key] === fallback) continue;
            else mutateBlock(item).formatHolder.format[key] = fallback as never;

            invalidateItemParagraphs(item);
            changed = true;
            continue;
        }

        if (format[key] === value) continue;

        mutateBlock(item).formatHolder.format[key] = value as never;
        invalidateItemParagraphs(item);
        changed = true;
    }

    return changed;
};

export const stampOutlineScheme = (
    item: ShallowMutableContentModelListItem,
    scheme: string | OutlineScheme | null
) => {
    const custom = typeof scheme == 'string' || scheme == null ? undefined : scheme;
    const schemeId = typeof scheme == 'string' ? scheme : (custom?.id ?? null);
    const resolved = custom ?? findOutlineScheme(schemeId);

    /*
     * The scheme decides each depth's list type. An outline is carried on OL
     * because that is what holds a counter, but a depth the scheme draws with a
     * bullet has nothing to count, and forcing it to OL turns a pasted or
     * imported bullet into a number.
     */
    if (schemeId) {
        item.levels.forEach((each, depth) => {
            each.listType = resolved && at(resolved, depth).type == 'bullet' ? 'UL' : 'OL';
        });
    }

    const level = item.levels[0];
    if (!level) return;

    updateListMetadata(level, (metadata) => {
        const next: OutlineMetadata = { ...metadata };

        if (schemeId) {
            next[OUTLINE_KEY] = schemeId;
            delete next.orderedStyleType;
            next.applyListStyleFromLevel = true;

            if (custom) next[OUTLINE_DEF_KEY] = custom;
            else delete next[OUTLINE_DEF_KEY];
        } else {
            delete next[OUTLINE_KEY];
            delete next[OUTLINE_DEF_KEY];
        }

        return next;
    });

    if (schemeId) {
        level.dataset[OUTLINE_KEY] = schemeId;
    } else {
        delete level.dataset[OUTLINE_KEY];
    }

    applyHeadingLevels(item, resolved);
    applyMarkerFormat(item, resolved);
};

export const setMultilevelNumbering = (editor: IEditor, schemeId: string | null) => {
    editor.focus();

    editor.formatContentModel(
        (model) => {
            let listItem = getFirstSelectedListItem(model);

            if (!listItem || listItem.levels[0]?.listType != 'OL') {
                if (!setListType(model, 'OL')) return false;

                listItem = getFirstSelectedListItem(model);
            }

            if (!listItem) return false;

            findListItemsInSameThread(model, listItem).forEach((item) => {
                stampOutlineScheme(mutateBlock(item), schemeId);
            });

            normalizeContentModel(model);

            return true;
        },
        { apiName: 'setMultilevelNumbering' }
    );
};

/*
 * Input types that cannot change an outline, and so do not need a reconcile.
 *
 * Reconciling means a formatContentModel: a DOM-to-model parse of the whole
 * document, a walk of every list item in it, and — whenever the walk changes
 * anything — a model-to-DOM write of the lot. Running that on `insertText` put
 * all of it on the critical path of every keystroke; profiling continuous
 * typing on a 40-page document showed the parse and write dominating, and with
 * a write came a full pagination settle as well.
 *
 * Typing a character into a paragraph or into an existing list item changes no
 * item's position, level or scheme, so there is nothing for the walk to find.
 * Everything else still reconciles: splitting, merging, indenting, deleting and
 * pasting can all restructure a list, and deletes especially — a backspace at
 * the head of an item merges it away — so only plain insertion is skipped.
 */
const INERT_INPUT_TYPES = new Set(['insertText', 'insertCompositionText']);

const affectsOutline = (raw: Event | undefined): boolean =>
    !raw || !INERT_INPUT_TYPES.has((raw as InputEvent).inputType ?? '');

export class OutlineHeadingPlugin implements EditorPlugin {
    private editor: IEditor | null = null;
    private reconciling = false;

    getName() {
        return 'OutlineHeading';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor || this.reconciling) return;
        if (event.eventType != 'contentChanged' && event.eventType != 'input') return;
        if (event.eventType == 'input' && !affectsOutline(event.rawEvent)) return;

        // Undo/redo put back a snapshot that was already reconciled when it was taken.
        if (event.eventType == 'contentChanged' && event.source == ChangeSource.SetContent) return;

        this.reconciling = true;
        try {
            this.editor.formatContentModel(
                (model, context) => {
                    // Derived styling belongs to the edit that caused it: its own undo step would
                    // be a press that undoes nothing visible and would clear redo.
                    context.skipUndoSnapshot = 'SkipAll';

                    return reconcileOutlineHeadings(model);
                },
                { apiName: 'outlineHeadingSync' }
            );
        } finally {
            this.reconciling = false;
        }
    }
}

const reconcileOutlineHeadings = (group: ReadonlyContentModelBlockGroup): boolean => {
    let changed = false;

    for (const block of group.blocks) {
        if (block.blockType != 'BlockGroup') continue;

        if (block.blockGroupType == 'ListItem') {
            const scheme = readScheme(
                parseMetadata(block.levels[0]?.dataset?.editingInfo)
            ) ?? findOutlineScheme(block.levels[0]?.dataset?.[OUTLINE_KEY]);

            if (scheme && scheme.levels.some((level) => level.headingLevel)) {
                changed = applyHeadingLevels(block, scheme) || changed;
            }

            changed = applyMarkerFormat(block, scheme) || changed;
        }

        changed = reconcileOutlineHeadings(block) || changed;
    }

    return changed;
};

/**
 * The scheme an existing list element carries, whether it was stamped with a
 * built-in id or a full custom definition edited by the level stylist.
 */
export const readSchemeForElement = (element: HTMLElement): OutlineScheme | undefined =>
    readScheme(parseMetadata(element.dataset.editingInfo)) ??
    findOutlineScheme(element.dataset[OUTLINE_KEY]);

/**
 * How a list level's marker reads for these numbers (3 in a roman list gives "III."), from the list's stored
 * metadata: its multilevel scheme, else its own numbering style. Undefined when it cannot tell.
 */
export const previewListMarker = (
    editingInfo: string | undefined,
    level: number,
    numbers: number[]
): string | undefined => {
    const metadata = parseMetadata(editingInfo);
    const scheme = readScheme(metadata);

    if (scheme) {
        return at(scheme, level).type == 'bullet' ? undefined : renderOutlineMarker(scheme, level, numbers).trim();
    }

    const style = metadata?.orderedStyleType;

    return style === undefined ? undefined : `${getOrderedListNumberStr(style, numbers[numbers.length - 1])}.`;
};

/**
 * The number of each level behind a marker a multilevel list shows ("Section 3.02" is [3, 2]), read with the
 * level's own pattern and each level's own format, so a marker such as "B.3." or "II.3" reads as well as "1.3".
 * A level the pattern does not show is undefined; undefined as a whole when the marker does not fit the pattern.
 */
export const parseListMarker = (
    editingInfo: string | undefined,
    level: number,
    marker: string
): (number | undefined)[] | undefined => {
    const scheme = readScheme(parseMetadata(editingInfo));
    const own = scheme ? at(scheme, level) : undefined;
    if (!scheme || !own || own.type != 'number' || !own.pattern) return undefined;

    const pattern = own.pattern.trim();
    const escape = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, (char) => `\\${char}`);
    const slots: { index: number; numbering: number }[] = [];
    let source = '';
    let last = 0;

    for (const match of pattern.matchAll(PLACEHOLDER)) {
        const index = Number(match[1]) - 1;
        const shown = at(scheme, index);

        source += `${escape(pattern.slice(last, match.index))}([A-Za-z0-9]+)`;
        slots.push({
            index,
            numbering: match[2]
                ? OVERRIDES[match[2]]
                : shown.type == 'number'
                  ? (shown.numbering ?? NumberingListType.Decimal)
                  : NumberingListType.Decimal,
        });
        last = (match.index ?? 0) + match[0].length;
    }

    const found = new RegExp(`^${source}${escape(pattern.slice(last))}$`).exec(marker.trim());
    if (!found) return undefined;

    const numbers: (number | undefined)[] = Array.from({ length: level + 1 }, () => undefined);

    slots.forEach(({ index, numbering }, slot) => {
        const token = found[slot + 1].toLowerCase();
        let value: number | undefined;

        if (numbering == NumberingListType.Decimal) {
            value = /^\d+$/.test(token) ? Number(token) : undefined;
        } else {
            const max = isRoman(numbering) ? MAX_ROMAN : MAX_LIST_NUMBER;

            for (let candidate = 1; candidate <= max && value === undefined; candidate++) {
                if (getOrderedListNumberStr(numbering, candidate).toLowerCase() == token) value = candidate;
            }
        }

        if (value !== undefined && value >= 1 && index <= level) numbers[index] = value;
    });

    return numbers;
};

const MAX_LIST_NUMBER = 9999;
const MAX_ROMAN = 3999;

const isRoman = (numbering: number | undefined) =>
    numbering == NumberingListType.LowerRoman || numbering == NumberingListType.UpperRoman;

/** How a list level writes its number: 1, a, A, i, I. Decimal when the list does not say. */
export const listLevelNumbering = (editingInfo: string | undefined, level: number): number => {
    const metadata = parseMetadata(editingInfo);
    const scheme = readScheme(metadata);

    if (!scheme) return metadata?.orderedStyleType ?? NumberingListType.Decimal;

    const own = at(scheme, level);
    const override = own.pattern?.match(new RegExp(`%${level + 1}:([daAiI])`))?.[1];

    return (override ? OVERRIDES[override] : own.type == 'number' ? own.numbering : undefined) ?? NumberingListType.Decimal;
};

/** The largest number a list level can start at: roman numerals end at MMMCMXCIX. */
export const listLevelLimit = (editingInfo: string | undefined, level: number): number =>
    isRoman(listLevelNumbering(editingInfo, level)) ? MAX_ROMAN : MAX_LIST_NUMBER;

export const getMultilevelNumbering = (editor: IEditor): string | undefined => {
    const selection = editor.getDOMSelection();
    const anchor =
        selection?.type == 'range'
            ? selection.range.startContainer
            : selection?.type == 'image'
              ? selection.image
              : selection?.type == 'table'
                ? selection.table
                : null;

    if (!anchor) return undefined;

    const helper = editor.getDOMHelper();
    let element: HTMLElement | null = isNodeOfType(anchor, 'ELEMENT_NODE')
        ? (anchor as HTMLElement)
        : anchor.parentElement;
    let outermost: HTMLElement | null = null;

    while (element && helper.isNodeInEditor(element)) {
        if (isElementOfType(element, 'ol')) {
            outermost = element;
        }
        element = element.parentElement;
    }

    if (!outermost) return undefined;

    return (
        outermost.dataset[OUTLINE_KEY] ??
        (parseMetadata(outermost.dataset.editingInfo) as OutlineMetadata | null)?.[OUTLINE_KEY]
    );
};

/** The scheme a list item's root level carries, as the content model holds it. */
export const readSchemeForItem = (
    item: ReadonlyContentModelListItem
): OutlineScheme | undefined => {
    const dataset = item.levels[0]?.dataset;

    return readScheme(parseMetadata(dataset?.editingInfo)) ?? findOutlineScheme(dataset?.[OUTLINE_KEY]);
};
