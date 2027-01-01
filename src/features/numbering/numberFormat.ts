/*
 * The number formats the List Marker Stylist offers for a level: a numbering type
 * plus the text around it, converted to and from the level's `numbering` and `pattern`.
 */
import { NumberingListType, getOrderedListNumberStr } from 'roosterjs-content-model-dom';

import type { OutlineLevel } from './multilevelNumbering';

export type NumberKind =
    | 'decimal'
    | 'zeroPadded'
    | 'lowerAlpha'
    | 'upperAlpha'
    | 'lowerRoman'
    | 'upperRoman'
    | 'bullet';

export interface NumberFormat {
    kind: NumberKind;
    prefix: string;
    suffix: string;
    /** Whether the marker also shows the numbers of the levels above, as in 1.1.1. */
    parents: boolean;
    bullet?: string;
}

export interface Affix {
    prefix: string;
    suffix: string;
}

const { Decimal, LowerAlpha, UpperAlpha, LowerRoman, UpperRoman } = NumberingListType;

const COUNTED_KINDS: { id: NumberKind; numbering: number; minimumDigits?: number }[] = [
    { id: 'decimal', numbering: Decimal },
    { id: 'zeroPadded', numbering: Decimal, minimumDigits: 2 },
    { id: 'lowerAlpha', numbering: LowerAlpha },
    { id: 'upperAlpha', numbering: UpperAlpha },
    { id: 'lowerRoman', numbering: LowerRoman },
    { id: 'upperRoman', numbering: UpperRoman },
];

export const NUMBER_KINDS: NumberKind[] = [...COUNTED_KINDS.map((kind) => kind.id), 'bullet'];

export const AFFIXES: Affix[] = [
    { prefix: '', suffix: '' },
    { prefix: '', suffix: '.' },
    { prefix: '', suffix: ')' },
    { prefix: '(', suffix: ')' },
    { prefix: '[', suffix: ']' },
    { prefix: '', suffix: '-' },
];

export const BULLET_GLYPHS = ['•', '○', '▪', '▫', '◆', '–', '»'];

const DEFAULT_AFFIX: Affix = { prefix: '', suffix: '.' };

const definitionOf = (kind: NumberKind) => COUNTED_KINDS.find((entry) => entry.id == kind);

/** The `n`-th number of a kind as it is written, e.g. "b", "iii" or "03". */
export const numberText = (kind: NumberKind, n: number): string => {
    const definition = definitionOf(kind);

    if (!definition) return BULLET_GLYPHS[0];

    const text = getOrderedListNumberStr(definition.numbering, n);

    return definition.minimumDigits ? text.padStart(definition.minimumDigits, '0') : text;
};

/** The kind's label in the picker: its first three numbers. */
export const kindLabel = (kind: NumberKind): string =>
    kind == 'bullet' ? 'Bullet' : [1, 2, 3].map((n) => numberText(kind, n)).join(', ');

export const affixSample = (kind: NumberKind, affix: Affix): string =>
    `${affix.prefix}${numberText(kind, 1)}${affix.suffix}`;

export const sameAffix = (a: Affix, b: Affix) => a.prefix == b.prefix && a.suffix == b.suffix;

/** Prefix, then the levels above each followed by a dot, then this level, then the suffix. */
const OWN_PATTERN = /^([^%]*)((?:%[1-9]\.)*)%([1-9])([^%]*)$/;

/**
 * The format a level is written in, or undefined when it is something this picker
 * cannot express (an imported "Article %1", a start of "001", a skipped parent).
 * Leaving such a level alone is what keeps an untouched dialog from rewriting it.
 */
export const formatOfLevel = (level: OutlineLevel, depth: number): NumberFormat | undefined => {
    if (level.type == 'bullet') {
        return level.bullet
            ? { kind: 'bullet', prefix: '', suffix: '', parents: false, bullet: level.bullet }
            : undefined;
    }

    const kind = COUNTED_KINDS.find(
        (entry) =>
            entry.numbering == (level.numbering ?? Decimal) &&
            entry.minimumDigits == (level.minimumDigits || undefined)
    );
    const match = OWN_PATTERN.exec(level.pattern ?? '');

    if (!kind || !match || Number(match[3]) != depth + 1) return undefined;

    const chain = Array.from({ length: depth }, (_, index) => `%${index + 1}.`).join('');

    if (match[2] && match[2] != chain) return undefined;

    return { kind: kind.id, prefix: match[1], suffix: match[4], parents: !!match[2] };
};

/** The level rewritten in a format, keeping its indents, start value, heading and marker font. */
export const levelWithFormat = (
    level: OutlineLevel,
    depth: number,
    format: NumberFormat
): OutlineLevel => {
    const next: OutlineLevel = { ...level };

    delete next.numbering;
    delete next.pattern;
    delete next.minimumDigits;
    delete next.bullet;

    const definition = definitionOf(format.kind);

    if (!definition) {
        next.type = 'bullet';
        next.bullet = format.bullet ?? BULLET_GLYPHS[0];

        return next;
    }

    const chain = format.parents
        ? Array.from({ length: depth }, (_, index) => `%${index + 1}.`).join('')
        : '';

    next.type = 'number';
    next.numbering = definition.numbering;
    next.pattern = `${format.prefix}${chain}%${depth + 1}${format.suffix}`;

    if (definition.minimumDigits) next.minimumDigits = definition.minimumDigits;

    return next;
};

/** Changing the type keeps the text around the number, unless the level was a bullet or custom. */
export const formatWithKind = (current: NumberFormat | undefined, kind: NumberKind): NumberFormat => {
    if (kind == 'bullet') {
        return { kind, prefix: '', suffix: '', parents: false, bullet: BULLET_GLYPHS[0] };
    }

    return !current || current.kind == 'bullet'
        ? { kind, ...DEFAULT_AFFIX, parents: false }
        : { ...current, kind };
};

export const sameFormat = (a: NumberFormat | undefined, b: NumberFormat | undefined) =>
    !!a &&
    !!b &&
    a.kind == b.kind &&
    a.prefix == b.prefix &&
    a.suffix == b.suffix &&
    a.parents == b.parents &&
    a.bullet == b.bullet;

/** What makes two levels "the same kind": their depth is compared by the caller, this is the number format. */
export const levelFormatKey = (level: OutlineLevel, depth: number): string => {
    const format = formatOfLevel(level, depth);

    return format
        ? JSON.stringify([format.kind, format.prefix, format.suffix, format.parents, format.bullet])
        : JSON.stringify([level.type, level.numbering, level.minimumDigits, level.pattern, level.bullet]);
};
