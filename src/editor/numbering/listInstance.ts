/*
 * Logical list identity — the "which sequence is this?" half of the numbering
 * model, kept deliberately separate from the "what does a level look like?" half
 * that OutlineScheme already answers.
 *
 * WHY THIS EXISTS
 * ---------------
 * A Word list is two independent things, and the editor used to model only one:
 *
 *   definition   numFmt, lvlText, bullet glyph, start, indents        -> OutlineScheme
 *   instance     which paragraphs share one counter, where it restarts -> this file
 *
 * Losing the instance is what made imported lists dead. Word splits a single
 * outline across many <ol> fragments — a table, a picture or a plain paragraph
 * ends one and the document resumes the same numbering afterwards — so a
 * fragment's position in the DOM says nothing about which sequence it belongs
 * to. With no instance recorded, the only thing left describing an imported item
 * was the literal marker Word had rendered for it, and the renderer had no
 * choice but to pin that string. Pinned strings do not renumber, which is the
 * whole bug.
 *
 * Two different Word lists can also render identically — one sample contract has twelve
 * separate `a) b) c)` sequences in its appendices — so the instance can never be
 * inferred from appearance, the scheme id, or DOM adjacency. It has to be
 * carried explicitly, and it comes straight from Word's own w:numId.
 *
 * WHERE IT LIVES
 * --------------
 * On the root <ol> of every fragment, as `data-kvmb-list-instance`. An attribute
 * rather than a WeakMap because it must survive the things a WeakMap cannot:
 * serialisation to the database, model<->DOM round trips, undo/redo, copy/paste
 * and export. Fragments carrying the same value are one sequence and share one
 * counter; different values are independent, however alike they look.
 */

/** Marks the root <ol> of a fragment with the sequence it belongs to. */
export const INSTANCE_ATTR = 'data-kvmb-list-instance';

/**
 * Marks a fragment that RESUMES its sequence rather than starting it.
 *
 * Word records a restart on the numbering instance (w:startOverride), not on the
 * paragraph, so "does this fragment continue or restart?" is a property of the
 * fragment itself. Without it a run beginning at 5 is indistinguishable from a
 * continuation that has reached 5, and the two renumber differently the moment
 * an item is inserted above.
 */
export const CONTINUES_ATTR = 'data-kvmb-list-continues';

/** The same attributes as the list level's `dataset` keys, which is how the content model holds them. */
export const INSTANCE_KEY = 'kvmbListInstance';

/*
 * A sequence restarted part-way, on the fragment that begins it: "level:value:from". `level` itself starts at `value`.
 * The levels above keep the numbers of the sequence it split `from`, unless `values` sets them all
 * (written "level:3.2.1:from": one number per level down to `level`).
 */
export const RESTART_ATTR = 'data-kvmb-list-restart';
export const RESTART_KEY = 'kvmbListRestart';

export interface ListRestart {
    level: number;
    value: number;
    from: string;
    values?: number[];
}

/** The instance a list element belongs to, or undefined for a native list. */
export const instanceOf = (element: Element): string | undefined =>
    element.getAttribute(INSTANCE_ATTR) ?? undefined;

export const restartOf = (element: Element): ListRestart | undefined => {
    const [level, numbers, ...from] = (element.getAttribute(RESTART_ATTR) ?? '').split(':');
    const values = (numbers ?? '').split('.').map(Number);
    const parsed = { level: Number(level), value: values[values.length - 1], from: from.join(':') };

    if (!Number.isInteger(parsed.level) || parsed.level < 0 || !parsed.from) return undefined;
    if (!values.every((value) => Number.isInteger(value) && value >= 1)) return undefined;
    if (values.length == 1) return parsed;

    return values.length == parsed.level + 1 ? { ...parsed, values } : undefined;
};

export const formatRestart = (restart: ListRestart): string =>
    `${restart.level}:${restart.values?.join('.') ?? restart.value}:${restart.from}`;

/** Whether this fragment resumes an earlier one rather than starting a sequence. */
export const isContinuation = (element: Element): boolean =>
    element.hasAttribute(CONTINUES_ATTR);

/**
 * The counter state of one logical sequence: the number last ISSUED at each
 * level, indexed by level.
 *
 * "Last issued" rather than "next" so that a level being reopened around a
 * deeper item resumes at the number it already has, instead of consuming one.
 */
export type SequenceCounts = number[];

/**
 * Advances a sequence to the next number at `level` and returns the full path.
 *
 * This is the single place a number is decided, for imported and typed items
 * alike. Deeper levels are cleared because a shallower item starts its
 * sub-levels afresh — 1.2 then 1.2.1, never 1.2.4 carried over from the section
 * before — which is exactly Word's rule.
 */
export const advance = (
    counts: SequenceCounts,
    level: number,
    startAt: (level: number) => number
): number[] => {
    for (let depth = 0; depth < level; depth++) {
        if (!counts[depth]) counts[depth] = startAt(depth);
    }

    counts[level] = counts[level] ? counts[level] + 1 : startAt(level);

    counts.length = level + 1;

    return counts.slice(0, level + 1);
};
