/*
 * A colour per comment author, distinct across the authors in a document.
 *
 * Word gives each reviewer their own tint in the margin, and the balloons only
 * read as one voice per person if two people never share a colour. A hash of
 * the name alone cannot promise that — on this project's own test document
 * "Kathiravan V" and "YAZHINI S" collide — so the palette is dealt out across
 * the authors actually present instead, and the hash is kept only as the
 * starting offset. That way a document with the same cast always looks the
 * same, while the authors within it are guaranteed to differ until the palette
 * genuinely runs out.
 */

/**
 * Mantine palette keys, ordered so adjacent entries stay distinguishable at
 * the 20px the reply avatars render at. Extend freely — `styles/report-editor.css`
 * carries a matching `[data-author-color]` rule per key, and a key with no rule
 * simply leaves the name its default blue.
 */
const AUTHOR_COLORS = [
    'red',
    'blue',
    'teal',
    'grape',
    'orange',
    'cyan',
    'violet',
    'lime',
    'pink',
    'indigo',
] as const;

export type AuthorColor = (typeof AUTHOR_COLORS)[number];

/** The palette key a name gets when there is no document to compare against. */
const FALLBACK: AuthorColor = AUTHOR_COLORS[0];

/**
 * Names differing only in case or padding are one person. Word does write
 * "YAZHINI S" and "Yazhini S" for the same reviewer across sessions, so the key
 * is normalised before it is ever compared or hashed.
 */
const keyOf = (name: string): string => name.trim().toLowerCase();

/**
 * FNV-1a over the name. Used only to choose where in the palette a given set
 * of authors starts, so that two different documents are unlikely to tint
 * their first author the same — the assignment itself is positional.
 */
const hash = (value: string): number => {
    let h = 0x811c9dc5;

    for (let i = 0; i < value.length; i += 1) {
        h ^= value.charCodeAt(i);
        h = Math.imul(h, 0x01000193);
    }

    return h >>> 0;
};

/**
 * Palette keys for the given authors, keyed by normalised name.
 *
 * The names are sorted before dealing, so the mapping depends on *which*
 * authors are present and not on the order the comments happened to be read
 * in — a reply arriving later, or a thread being resolved, cannot recolour
 * anyone. Authors past the palette's length wrap around and start sharing, at
 * which point the colours are no longer unique but are still stable.
 */
export const authorColorMap = (names: readonly string[]): Map<string, AuthorColor> => {
    const keys = Array.from(new Set(names.map(keyOf).filter(Boolean))).sort();

    // The whole cast decides the offset, so it is fixed for the document.
    const offset = keys.length ? hash(keys.join('\u0000')) % AUTHOR_COLORS.length : 0;

    return new Map(
        keys.map((key, index) => [key, AUTHOR_COLORS[(offset + index) % AUTHOR_COLORS.length]])
    );
};

/**
 * One author's colour out of a map from `authorColorMap`. Falls back for a name
 * the map never saw — a comment added since it was built, which the next render
 * will fold in.
 */
export const authorColorFrom = (
    colors: Map<string, AuthorColor>,
    name: string
): AuthorColor => colors.get(keyOf(name)) ?? FALLBACK;
