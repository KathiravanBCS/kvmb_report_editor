/*
 * The sample outline drawn beside the List Marker Stylist: a parent item, three
 * items of the edited level (one long enough to wrap) and a child item, each
 * numbered through the scheme's own pattern so the preview shows the real markers.
 */
import { MAX_LEVELS, outlineGeometry, renderOutlineMarker, startAtFor } from './multilevelNumbering';
import type { OutlineScheme } from './multilevelNumbering';
import type { ListLevelStyle } from './listLevelStyle';

export type MarkerPreviewRole = 'parent' | 'level' | 'child';

export interface MarkerPreviewRow {
    role: MarkerPreviewRole;
    depth: number;
    marker: string;
    sample: string;
    /** The level's marker format and indents as the scheme stores them. */
    style: ListLevelStyle;
}

const SAMPLES = {
    parent: 'Parent item',
    first: 'First item at this level',
    long: 'A longer item that wraps onto a second line, showing how the text hangs under itself',
    third: 'Third item at this level',
    child: 'Child item',
};

const rowFor = (
    scheme: OutlineScheme,
    role: MarkerPreviewRole,
    depth: number,
    path: number[],
    sample: string
): MarkerPreviewRow => {
    const level = scheme.levels[Math.min(depth, scheme.levels.length - 1)];
    const { marker, text } = outlineGeometry(scheme, depth);

    return {
        role,
        depth,
        marker: renderOutlineMarker(scheme, depth, path),
        sample,
        style: { ...level.marker, indentAt: marker, textIndent: text },
    };
};

/** Counts for an item `n`-th at `depth`, with every ancestor on its first item. */
const pathTo = (scheme: OutlineScheme, depth: number, n: number): number[] => [
    ...Array.from({ length: depth }, (_, level) => startAtFor(scheme, level)),
    startAtFor(scheme, depth) + n - 1,
];

export const buildMarkerPreview = (scheme: OutlineScheme, depth: number): MarkerPreviewRow[] => {
    const rows: MarkerPreviewRow[] = [];

    if (depth > 0) {
        rows.push(rowFor(scheme, 'parent', depth - 1, pathTo(scheme, depth - 1, 1), SAMPLES.parent));
    }

    rows.push(rowFor(scheme, 'level', depth, pathTo(scheme, depth, 1), SAMPLES.first));
    rows.push(rowFor(scheme, 'level', depth, pathTo(scheme, depth, 2), SAMPLES.long));

    if (depth < MAX_LEVELS - 1) {
        rows.push(
            rowFor(
                scheme,
                'child',
                depth + 1,
                [...pathTo(scheme, depth, 2), startAtFor(scheme, depth + 1)],
                SAMPLES.child
            )
        );
    }

    rows.push(rowFor(scheme, 'level', depth, pathTo(scheme, depth, 3), SAMPLES.third));

    return rows;
};
