// Character spacing, Word's Font > Advanced > Spacing: space added between letters (Expanded) or taken away
// (Condensed), in points. It is the segment format `letterSpacing`, which prints and exports to Word as it is.
import { formatSegmentWithContentModel } from 'roosterjs-content-model-api';
import type { IEditor } from 'roosterjs-content-model-types';

import type { RibbonMenuItem } from '../../core/editor.types';

const PX_PER_PT = 96 / 72;

const STEPS = [-1.5, -1, -0.5, 0, 0.5, 1, 1.5, 2, 3, 4, 6];

const MIN_POINTS = -10;
const MAX_POINTS = 100;

const signed = (points: number): string => `${points > 0 ? '+' : '−'}${Math.abs(points)}`;

export const CHARACTER_SPACING_MENU_ITEMS: RibbonMenuItem[] = STEPS.map((points) => ({
    key: String(points),
    label: points == 0 ? 'Normal' : `${signed(points)} pt`,
}));

/** The spacing a CSS length stands for, in points; 0 for none or `normal`, null for a unit it cannot place. */
export const characterSpacingPoints = (letterSpacing?: string): number | null => {
    const text = (letterSpacing ?? '').trim().toLowerCase();
    if (!text || text == 'normal') return 0;

    const value = parseFloat(text);
    if (Number.isNaN(value)) return null;
    if (text.endsWith('pt')) return value;
    if (text.endsWith('px')) return value / PX_PER_PT;

    return null;
};

const round = (points: number): number => Math.round(points * 10) / 10;

/** What the box shows for the text under the caret: the spacing in points, nothing for normal text. */
export const characterSpacingDisplay = (letterSpacing?: string): string => {
    const points = characterSpacingPoints(letterSpacing);

    return points === null || points == 0 ? '' : String(round(points));
};

/** The menu step the text's spacing is, if it is one of them. */
export const characterSpacingKey = (letterSpacing?: string): string | undefined => {
    const points = characterSpacingPoints(letterSpacing);
    const step = points === null ? undefined : STEPS.find((entry) => Math.abs(entry - points) < 0.05);

    return step === undefined ? undefined : String(step);
};

/** Typed spacing as menu keys do: `2`, `-0.5pt`, `normal`. Null when it is not a spacing worth setting. */
export const parseCharacterSpacing = (input: string): string | null => {
    const text = input.trim().toLowerCase().replace('−', '-');
    if (text == 'normal') return '0';

    const points = parseFloat(text.replace(/pt$/, ''));

    return Number.isNaN(points) || points < MIN_POINTS || points > MAX_POINTS ? null : String(round(points));
};

/** The CSS length for a spacing in points; undefined for none, which is how normal text is stored. */
export const characterSpacingValue = (points: number): string | undefined =>
    points == 0 ? undefined : `${round(points)}pt`;

/** Sets the spacing between the letters of the selection, or of what is typed next; 0 clears it. */
export const setCharacterSpacing = (editor: IEditor, points: number): void => {
    const value = characterSpacingValue(points);

    editor.focus();
    formatSegmentWithContentModel(
        editor,
        'setCharacterSpacing',
        (format) => {
            if (value) format.letterSpacing = value;
            else delete format.letterSpacing;
        },
        undefined,
        true
    );
};
