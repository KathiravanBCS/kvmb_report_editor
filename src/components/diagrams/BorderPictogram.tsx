/*
 * A table drawn as Word's Borders menu does: the whole grid faint and dashed, the edges an option
 * paints bold. Shown beside each "Apply to" choice in the Table borders dialog.
 */
export type BorderOperationKey =
    | 'allBorders'
    | 'outsideBorders'
    | 'insideBorders'
    | 'topBorders'
    | 'bottomBorders'
    | 'leftBorders'
    | 'rightBorders'
    | 'noBorders';

const WIDTH = 28;
const HEIGHT = 22;
const LEFT = 3;
const TOP = 3;
const SIZE_X = 22;
const SIZE_Y = 16;
const LINES = 4;

const FAINT = '#adb5bd';
const BOLD = '#343a40';

const xs = Array.from({ length: LINES }, (_, index) => LEFT + (SIZE_X / (LINES - 1)) * index);
const ys = Array.from({ length: LINES }, (_, index) => TOP + (SIZE_Y / (LINES - 1)) * index);
const LAST = LINES - 1;

interface Edge {
    vertical: boolean;
    index: number;
}

const EDGES: Edge[] = [
    ...xs.map((_, index) => ({ vertical: true, index })),
    ...ys.map((_, index) => ({ vertical: false, index })),
];

const isOuter = ({ index }: Edge) => index == 0 || index == LAST;

const painted = (kind: BorderOperationKey, edge: Edge): boolean => {
    switch (kind) {
        case 'allBorders':
            return true;
        case 'outsideBorders':
            return isOuter(edge);
        case 'insideBorders':
            return !isOuter(edge);
        case 'topBorders':
            return !edge.vertical && edge.index == 0;
        case 'bottomBorders':
            return !edge.vertical && edge.index == LAST;
        case 'leftBorders':
            return edge.vertical && edge.index == 0;
        case 'rightBorders':
            return edge.vertical && edge.index == LAST;
        case 'noBorders':
            return false;
    }
};

const lineOf = (edge: Edge) =>
    edge.vertical
        ? { x1: xs[edge.index], y1: TOP, x2: xs[edge.index], y2: TOP + SIZE_Y }
        : { x1: LEFT, y1: ys[edge.index], x2: LEFT + SIZE_X, y2: ys[edge.index] };

export const BorderPictogram = ({ kind }: { kind: BorderOperationKey }) => (
    <svg
        width={WIDTH}
        height={HEIGHT}
        viewBox={`0 0 ${WIDTH} ${HEIGHT}`}
        aria-hidden="true"
        style={{ display: 'block', flex: '0 0 auto' }}
    >
        <g stroke={FAINT} strokeWidth={0.9} strokeDasharray="1.4 1.2">
            {EDGES.map((edge) => (
                <line key={`${edge.vertical}-${edge.index}`} {...lineOf(edge)} />
            ))}
        </g>
        <g stroke={BOLD} strokeWidth={2} strokeLinecap="square">
            {EDGES.filter((edge) => painted(kind, edge)).map((edge) => (
                <line key={`${edge.vertical}-${edge.index}`} {...lineOf(edge)} />
            ))}
        </g>
    </svg>
);
