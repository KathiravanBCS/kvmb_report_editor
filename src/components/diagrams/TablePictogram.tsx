/*
 * Small drawings of what a Table tab command does: a 3x3 table with the affected row, column or cells
 * marked (blue adds or changes, red removes), for the menus that list those commands.
 */
import type { ReactNode } from 'react';

export type PictogramKind =
    | 'hasHeaderRow'
    | 'hasFirstColumn'
    | 'hasBandedColumns'
    | 'hasBandedRows'
    | 'insertAbove'
    | 'insertBelow'
    | 'insertLeft'
    | 'insertRight'
    | 'deleteColumn'
    | 'deleteRow'
    | 'deleteTable'
    | 'shiftCellsUp'
    | 'shiftCellsLeft'
    | 'mergeAbove'
    | 'mergeBelow'
    | 'mergeLeft'
    | 'mergeRight'
    | 'mergeCells'
    | 'splitHorizontally'
    | 'splitVertically'
    | 'alignCellLeft'
    | 'alignCellCenter'
    | 'alignCellRight'
    | 'alignCellTop'
    | 'alignCellMiddle'
    | 'alignCellBottom'
    | 'alignLeft'
    | 'alignCenter'
    | 'alignRight';

const INK = '#868e96';
const FAINT = '#ced4da';
const BLUE = '#228be6';
const BLUE_LIGHT = '#d0ebff';
const RED = '#e03131';
const RED_LIGHT = '#ffe3e3';

const WIDTH = 34;
const HEIGHT = 28;
const GRID_X = 8;
const GRID_Y = 6;
const CELL_W = 6;
const CELL_H = 5;
const GRID_COLUMNS = 3;
const GRID_ROWS = 3;

const area = (column: number, row: number, columns = 1, rows = 1) => ({
    x: GRID_X + column * CELL_W,
    y: GRID_Y + row * CELL_H,
    width: columns * CELL_W,
    height: rows * CELL_H,
});

const centerOf = (column: number, row: number, columns = 1, rows = 1) => ({
    x: GRID_X + (column + columns / 2) * CELL_W,
    y: GRID_Y + (row + rows / 2) * CELL_H,
});

const Grid = () => (
    <g fill="#ffffff" stroke={INK} strokeWidth={0.8}>
        <rect x={GRID_X} y={GRID_Y} width={GRID_COLUMNS * CELL_W} height={GRID_ROWS * CELL_H} />
        {[1, 2].map((index) => (
            <line
                key={`v${index}`}
                x1={GRID_X + index * CELL_W}
                y1={GRID_Y}
                x2={GRID_X + index * CELL_W}
                y2={GRID_Y + GRID_ROWS * CELL_H}
            />
        ))}
        {[1, 2].map((index) => (
            <line
                key={`h${index}`}
                x1={GRID_X}
                y1={GRID_Y + index * CELL_H}
                x2={GRID_X + GRID_COLUMNS * CELL_W}
                y2={GRID_Y + index * CELL_H}
            />
        ))}
    </g>
);

type Tone = 'blue' | 'solid' | 'red';

const TONES: Record<Tone, { fill: string; stroke: string }> = {
    blue: { fill: BLUE_LIGHT, stroke: BLUE },
    solid: { fill: BLUE, stroke: BLUE },
    red: { fill: RED_LIGHT, stroke: RED },
};

const Fill = ({
    tone,
    column,
    row,
    columns = 1,
    rows = 1,
}: {
    tone: Tone;
    column: number;
    row: number;
    columns?: number;
    rows?: number;
}) => <rect {...area(column, row, columns, rows)} {...TONES[tone]} strokeWidth={0.8} />;

const Strip = ({ x, y, width, height }: { x: number; y: number; width: number; height: number }) => (
    <rect
        x={x}
        y={y}
        width={width}
        height={height}
        fill={BLUE_LIGHT}
        stroke={BLUE}
        strokeWidth={0.8}
        strokeDasharray="1.6 1"
    />
);

const Mark = ({ x, y, color, shape }: { x: number; y: number; color: string; shape: 'plus' | 'cross' }) => (
    <g stroke={color} strokeWidth={1.3} strokeLinecap="round">
        {shape == 'plus' ? (
            <>
                <line x1={x - 2} y1={y} x2={x + 2} y2={y} />
                <line x1={x} y1={y - 2} x2={x} y2={y + 2} />
            </>
        ) : (
            <>
                <line x1={x - 1.8} y1={y - 1.8} x2={x + 1.8} y2={y + 1.8} />
                <line x1={x - 1.8} y1={y + 1.8} x2={x + 1.8} y2={y - 1.8} />
            </>
        )}
    </g>
);

const Arrow = ({
    x,
    y,
    direction,
    color,
}: {
    x: number;
    y: number;
    direction: 'up' | 'down' | 'left' | 'right';
    color: string;
}) => {
    const [dx, dy] = {
        up: [0, -1],
        down: [0, 1],
        left: [-1, 0],
        right: [1, 0],
    }[direction];
    const tipX = x + dx * 2.4;
    const tipY = y + dy * 2.4;

    return (
        <g stroke={color} strokeWidth={1.1} strokeLinecap="round" strokeLinejoin="round" fill="none">
            <line x1={x - dx * 2.4} y1={y - dy * 2.4} x2={tipX} y2={tipY} />
            <polyline
                points={`${tipX - dx * 1.4 - dy * 1.4},${tipY - dy * 1.4 + dx * 1.4} ${tipX},${tipY} ${tipX - dx * 1.4 + dy * 1.4},${tipY - dy * 1.4 - dx * 1.4}`}
            />
        </g>
    );
};

const REACH = 2;

/** The dashed line that cuts the cell: "Split horizontally" puts the halves side by side, so its line is vertical. */
const Split = ({ line }: { line: 'horizontal' | 'vertical' }) => {
    const { x, y, width, height } = area(1, 1);

    return (
        <>
            <rect x={x} y={y} width={width} height={height} fill={BLUE_LIGHT} stroke={BLUE} strokeWidth={0.8} />
            <line
                x1={line == 'horizontal' ? x - REACH : x + width / 2}
                y1={line == 'horizontal' ? y + height / 2 : y - REACH}
                x2={line == 'horizontal' ? x + width + REACH : x + width / 2}
                y2={line == 'horizontal' ? y + height / 2 : y + height + REACH}
                stroke={BLUE}
                strokeWidth={1.3}
                strokeDasharray="1.6 1"
            />
        </>
    );
};

const TextLines = ({
    lines,
    align,
}: {
    lines: { y: number; width: number }[];
    align: 'left' | 'center' | 'right';
}) => (
    <g stroke={INK} strokeWidth={1.5} strokeLinecap="round">
        {lines.map(({ y, width }) => {
            const start = align == 'left' ? 9 : align == 'right' ? 25 - width : 17 - width / 2;

            return <line key={y} x1={start} y1={y} x2={start + width} y2={y} />;
        })}
    </g>
);

const CellBox = ({ children }: { children: ReactNode }) => (
    <>
        <rect x={5} y={3} width={24} height={22} rx={1.5} fill="#ffffff" stroke={INK} strokeWidth={0.9} />
        {children}
    </>
);

const HORIZONTAL_LINES = [
    { y: 9.5, width: 12 },
    { y: 14, width: 15 },
    { y: 18.5, width: 9 },
];
const VERTICAL_LINES = [
    { y: 0, width: 14 },
    { y: 4, width: 14 },
];

const verticalLines = (top: number) => VERTICAL_LINES.map((line) => ({ ...line, y: top + line.y }));

const PageTable = ({ x }: { x: number }) => (
    <>
        <rect x={4} y={1.5} width={26} height={25} fill="#ffffff" stroke={INK} strokeWidth={0.9} />
        <g stroke={FAINT} strokeWidth={1.2} strokeLinecap="round">
            <line x1={7} y1={5} x2={27} y2={5} />
            <line x1={7} y1={8} x2={22} y2={8} />
            <line x1={7} y1={22} x2={24} y2={22} />
        </g>
        <rect x={x} y={11} width={12} height={8} fill={BLUE_LIGHT} stroke={BLUE} strokeWidth={0.8} />
        <g stroke={BLUE} strokeWidth={0.6}>
            <line x1={x + 4} y1={11} x2={x + 4} y2={19} />
            <line x1={x + 8} y1={11} x2={x + 8} y2={19} />
            <line x1={x} y1={15} x2={x + 12} y2={15} />
        </g>
    </>
);

const art = (kind: PictogramKind) => {
    const middle = centerOf(1, 1);

    switch (kind) {
        case 'hasHeaderRow':
            return (
                <>
                    <Grid />
                    <Fill tone="solid" column={0} row={0} columns={3} />
                </>
            );
        case 'hasFirstColumn':
            return (
                <>
                    <Grid />
                    <Fill tone="solid" column={0} row={0} rows={3} />
                </>
            );
        case 'hasBandedRows':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={0} row={1} columns={3} />
                </>
            );
        case 'hasBandedColumns':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={1} row={0} rows={3} />
                </>
            );
        case 'insertAbove':
            return (
                <>
                    <Grid />
                    <Strip x={GRID_X} y={GRID_Y - CELL_H} width={GRID_COLUMNS * CELL_W} height={CELL_H} />
                    <Mark x={17} y={GRID_Y - CELL_H / 2} color={BLUE} shape="plus" />
                </>
            );
        case 'insertBelow':
            return (
                <>
                    <Grid />
                    <Strip x={GRID_X} y={GRID_Y + GRID_ROWS * CELL_H} width={GRID_COLUMNS * CELL_W} height={CELL_H} />
                    <Mark x={17} y={GRID_Y + GRID_ROWS * CELL_H + CELL_H / 2} color={BLUE} shape="plus" />
                </>
            );
        case 'insertLeft':
            return (
                <>
                    <Grid />
                    <Strip x={GRID_X - CELL_W} y={GRID_Y} width={CELL_W} height={GRID_ROWS * CELL_H} />
                    <Mark x={GRID_X - CELL_W / 2} y={middle.y} color={BLUE} shape="plus" />
                </>
            );
        case 'insertRight':
            return (
                <>
                    <Grid />
                    <Strip x={GRID_X + GRID_COLUMNS * CELL_W} y={GRID_Y} width={CELL_W} height={GRID_ROWS * CELL_H} />
                    <Mark x={GRID_X + GRID_COLUMNS * CELL_W + CELL_W / 2} y={middle.y} color={BLUE} shape="plus" />
                </>
            );
        case 'deleteRow':
            return (
                <>
                    <Grid />
                    <Fill tone="red" column={0} row={1} columns={3} />
                    <Mark {...middle} color={RED} shape="cross" />
                </>
            );
        case 'deleteColumn':
            return (
                <>
                    <Grid />
                    <Fill tone="red" column={1} row={0} rows={3} />
                    <Mark {...middle} color={RED} shape="cross" />
                </>
            );
        case 'deleteTable':
            return (
                <>
                    <Grid />
                    <Fill tone="red" column={0} row={0} columns={3} rows={3} />
                    <Mark {...middle} color={RED} shape="cross" />
                </>
            );
        case 'shiftCellsUp':
            return (
                <>
                    <Grid />
                    <Fill tone="red" column={1} row={1} />
                    <Mark {...middle} color={RED} shape="cross" />
                    <Arrow {...centerOf(1, 2)} direction="up" color={BLUE} />
                </>
            );
        case 'shiftCellsLeft':
            return (
                <>
                    <Grid />
                    <Fill tone="red" column={1} row={1} />
                    <Mark {...middle} color={RED} shape="cross" />
                    <Arrow {...centerOf(2, 1)} direction="left" color={BLUE} />
                </>
            );
        case 'mergeAbove':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={1} row={0} rows={2} />
                    <Arrow {...centerOf(1, 0, 1, 2)} direction="up" color={BLUE} />
                </>
            );
        case 'mergeBelow':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={1} row={1} rows={2} />
                    <Arrow {...centerOf(1, 1, 1, 2)} direction="down" color={BLUE} />
                </>
            );
        case 'mergeLeft':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={0} row={1} columns={2} />
                    <Arrow {...centerOf(0, 1, 2, 1)} direction="left" color={BLUE} />
                </>
            );
        case 'mergeRight':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={1} row={1} columns={2} />
                    <Arrow {...centerOf(1, 1, 2, 1)} direction="right" color={BLUE} />
                </>
            );
        case 'mergeCells':
            return (
                <>
                    <Grid />
                    <Fill tone="blue" column={0} row={0} columns={2} rows={2} />
                </>
            );
        case 'splitHorizontally':
            return (
                <>
                    <Grid />
                    <Split line="vertical" />
                </>
            );
        case 'splitVertically':
            return (
                <>
                    <Grid />
                    <Split line="horizontal" />
                </>
            );
        case 'alignCellLeft':
            return (
                <CellBox>
                    <TextLines lines={HORIZONTAL_LINES} align="left" />
                </CellBox>
            );
        case 'alignCellCenter':
            return (
                <CellBox>
                    <TextLines lines={HORIZONTAL_LINES} align="center" />
                </CellBox>
            );
        case 'alignCellRight':
            return (
                <CellBox>
                    <TextLines lines={HORIZONTAL_LINES} align="right" />
                </CellBox>
            );
        case 'alignCellTop':
            return (
                <CellBox>
                    <TextLines lines={verticalLines(7)} align="center" />
                </CellBox>
            );
        case 'alignCellMiddle':
            return (
                <CellBox>
                    <TextLines lines={verticalLines(12)} align="center" />
                </CellBox>
            );
        case 'alignCellBottom':
            return (
                <CellBox>
                    <TextLines lines={verticalLines(17)} align="center" />
                </CellBox>
            );
        case 'alignLeft':
            return <PageTable x={7} />;
        case 'alignCenter':
            return <PageTable x={11} />;
        case 'alignRight':
            return <PageTable x={15} />;
    }
};

export const TablePictogram = ({ kind }: { kind: PictogramKind }) => (
    <svg
        width={WIDTH}
        height={HEIGHT}
        viewBox={`0 0 ${WIDTH} ${HEIGHT}`}
        aria-hidden="true"
        style={{ display: 'block', flex: '0 0 auto' }}
    >
        {art(kind)}
    </svg>
);
