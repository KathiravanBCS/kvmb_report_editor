/*
 * A sheet of paper for the Layout tab's menus: upright or on its side for Orientation, and drawn in the
 * real proportions of each paper size for Size.
 */
import type { ReactNode } from 'react';

export type PageKind = 'portrait' | 'landscape' | 'custom';

const WIDTH = 34;
const HEIGHT = 28;
const INK = '#868e96';
const FAINT = '#ced4da';
const BLUE = '#228be6';
const CORNER = 4;
const LINE_STEP = 3;

/** The tallest paper in the list is drawn this tall, so the sizes can be compared by eye. */
const LARGEST_SIDE = 24;

interface Sheet {
    x: number;
    y: number;
    width: number;
    height: number;
}

const SHEETS: Record<'portrait' | 'landscape', Sheet & { lines: number[] }> = {
    portrait: { x: 10, y: 3, width: 14, height: 22, lines: [12, 15, 18, 21] },
    landscape: { x: 6, y: 7, width: 22, height: 14, lines: [12.5, 15.5, 18.5] },
};

const Svg = ({ children }: { children: ReactNode }) => (
    <svg
        width={WIDTH}
        height={HEIGHT}
        viewBox={`0 0 ${WIDTH} ${HEIGHT}`}
        aria-hidden="true"
        style={{ display: 'block', flex: '0 0 auto' }}
    >
        {children}
    </svg>
);

const Paper = ({ x, y, width, height, lines }: Sheet & { lines: number[] }) => {
    const right = x + width;
    const fold = Math.min(CORNER, width / 3);

    return (
        <>
            <path
                d={`M ${x} ${y} H ${right - fold} L ${right} ${y + fold} V ${y + height} H ${x} Z`}
                fill="#ffffff"
                stroke={INK}
                strokeWidth={0.9}
                strokeLinejoin="round"
            />
            <path
                d={`M ${right - fold} ${y} V ${y + fold} H ${right}`}
                fill="#f1f3f5"
                stroke={INK}
                strokeWidth={0.9}
                strokeLinejoin="round"
            />
            <g stroke={FAINT} strokeWidth={1.2} strokeLinecap="round">
                {lines.map((line, index) => (
                    <line
                        key={line}
                        x1={x + 2.5}
                        y1={line}
                        x2={right - 2.5 - (index == lines.length - 1 ? 3 : 0)}
                        y2={line}
                    />
                ))}
            </g>
        </>
    );
};

export const PagePictogram = ({ kind }: { kind: PageKind }) =>
    kind == 'custom' ? (
        <Svg>
            <rect
                x={10}
                y={4}
                width={14}
                height={20}
                fill="#ffffff"
                stroke={INK}
                strokeWidth={0.9}
                strokeDasharray="2 1.5"
            />
            <g stroke={BLUE} strokeWidth={1.4} strokeLinecap="round">
                <line x1={17} y1={11} x2={17} y2={17} />
                <line x1={14} y1={14} x2={20} y2={14} />
            </g>
        </Svg>
    ) : (
        <Svg>
            <Paper {...SHEETS[kind]} />
        </Svg>
    );

const A4_WIDTH = 11906;
const A4_HEIGHT = 16838;
const MARGIN_PAGE_WIDTH = 17;
const MARGIN_PAGE_HEIGHT = 24;

/** An A4 sheet with its text block inset by the margins (in twips), so Narrow, Normal and Wide can be told apart. */
export const MarginPictogram = ({
    margins,
}: {
    margins: { top: number; right: number; bottom: number; left: number };
}) => {
    const sx = MARGIN_PAGE_WIDTH / A4_WIDTH;
    const sy = MARGIN_PAGE_HEIGHT / A4_HEIGHT;
    const pageX = (WIDTH - MARGIN_PAGE_WIDTH) / 2;
    const pageY = (HEIGHT - MARGIN_PAGE_HEIGHT) / 2;
    const x = pageX + margins.left * sx;
    const y = pageY + margins.top * sy;
    const width = MARGIN_PAGE_WIDTH - (margins.left + margins.right) * sx;
    const height = MARGIN_PAGE_HEIGHT - (margins.top + margins.bottom) * sy;
    const lines: number[] = [];

    for (let line = y + 2.2; line <= y + height - 1.2; line += LINE_STEP) lines.push(line);

    return (
        <Svg>
            <rect
                x={pageX}
                y={pageY}
                width={MARGIN_PAGE_WIDTH}
                height={MARGIN_PAGE_HEIGHT}
                fill="#ffffff"
                stroke={INK}
                strokeWidth={0.9}
            />
            <rect x={x} y={y} width={width} height={height} fill="#e7f5ff" stroke={BLUE} strokeWidth={0.7} />
            <g stroke="#a5d8ff" strokeWidth={1} strokeLinecap="round">
                {lines.map((line, index) => (
                    <line
                        key={line}
                        x1={x + 1.2}
                        y1={line}
                        x2={x + width - 1.2 - (index == lines.length - 1 ? 2 : 0)}
                        y2={line}
                    />
                ))}
            </g>
        </Svg>
    );
};

/** `width` and `height` are the paper's, in any one unit; `largest` is the longest side in the list. */
export const PageSizePictogram = ({
    width,
    height,
    largest,
}: {
    width: number;
    height: number;
    largest: number;
}) => {
    const scale = LARGEST_SIDE / Math.max(largest, width, height);
    const w = width * scale;
    const h = height * scale;
    const x = (WIDTH - w) / 2;
    const y = (HEIGHT - h) / 2;
    const lines: number[] = [];

    for (let line = y + CORNER + 3; line <= y + h - 2.5; line += LINE_STEP) lines.push(line);

    return (
        <Svg>
            <Paper x={x} y={y} width={w} height={h} lines={lines} />
        </Svg>
    );
};
