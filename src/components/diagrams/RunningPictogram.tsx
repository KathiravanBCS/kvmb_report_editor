/*
 * Pages drawn for the Insert tab's Header, Footer and Page Number menus: the band that holds the
 * header or footer, what is in it, and where a page number sits.
 */
import type { ReactNode } from 'react';

export type RunningBand = 'header' | 'footer';
export type RunningKind = 'blank' | 'threeColumns' | 'edit' | 'remove' | 'byPage';
export type NumberAlign = 'left' | 'center' | 'right';
export type NumberStyle = 'plain' | 'pageOf' | 'accentBar' | 'remove' | 'format';

const WIDTH = 34;
const HEIGHT = 28;
const INK = '#868e96';
const FAINT = '#ced4da';
const BLUE = '#228be6';
const BLUE_LIGHT = '#d0ebff';
const RED = '#e03131';
const RED_LIGHT = '#ffe3e3';
const ORANGE = '#f08c00';
const ORANGE_LIGHT = '#ffe8cc';

const PAGE_X = 10;
const PAGE_Y = 3;
const PAGE_W = 14;
const PAGE_H = 22;
const BAND_H = 6;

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

const Sheet = () => (
    <rect x={PAGE_X} y={PAGE_Y} width={PAGE_W} height={PAGE_H} fill="#ffffff" stroke={INK} strokeWidth={0.9} />
);

/** The body text, drawn in the half of the page the header or footer does not occupy. */
const Body = ({ opposite }: { opposite: RunningBand }) => {
    const lines = opposite == 'footer' ? [12, 15, 18, 21] : [7.5, 10.5, 13.5, 16.5];

    return (
        <g stroke={FAINT} strokeWidth={1.2} strokeLinecap="round">
            {lines.map((y, index) => (
                <line key={y} x1={12.5} y1={y} x2={21.5 - (index == lines.length - 1 ? 3 : 0)} y2={y} />
            ))}
        </g>
    );
};

const bandY = (band: RunningBand) => (band == 'header' ? PAGE_Y : PAGE_Y + PAGE_H - BAND_H);
const bandMid = (band: RunningBand) => bandY(band) + BAND_H / 2;

const Band = ({ band, fill = BLUE_LIGHT, stroke = BLUE }: { band: RunningBand; fill?: string; stroke?: string }) => (
    <rect x={PAGE_X} y={bandY(band)} width={PAGE_W} height={BAND_H} fill={fill} stroke={stroke} strokeWidth={0.7} />
);

const Dash = ({ x1, x2, y, color = BLUE }: { x1: number; x2: number; y: number; color?: string }) => (
    <line x1={x1} y1={y} x2={x2} y2={y} stroke={color} strokeWidth={1.4} strokeLinecap="round" />
);

const Cross = ({ x, y }: { x: number; y: number }) => (
    <g stroke={RED} strokeWidth={1.3} strokeLinecap="round">
        <line x1={x - 1.8} y1={y - 1.8} x2={x + 1.8} y2={y + 1.8} />
        <line x1={x - 1.8} y1={y + 1.8} x2={x + 1.8} y2={y - 1.8} />
    </g>
);

const Pencil = () => <polygon points="25,10 26.2,7.2 30.2,3.2 31.8,4.8 27.8,8.8" fill={BLUE} />;

const TwoPages = ({ band }: { band: RunningBand }) => {
    const top = band == 'header';

    return (
        <>
            {[
                { x: 4, fill: BLUE_LIGHT, stroke: BLUE },
                { x: 18, fill: ORANGE_LIGHT, stroke: ORANGE },
            ].map(({ x, fill, stroke }) => (
                <g key={x}>
                    <rect x={x} y={5} width={12} height={18} fill="#ffffff" stroke={INK} strokeWidth={0.9} />
                    <rect x={x} y={top ? 5 : 18} width={12} height={5} fill={fill} stroke={stroke} strokeWidth={0.7} />
                    <g stroke={FAINT} strokeWidth={1.1} strokeLinecap="round">
                        <line x1={x + 2} y1={top ? 14 : 9} x2={x + 10} y2={top ? 14 : 9} />
                        <line x1={x + 2} y1={top ? 17 : 12} x2={x + 7} y2={top ? 17 : 12} />
                    </g>
                </g>
            ))}
        </>
    );
};

export const RunningPictogram = ({ band, kind }: { band: RunningBand; kind: RunningKind }) => {
    if (kind == 'byPage') {
        return (
            <Svg>
                <TwoPages band={band} />
            </Svg>
        );
    }

    const y = bandMid(band);

    return (
        <Svg>
            <Sheet />
            <Body opposite={band == 'header' ? 'footer' : 'header'} />
            {kind == 'remove' ? (
                <>
                    <Band band={band} fill={RED_LIGHT} stroke={RED} />
                    <Cross x={17} y={y} />
                </>
            ) : (
                <>
                    <Band band={band} />
                    {kind == 'threeColumns' ? (
                        <>
                            <Dash x1={12.3} x2={14.8} y={y} />
                            <Dash x1={15.8} x2={18.2} y={y} />
                            <Dash x1={19.2} x2={21.7} y={y} />
                        </>
                    ) : (
                        <Dash x1={12.5} x2={18} y={y} />
                    )}
                    {kind == 'edit' && <Pencil />}
                </>
            )}
        </Svg>
    );
};

const ALIGN_X: Record<NumberAlign, { x: number; anchor: 'start' | 'middle' | 'end' }> = {
    left: { x: 12.5, anchor: 'start' },
    center: { x: 17, anchor: 'middle' },
    right: { x: 21.5, anchor: 'end' },
};

const Digit = ({
    x,
    y,
    anchor,
    size = 8,
    color = BLUE,
    children,
}: {
    x: number;
    y: number;
    anchor: 'start' | 'middle' | 'end';
    size?: number;
    color?: string;
    children: ReactNode;
}) => (
    <text
        x={x}
        y={y}
        textAnchor={anchor}
        fontSize={size}
        fontWeight={700}
        fill={color}
        fontFamily="system-ui, -apple-system, 'Segoe UI', sans-serif"
    >
        {children}
    </text>
);

/** Where a page number sits on the sheet, and how it is written. */
export const PageNumberPictogram = ({
    place,
    align,
    style,
}: {
    place: RunningBand;
    align: NumberAlign;
    style: NumberStyle;
}) => {
    const baseline = place == 'header' ? 9.8 : 24;
    const { x, anchor } = ALIGN_X[align];

    if (style == 'format') {
        return (
            <Svg>
                {[
                    { x: 4, digit: '5', side: 'start' as const },
                    { x: 18, digit: '6', side: 'end' as const },
                ].map(({ x: left, digit, side }) => (
                    <g key={left}>
                        <rect x={left} y={5} width={12} height={18} fill="#ffffff" stroke={INK} strokeWidth={0.9} />
                        <g stroke={FAINT} strokeWidth={1.1} strokeLinecap="round">
                            <line x1={left + 2} y1={9} x2={left + 10} y2={9} />
                            <line x1={left + 2} y1={12} x2={left + 7} y2={12} />
                        </g>
                        <Digit x={side == 'start' ? left + 2 : left + 10} y={21} anchor={side} size={6.5}>
                            {digit}
                        </Digit>
                    </g>
                ))}
            </Svg>
        );
    }

    return (
        <Svg>
            <Sheet />
            <Body opposite={place == 'header' ? 'footer' : 'header'} />
            {style == 'plain' && (
                <Digit x={x} y={baseline} anchor={anchor}>
                    1
                </Digit>
            )}
            {style == 'pageOf' && (
                <Digit x={17} y={baseline} anchor="middle" size={5.8}>
                    1/5
                </Digit>
            )}
            {style == 'accentBar' && (
                <>
                    <Digit x={14.6} y={baseline} anchor="end">
                        1
                    </Digit>
                    <line x1={16} y1={baseline - 6} x2={16} y2={baseline + 0.4} stroke={BLUE} strokeWidth={1.2} />
                    <Dash x1={17.6} x2={21.8} y={baseline - 1.4} color={FAINT} />
                </>
            )}
            {style == 'remove' && (
                <>
                    <Digit x={17} y={baseline} anchor="middle" color={FAINT}>
                        1
                    </Digit>
                    <Cross x={17} y={baseline - 2.8} />
                </>
            )}
        </Svg>
    );
};
