/*
 * Small drawings for the Image tab's menus: a photo that is inserted, turned or flipped, a swatch with
 * the shadow it will cast, and a bar as thick as the border width.
 */
import type { ReactNode } from 'react';

export type ImagePictogramKind =
    | 'file'
    | 'url'
    | 'left'
    | 'right'
    | 'horizontal'
    | 'vertical';

const WIDTH = 34;
const HEIGHT = 28;
const PHOTO_W = 20;
const PHOTO_H = 14;

const BLUE = '#228be6';
const SKY = '#e7f5ff';
const SKY_LINE = '#4dabf7';
const SUN = '#ffd43b';
const HILL = '#8ce99a';
const INK = '#868e96';

/** A small landscape with its sun and hill to one side, so a flip or a turn can be seen. */
const Photo = ({
    x,
    y,
    scale = 1,
    rotate = 0,
    flipX = false,
    flipY = false,
    ghost = false,
}: {
    x: number;
    y: number;
    scale?: number;
    rotate?: number;
    flipX?: boolean;
    flipY?: boolean;
    ghost?: boolean;
}) => (
    <g
        transform={`translate(${x} ${y}) rotate(${rotate}) scale(${flipX ? -scale : scale} ${flipY ? -scale : scale}) translate(${-PHOTO_W / 2} ${-PHOTO_H / 2})`}
        opacity={ghost ? 0.55 : 1}
    >
        <rect
            width={PHOTO_W}
            height={PHOTO_H}
            fill={SKY}
            stroke={SKY_LINE}
            strokeWidth={1}
            strokeDasharray={ghost ? '3 2' : undefined}
            vectorEffect="non-scaling-stroke"
        />
        <circle cx={5} cy={4.2} r={1.9} fill={SUN} />
        <polygon points={`0,${PHOTO_H} 6,6 10,10.5 13,7.5 ${PHOTO_W},${PHOTO_H}`} fill={HILL} />
    </g>
);

const Badge = ({ children }: { children: ReactNode }) => (
    <g>
        <circle cx={26} cy={21} r={5.4} fill={BLUE} />
        <g stroke="#ffffff" strokeWidth={1} strokeLinecap="round" strokeLinejoin="round" fill="none">
            {children}
        </g>
    </g>
);

const Curve = ({ side }: { side: 'left' | 'right' }) => (
    <g>
        <path d="M 26 20.5 Q 17 28 8 20.5" stroke={BLUE} strokeWidth={1.4} strokeLinecap="round" fill="none" />
        <polygon
            points={side == 'left' ? '6.6,19.4 7.1,23.3 10.4,19.7' : '27.4,19.4 26.9,23.3 23.6,19.7'}
            fill={BLUE}
        />
    </g>
);

const Axis = ({ vertical }: { vertical: boolean }) => (
    <line
        x1={vertical ? 4 : 17}
        y1={vertical ? 14 : 3}
        x2={vertical ? 30 : 17}
        y2={vertical ? 14 : 25}
        stroke={INK}
        strokeWidth={1}
        strokeDasharray="2 1.6"
    />
);

const art = (kind: ImagePictogramKind) => {
    switch (kind) {
        case 'file':
            return (
                <>
                    <Photo x={14} y={12} />
                    <Badge>
                        <line x1={26} y1={23.6} x2={26} y2={18.4} />
                        <polyline points="23.6,20.6 26,18.2 28.4,20.6" />
                    </Badge>
                </>
            );
        case 'url':
            return (
                <>
                    <Photo x={14} y={12} />
                    <Badge>
                        <circle cx={26} cy={21} r={3.2} />
                        <ellipse cx={26} cy={21} rx={1.3} ry={3.2} />
                        <line x1={22.8} y1={21} x2={29.2} y2={21} />
                    </Badge>
                </>
            );
        case 'left':
            return (
                <>
                    <Photo x={17} y={11} scale={0.85} rotate={-12} />
                    <Curve side="left" />
                </>
            );
        case 'right':
            return (
                <>
                    <Photo x={17} y={11} scale={0.85} rotate={12} />
                    <Curve side="right" />
                </>
            );
        case 'horizontal':
            return (
                <>
                    <Photo x={9.5} y={14} scale={0.62} />
                    <Photo x={24.5} y={14} scale={0.62} flipX ghost />
                    <Axis vertical={false} />
                </>
            );
        case 'vertical':
            return (
                <>
                    <Photo x={17} y={7.5} scale={0.62} />
                    <Photo x={17} y={20.5} scale={0.62} flipY ghost />
                    <Axis vertical />
                </>
            );
    }
};

export const ImagePictogram = ({ kind }: { kind: ImagePictogramKind }) => (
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

const BOX = { display: 'flex', alignItems: 'center', justifyContent: 'center', width: WIDTH, height: HEIGHT, flex: '0 0 auto' } as const;

/** The swatch carries the very shadow the option applies, so the list shows what the image will get. */
export const ShadowThumb = ({ shadow }: { shadow: string }) => (
    <span style={BOX} aria-hidden="true">
        <span
            style={{
                display: 'block',
                width: 18,
                height: 13,
                background: SKY,
                border: `1px solid ${SKY_LINE}`,
                boxShadow: shadow || 'none',
            }}
        />
    </span>
);

/** A bar as thick as the border it stands for. */
export const BorderWidthThumb = ({ pixels }: { pixels: number }) => (
    <span style={BOX} aria-hidden="true">
        <span style={{ display: 'block', width: WIDTH - 4, height: pixels, background: '#343a40' }} />
    </span>
);
