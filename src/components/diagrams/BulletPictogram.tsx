// A two-line bulleted list drawn with one bullet style, the picture beside its name in the
// Bulleted list style menu. Same size as TablePictogram, so the menu rows line up like the
// Table tab's picture lists.
const WIDTH = 34;
const HEIGHT = 28;
const ROWS = [8, 20];

export const BulletPictogram = ({ glyph }: { glyph: string }) => (
    <svg
        width={WIDTH}
        height={HEIGHT}
        viewBox={`0 0 ${WIDTH} ${HEIGHT}`}
        aria-hidden="true"
        style={{ display: 'block', flex: '0 0 auto' }}
    >
        {ROWS.map((y) => (
            <g key={y}>
                <text x={5} y={y + 4} fontSize={11} textAnchor="middle" fill="currentColor">
                    {glyph}
                </text>
                <rect x={12} y={y - 1} width={20} height={2} rx={1} fill="currentColor" opacity={0.35} />
            </g>
        ))}
    </svg>
);
