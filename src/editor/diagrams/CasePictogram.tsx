/*
 * A tile showing the letters a capitalization choice produces: "Aa", "aa", "AA" and "Aa Bb".
 */
export type CaseKind = 'sentence' | 'lowerCase' | 'upperCase' | 'capitalize';

const SAMPLES: Record<CaseKind, string> = {
    sentence: 'Aa',
    lowerCase: 'aa',
    upperCase: 'AA',
    capitalize: 'Aa Bb',
};

export const CasePictogram = ({ kind }: { kind: CaseKind }) => (
    <span
        aria-hidden="true"
        style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'center',
            flex: '0 0 auto',
            width: 34,
            height: 28,
            borderRadius: 4,
            border: '1px solid #dee2e6',
            background: '#f1f3f5',
            color: '#343a40',
            fontSize: kind == 'capitalize' ? 10 : 14,
            fontWeight: 700,
            whiteSpace: 'nowrap',
        }}
    >
        {SAMPLES[kind]}
    </span>
);
