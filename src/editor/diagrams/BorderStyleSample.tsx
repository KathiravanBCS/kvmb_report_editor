// A line drawn in a CSS border style, shown in place of the style's name — the way the Underline menu previews its styles.
// The name stays available as a tooltip, or beside the line with showLabel.
import { Text } from '@mantine/core';

const nameOf = (style: string) => style.charAt(0).toUpperCase() + style.slice(1);

export const BorderStyleSample = ({
    style,
    label = nameOf(style),
    width = 72,
    showLabel = false,
}: {
    style: string;
    label?: string;
    width?: number;
    showLabel?: boolean;
}) =>
    style == 'none' ? (
        <Text size="xs">None</Text>
    ) : showLabel ? (
        <span title={label} style={{ display: 'flex', alignItems: 'center', gap: 14, padding: '4px 0' }}>
            <span
                aria-hidden="true"
                style={{ display: 'block', flex: '0 0 auto', width, height: 0, borderTop: `4px ${style} currentColor` }}
            />
            <Text size="xs" component="span">
                {label}
            </Text>
        </span>
    ) : (
        <span title={label} style={{ display: 'block', width, padding: '6px 0' }}>
            <span
                aria-hidden="true"
                style={{ display: 'block', height: 0, borderTop: `4px ${style} currentColor` }}
            />
        </span>
    );
