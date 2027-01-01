// The color picker content shared by the Font Color control (Ribbon.tsx) and
// the Watermark dialog (dialogs.tsx): an "Automatic" reset, a swatch grid, a
// hex input, and a "More Colors..." button that opens the full picker.
import React from 'react';
import { Button, ColorPicker, Stack, Text } from '@mantine/core';
import { modals } from '@mantine/modals';

import type { PaletteColor } from '../../core/editor.constants';

const HEX_PATTERN = /^#?[0-9A-Fa-f]{6}$/;
const HEX_SHORT_PATTERN = /^#?[0-9A-Fa-f]{3}$/;

const isValidHex = (value: string) => HEX_PATTERN.test(value) || HEX_SHORT_PATTERN.test(value);
const withHash = (value: string) => (value.startsWith('#') ? value : `#${value}`);

// Higher than any host popover/dialog the panel is embedded in (e.g. the
// Watermark dialog's own zIndex), and than the app's sticky top bar.
const FULL_PICKER_Z_INDEX = 10050;

const FullColorPicker = ({
    initial,
    colors,
    onSelect,
}: {
    initial: string;
    colors: PaletteColor[];
    onSelect(color: string): void;
}) => {
    const [pickedColor, setPickedColor] = React.useState(initial);

    return (
        <Stack align="center" gap="sm" py="md">
            <ColorPicker
                value={pickedColor}
                onChange={setPickedColor}
                format="hex"
                swatches={colors.map((c) => c.color)}
                swatchesPerRow={10}
                size="md"
            />
            <input
                type="text"
                value={pickedColor}
                onChange={(e) => setPickedColor(e.target.value)}
                placeholder="Hex color (e.g. #FF5733)"
                style={{
                    width: '100%',
                    padding: '8px 12px',
                    fontSize: '12px',
                    border: '1px solid #d0d0d0',
                    borderRadius: '4px',
                    boxSizing: 'border-box',
                    fontFamily: 'monospace',
                }}
            />
            <Button
                fullWidth
                onClick={() => {
                    if (isValidHex(pickedColor)) onSelect(withHash(pickedColor));
                }}
            >
                Select
            </Button>
        </Stack>
    );
};

/** Opened through the app's ModalsProvider, so it outlives the menu/popover that hosted the panel. */
const openFullPicker = (initial: string, colors: PaletteColor[], onSelect: (color: string) => void) => {
    const modalId = modals.open({
        title: 'Pick a Color',
        centered: true,
        size: 'sm',
        zIndex: FULL_PICKER_Z_INDEX,
        children: (
            <FullColorPicker
                initial={initial}
                colors={colors}
                onSelect={(color) => {
                    onSelect(color);
                    modals.close(modalId);
                }}
            />
        ),
    });
};

export interface ColorPickerPanelProps {
    /** The swatch grid's colors, e.g. COLOR_PALETTES.text.colors. */
    colors: PaletteColor[];
    /** Label on the "Automatic"/"No color" reset button. */
    clearLabel: string;
    /** Currently applied color; '' shows the reset button as active. */
    value: string;
    /** Called with '' for the reset button, or a '#rrggbb' hex otherwise. */
    onChange(color: string): void;
    /** Called after a color is committed (swatch click, Enter, Select…). */
    onAfterChange?(): void;
    /** Word's live preview: a swatch's color while it is hovered, null once it is not (or is picked). */
    onPreview?(color: string | null): void;
    /** Called when "More Colors..." is clicked, e.g. to close the host popover/menu. */
    onOpenFullPicker?(): void;
    /** Bump this (e.g. on reopen) to reset the hex input back to `value`. */
    resetToken?: number | string;
    disabled?: boolean;
    /** Width of the swatch/hex/buttons column; the "More Colors" modal is unaffected. */
    width?: number | string;
    /** Focus the hex input on mount — appropriate for a freshly opened popover,
     * not for a panel embedded inline among other fields (e.g. a dialog). */
    autoFocusHex?: boolean;
}

export const ColorPickerPanel = ({
    colors,
    clearLabel,
    value,
    onChange,
    onAfterChange,
    onPreview,
    onOpenFullPicker,
    resetToken,
    disabled = false,
    width = 230,
    autoFocusHex = true,
}: ColorPickerPanelProps) => {
    const active = value?.toLowerCase() || '';
    const [hexInput, setHexInput] = React.useState(active || '');

    React.useEffect(() => {
        setHexInput(active || '');
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [resetToken]);

    // A panel closed mid-hover must not leave its preview painted.
    const onPreviewRef = React.useRef(onPreview);
    React.useEffect(() => {
        onPreviewRef.current = onPreview;
    });
    React.useEffect(() => () => onPreviewRef.current?.(null), []);

    const commit = (color: string) => {
        onPreview?.(null);
        onChange(color);
        onAfterChange?.();
    };

    const commitHexInput = () => {
        if (isValidHex(hexInput)) onChange(withHash(hexInput));
    };

    return (
        <div style={{ width, padding: '6px' }}>
            <Button
                fullWidth
                variant={active === '' ? 'light' : 'default'}
                size="xs"
                mb={6}
                onClick={() => commit('')}
                disabled={disabled}
                styles={{ root: { textAlign: 'left', height: 34 } }}
            >
                <Text size="xs" fw={active === '' ? 600 : 400}>
                    {clearLabel}
                </Text>
            </Button>

            <div
                style={{
                    display: 'grid',
                    gridTemplateColumns: 'repeat(10, 1fr)',
                    gap: '6px',
                    marginBottom: '8px',
                }}
                onMouseLeave={() => onPreview?.(null)}
            >
                {colors.map((color) => (
                    <button
                        key={color.key}
                        type="button"
                        title={color.label}
                        onClick={() => commit(color.color)}
                        disabled={disabled}
                        style={{
                            width: '100%',
                            aspectRatio: '1',
                            padding: 0,
                            border:
                                active === color.color.toLowerCase()
                                    ? '2px solid #000'
                                    : '1px solid rgba(0,0,0,0.2)',
                            borderRadius: '3px',
                            backgroundColor: color.color,
                            cursor: disabled ? 'not-allowed' : 'pointer',
                            opacity: disabled ? 0.5 : 1,
                            transition: 'border-color 0.15s ease',
                        }}
                        onMouseEnter={(e) => {
                            if (!disabled && active !== color.color.toLowerCase()) {
                                e.currentTarget.style.borderColor = 'rgba(0,0,0,0.4)';
                            }
                            if (!disabled) onPreview?.(color.color);
                        }}
                        onMouseLeave={(e) => {
                            e.currentTarget.style.borderColor =
                                active === color.color.toLowerCase() ? '#000' : 'rgba(0,0,0,0.2)';
                        }}
                    />
                ))}
            </div>

            <input
                type="text"
                value={hexInput}
                onChange={(e) => {
                    const val = e.target.value;
                    setHexInput(val);
                    if (isValidHex(val)) onChange(withHash(val));
                }}
                onClick={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    (e.currentTarget as HTMLInputElement).focus();
                    (e.currentTarget as HTMLInputElement).select();
                }}
                onBlur={commitHexInput}
                onKeyDown={(event) => {
                    if (event.key === 'Enter') {
                        commitHexInput();
                        onAfterChange?.();
                    }
                }}
                placeholder="Hex color (e.g. #FF5733)"
                autoFocus={autoFocusHex}
                style={{
                    width: '100%',
                    height: 34,
                    padding: '6px 8px',
                    fontSize: '12px',
                    border: '1px solid #ccc',
                    borderRadius: '3px',
                    boxSizing: 'border-box',
                    fontFamily: 'monospace',
                    marginBottom: '6px',
                    backgroundColor: '#fff',
                    color: '#000',
                    cursor: 'text',
                }}
            />

            <Button
                fullWidth
                variant="default"
                size="xs"
                styles={{ root: { height: 34 } }}
                onClick={() => {
                    onPreview?.(null);
                    openFullPicker(active || '#000000', colors, commit);
                    onOpenFullPicker?.();
                }}
                disabled={disabled}
            >
                🎨 More Colors...
            </Button>
        </div>
    );
};
