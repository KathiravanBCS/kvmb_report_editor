// A Word-style "Color: [dot] [hex]" field that opens the same swatches/hex/
// "More Colors…" panel as the Font Color control and the Watermark dialog,
// anchored to the field rather than embedded inline.
//
// Used by the Page Borders, Table Borders and List Marker Stylist dialogs,
// whose "Color"/"Colour" fields otherwise rendered Mantine's own ColorInput
// popover (gradient + hue slider, or a plain 5-column swatch grid) — a
// different picker from the rest of the app, and one liable to render
// clipped by its dialog or partly under the top bar.
import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Text } from '@mantine/core';
import { IconColorPicker } from '@tabler/icons-react';

import { ColorPickerPanel } from './ColorPickerPanel';
import { COLOR_PALETTES } from '../../core/editor.constants';

// Above any host dialog (none of the callers set a custom Modal zIndex, so
// Mantine's default of 200 applies) but below the 10050 that ColorPickerPanel's
// own "More Colors…" modal uses, so that still layers above this popup.
const ANCHORED_COLOR_FIELD_Z_INDEX = 10040;

export const AnchoredColorField = ({
    value,
    onChange,
    disabled = false,
    label = 'Color',
    automaticLabel = COLOR_PALETTES.text.clearLabel,
    placeholder,
    height = 30,
    fontSize = 12,
    labelSize = 'xs',
}: {
    /** '' reads as "no custom color" — the Automatic/reset state. */
    value: string;
    /** Receives '' when Automatic is chosen, or a '#rrggbb' hex otherwise;
     *  the caller decides what '' means for its own model (a literal default
     *  color, or "inherit"/undefined). */
    onChange(color: string): void;
    disabled?: boolean;
    /** Field label, e.g. "Color" or "Colour". */
    label?: string;
    /** Label on the reset button at the top of the panel, e.g. "Automatic" or
     *  "Same as text". */
    automaticLabel?: string;
    /** Shown in the field in place of a hex value when `value` is ''. */
    placeholder?: string;
    height?: number;
    fontSize?: number;
    labelSize?: 'xs' | 'sm';
}) => {
    const fieldRef = useRef<HTMLButtonElement>(null);
    const [opened, setOpened] = useState(false);
    const [position, setPosition] = useState({ left: 0, top: 0 });

    useEffect(() => {
        if (!opened) return;

        const updatePosition = () => {
            const field = fieldRef.current;
            if (!field) return;

            const rect = field.getBoundingClientRect();
            const popupWidth = 360;
            const popupHeight = 270;
            const gap = 4;
            const left = Math.max(8, Math.min(rect.left, window.innerWidth - popupWidth - 8));
            const belowTop = rect.bottom + gap;
            const top =
                belowTop + popupHeight <= window.innerHeight - 8
                    ? belowTop
                    : Math.max(8, rect.top - popupHeight - gap);

            setPosition({ left, top });
        };

        const closeOnOutsideClick = (event: MouseEvent) => {
            const target = event.target as Node;
            if (fieldRef.current?.contains(target)) return;
            if ((target as HTMLElement).closest('[data-anchored-color-field]')) return;
            setOpened(false);
        };
        const closeOnEscape = (event: KeyboardEvent) => {
            if (event.key != 'Escape') return;
            // Stop here so the host dialog's own Escape handler (bound on
            // `window`, encountered later in the bubble phase) never sees this
            // keystroke — Escape should close only this popup, not the modal
            // underneath it.
            event.stopPropagation();
            setOpened(false);
        };

        updatePosition();
        window.addEventListener('resize', updatePosition);
        window.addEventListener('scroll', updatePosition, true);
        document.addEventListener('mousedown', closeOnOutsideClick);
        document.addEventListener('keydown', closeOnEscape);

        return () => {
            window.removeEventListener('resize', updatePosition);
            window.removeEventListener('scroll', updatePosition, true);
            document.removeEventListener('mousedown', closeOnOutsideClick);
            document.removeEventListener('keydown', closeOnEscape);
        };
    }, [opened]);

    const popup = opened
        ? createPortal(
              <div
                  data-anchored-color-field
                  style={{
                      position: 'fixed',
                      left: position.left,
                      top: position.top,
                      width: 360,
                      maxWidth: 'calc(100vw - 16px)',
                      background: '#fff',
                      border: '1px solid #ced4da',
                      borderRadius: 4,
                      boxShadow: '0 8px 24px rgba(0, 0, 0, 0.2)',
                      zIndex: ANCHORED_COLOR_FIELD_Z_INDEX,
                  }}
              >
                  <ColorPickerPanel
                      colors={COLOR_PALETTES.text.colors}
                      clearLabel={automaticLabel}
                      value={value}
                      onChange={onChange}
                      onAfterChange={() => setOpened(false)}
                      onOpenFullPicker={() => setOpened(false)}
                      width="348px"
                      resetToken={value}
                  />
              </div>,
              document.body
          )
        : null;

    return (
        <div>
            <Text size={labelSize} fw={500} mb={4}>
                {label}
            </Text>
            <button
                ref={fieldRef}
                type="button"
                disabled={disabled}
                onClick={() => setOpened((current) => !current)}
                style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 8,
                    width: '100%',
                    height,
                    padding: '0 8px',
                    border: '1px solid #ced4da',
                    borderRadius: 4,
                    background: disabled ? '#f1f3f5' : '#fff',
                    color: value ? '#212529' : '#868e96',
                    cursor: disabled ? 'not-allowed' : 'pointer',
                    textAlign: 'left',
                    fontSize,
                }}
            >
                <span
                    aria-hidden="true"
                    style={{
                        width: 14,
                        height: 14,
                        flex: '0 0 auto',
                        borderRadius: '50%',
                        backgroundColor: value || '#fff',
                        border: value ? '1px solid rgba(0, 0, 0, 0.25)' : '1px dashed #adb5bd',
                    }}
                />
                <span style={{ flex: 1, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {value || placeholder}
                </span>
                <IconColorPicker size={14} style={{ flex: '0 0 auto', opacity: 0.6 }} aria-hidden="true" />
            </button>
            {popup}
        </div>
    );
};
