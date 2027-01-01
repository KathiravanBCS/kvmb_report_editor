// The small "(Ctrl)" button that appears under freshly pasted content, as in Word, with the two
// choices for how that content should look: as it came, or in this document's own styles.
import React from 'react';
import { Menu, Portal } from '@mantine/core';
import { IconCheck, IconChevronDown, IconClipboard } from '@tabler/icons-react';

import type {
    FormattedPasteType,
    PasteOptionsAnchor,
    PasteOptionsState,
} from '../../features/clipboard/pasteOptions';

const CHOICES: { type: FormattedPasteType; label: string; hint: string }[] = [
    { type: 'normal', label: 'Keep source formatting', hint: 'Fonts, colors and sizes as copied' },
    { type: 'mergeFormat', label: 'Use destination styles', hint: 'Match the surrounding text' },
];

const BUTTON_SIZE = { width: 54, height: 26 };
const EDGE = 8;

export const PasteOptionsButton = ({
    state,
    getAnchor,
    onChoose,
}: {
    state: PasteOptionsState | null;
    getAnchor: () => PasteOptionsAnchor | null;
    onChoose: (type: FormattedPasteType) => void;
}) => {
    const [position, setPosition] = React.useState<PasteOptionsAnchor | null>(null);

    // Follows the pasted text while the page scrolls or resizes underneath the button.
    React.useEffect(() => {
        if (!state) {
            setPosition(null);
            return;
        }

        let frame = 0;

        const place = () => {
            frame = 0;

            const anchor = getAnchor();

            setPosition(
                anchor
                    ? {
                          left: Math.max(
                              EDGE,
                              Math.min(anchor.left, window.innerWidth - BUTTON_SIZE.width - EDGE)
                          ),
                          top: Math.max(
                              EDGE,
                              Math.min(anchor.top + 4, window.innerHeight - BUTTON_SIZE.height - EDGE)
                          ),
                      }
                    : null
            );
        };

        const schedule = () => {
            if (!frame) frame = requestAnimationFrame(place);
        };

        place();
        window.addEventListener('scroll', schedule, true);
        window.addEventListener('resize', schedule);

        return () => {
            if (frame) cancelAnimationFrame(frame);
            window.removeEventListener('scroll', schedule, true);
            window.removeEventListener('resize', schedule);
        };
    }, [state, getAnchor]);

    if (!state || !position) return null;

    return (
        <Portal>
            <div
                className="kvmb-ae-paste-options"
                style={{ left: position.left, top: position.top }}
                // Keeps the caret in the document while the button is used.
                onMouseDown={(event) => event.preventDefault()}
            >
                <Menu position="bottom-start" shadow="md" width={250} withinPortal>
                    <Menu.Target>
                        <button
                            type="button"
                            className="kvmb-ae-paste-options-button"
                            title="Paste options"
                            aria-label="Paste options"
                        >
                            <IconClipboard size={14} />
                            <IconChevronDown size={10} />
                        </button>
                    </Menu.Target>
                    <Menu.Dropdown onMouseDown={(event) => event.preventDefault()}>
                        <Menu.Label>Paste options</Menu.Label>
                        {CHOICES.map((choice) => (
                            <Menu.Item
                                key={choice.type}
                                leftSection={
                                    choice.type == state.pasteType ? (
                                        <IconCheck size={14} />
                                    ) : (
                                        <span style={{ width: 14, display: 'inline-block' }} />
                                    )
                                }
                                onClick={() => onChoose(choice.type)}
                            >
                                <div>{choice.label}</div>
                                <div className="kvmb-ae-paste-options-hint">{choice.hint}</div>
                            </Menu.Item>
                        ))}
                    </Menu.Dropdown>
                </Menu>
            </div>
        </Portal>
    );
};
