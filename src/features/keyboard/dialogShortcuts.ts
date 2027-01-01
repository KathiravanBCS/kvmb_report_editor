import type { ShortcutCommand } from 'roosterjs-content-model-plugins';
import type { RibbonContext } from '../../core/editor.types';

export type DialogShortcut = 'pageSetup';

// Only Page setup: the other Alt+Shift+letter dialog keys clashed with the browser and were removed.
// Key codes, as ShortcutPlugin matches on `which`.
export const DIALOG_SHORTCUTS: { action: DialogShortcut; which: number; keys: string; label: string }[] = [
    { action: 'pageSetup', which: 80, keys: 'Alt + Shift + P', label: 'Page setup' },
];

export const findDialogShortcut = (raw: KeyboardEvent) =>
    raw.altKey && raw.shiftKey && !raw.ctrlKey && !raw.metaKey
        ? DIALOG_SHORTCUTS.find(({ which }) => which == raw.which)
        : undefined;

export const dialogShortcutCommands = (run: (action: DialogShortcut) => void): ShortcutCommand[] =>
    DIALOG_SHORTCUTS.map(({ action, which }) => ({
        shortcutKey: { modifierKey: 'alt', shiftKey: true, which },
        onClick: () => run(action),
    }));

/** Same entry point as the ribbon button; a locked document opens none of them. */
export const runDialogShortcut = (action: DialogShortcut, ctx: RibbonContext) => {
    if (ctx.readOnly) return;

    ctx.dialogs[action]();
};
