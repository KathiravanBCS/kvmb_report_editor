import type { EditorPlugin, IEditor, PluginEvent } from 'roosterjs-content-model-types';

export type WordShortcutAction =
    | 'alignLeft'
    | 'alignCenter'
    | 'alignRight'
    | 'justify'
    | 'lineSingle'
    | 'lineOneAndHalf'
    | 'lineDouble'
    | 'indent'
    | 'outdent'
    | 'normalText'
    | 'heading1'
    | 'heading2'
    | 'heading3'
    | 'bulletList'
    | 'subscript'
    | 'superscript'
    | 'allCaps'
    | 'doubleUnderline'
    | 'copyFormatting'
    | 'pasteFormatting'
    | 'insertLink'
    | 'findReplace'
    | 'comment'
    | 'footnote';

interface WordShortcut {
    action: WordShortcutAction;
    keys: string;
    label: string;
    /** Ctrl, or Cmd on Mac. */
    primary?: boolean;
    alt?: boolean;
    shift?: boolean;
    /** KeyboardEvent.which, the way ShortcutPlugin matches, so the key follows the physical key on any layout. */
    which: number[];
}

const EQUALS = [187, 61];

// Page break (Ctrl+Enter) is not here: OpenLinkPlugin owns that key and falls back to it.
export const WORD_SHORTCUTS: WordShortcut[] = [
    { action: 'alignLeft', keys: 'Ctrl + L', label: 'Align left', primary: true, which: [76] },
    { action: 'alignCenter', keys: 'Ctrl + E', label: 'Center', primary: true, which: [69] },
    { action: 'alignRight', keys: 'Ctrl + R', label: 'Align right', primary: true, which: [82] },
    { action: 'justify', keys: 'Ctrl + J', label: 'Justify', primary: true, which: [74] },
    { action: 'lineSingle', keys: 'Ctrl + 1', label: 'Single line spacing', primary: true, which: [49] },
    { action: 'lineDouble', keys: 'Ctrl + 2', label: 'Double line spacing', primary: true, which: [50] },
    { action: 'lineOneAndHalf', keys: 'Ctrl + 5', label: '1.5 line spacing', primary: true, which: [53] },
    { action: 'indent', keys: 'Ctrl + M', label: 'Increase indent', primary: true, which: [77] },
    { action: 'outdent', keys: 'Ctrl + Shift + M', label: 'Decrease indent', primary: true, shift: true, which: [77] },
    { action: 'normalText', keys: 'Ctrl + Alt + 0', label: 'Normal text', primary: true, alt: true, which: [48] },
    { action: 'heading1', keys: 'Ctrl + Alt + 1', label: 'Heading 1', primary: true, alt: true, which: [49] },
    { action: 'heading2', keys: 'Ctrl + Alt + 2', label: 'Heading 2', primary: true, alt: true, which: [50] },
    { action: 'heading3', keys: 'Ctrl + Alt + 3', label: 'Heading 3', primary: true, alt: true, which: [51] },
    { action: 'bulletList', keys: 'Ctrl + Shift + L', label: 'Bulleted list', primary: true, shift: true, which: [76] },
    { action: 'subscript', keys: 'Ctrl + =', label: 'Subscript', primary: true, which: EQUALS },
    { action: 'superscript', keys: 'Ctrl + Shift + =', label: 'Superscript', primary: true, shift: true, which: EQUALS },
    { action: 'allCaps', keys: 'Ctrl + Shift + A', label: 'All capitals', primary: true, shift: true, which: [65] },
    { action: 'doubleUnderline', keys: 'Ctrl + Shift + D', label: 'Double underline', primary: true, shift: true, which: [68] },
    { action: 'copyFormatting', keys: 'Ctrl + Shift + C', label: 'Copy formatting', primary: true, shift: true, which: [67] },
    { action: 'pasteFormatting', keys: 'Ctrl + Shift + V', label: 'Paste formatting', primary: true, shift: true, which: [86] },
    { action: 'insertLink', keys: 'Ctrl + K', label: 'Insert link', primary: true, which: [75] },
    { action: 'findReplace', keys: 'Ctrl + F', label: 'Find', primary: true, which: [70] },
    { action: 'findReplace', keys: 'Ctrl + H', label: 'Replace', primary: true, which: [72] },
    { action: 'comment', keys: 'Ctrl + Alt + M', label: 'New comment', primary: true, alt: true, which: [77] },
    { action: 'footnote', keys: 'Ctrl + Alt + F', label: 'Insert footnote', primary: true, alt: true, which: [70] },
];

/** Chrome's own keys with no editor action behind them (Word's Font dialog): swallowed, so a bookmark does not open mid-edit. */
const CHROME_ONLY_KEYS = [68];

export const findWordShortcut = (raw: KeyboardEvent, isMac: boolean) => {
    // AltGr is Ctrl+Alt to the browser, and types characters on many layouts.
    if (raw.isComposing || raw.getModifierState?.('AltGraph')) return undefined;

    const primary = isMac ? raw.metaKey : raw.ctrlKey;
    const stray = isMac ? raw.ctrlKey : raw.metaKey;

    if (stray) return undefined;

    return WORD_SHORTCUTS.find(
        (shortcut) =>
            !!shortcut.primary == primary &&
            !!shortcut.alt == raw.altKey &&
            !!shortcut.shift == raw.shiftKey &&
            shortcut.which.includes(raw.which)
    );
};

/** Ctrl+D without Shift or Alt, which Chrome would answer with its bookmark dialog. */
export const isChromeOnlyKey = (raw: KeyboardEvent, isMac: boolean) =>
    (isMac ? raw.metaKey && !raw.ctrlKey : raw.ctrlKey && !raw.metaKey) &&
    !raw.shiftKey &&
    !raw.altKey &&
    CHROME_ONLY_KEYS.includes(raw.which);

/** Word's own keys, which ShortcutPlugin cannot match: it has no Ctrl+Alt, and no Ctrl+digit with Shift off. */
export class WordShortcutPlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    constructor(private readonly run: (action: WordShortcutAction) => void) {}

    getName() {
        return 'KvmbWordShortcut';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    willHandleEventExclusively(event: PluginEvent) {
        return event.eventType == 'keyDown' && !!this.find(event.rawEvent);
    }

    onPluginEvent(event: PluginEvent) {
        if (event.eventType != 'keyDown') return;

        const shortcut = this.find(event.rawEvent);
        if (!shortcut) return;

        event.rawEvent.preventDefault();
        this.run(shortcut.action);
    }

    private find(raw: KeyboardEvent) {
        return this.editor ? findWordShortcut(raw, !!this.editor.getEnvironment().isMac) : undefined;
    }
}
