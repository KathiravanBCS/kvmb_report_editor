// EditorStateNotifier: keeps the ribbon in sync with the caret. readSegmentFormat
// captures the formatting the ribbon's Copy formatting control remembers.
import { getFormatState } from 'roosterjs-content-model-api';

import type {
    ContentModelSegmentFormat,
    EditorPlugin,
    IEditor,
    PluginEvent,
} from 'roosterjs-content-model-types';

const STATE_EVENTS: PluginEvent['eventType'][] = [
    'editorReady',
    'contentChanged',
    'selectionChanged',
    'keyUp',
    'mouseUp',
    'input',
    'zoomChanged',
    'editImage',
    'findResultChanged',
];

// Notifies on editor state changes to update ribbon (selection, format, zoom, etc.)
export class EditorStateNotifier implements EditorPlugin {
    private editor: IEditor | null = null;

    constructor(
        private readonly onStateChange: () => void,
        private readonly onContentChange: () => void,
        /** Fired as soon as the content moves, ahead of the debounced change. */
        private readonly onLayoutDirty?: () => void
    ) {}

    getName() {
        return 'KvmbEditorStateNotifier';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor) return;

        if (STATE_EVENTS.indexOf(event.eventType) >= 0) {
            this.onStateChange();
        }

        if (event.eventType == 'contentChanged' || event.eventType == 'input') {
            this.onContentChange();
            this.onLayoutDirty?.();
        } else if (event.eventType == 'editorReady') {
            this.onLayoutDirty?.();
        }
    }
}

// Ctrl+Enter (Cmd+Enter on Mac) follows the link at the caret, the keyboard
// counterpart of the Ctrl+click the hyperlink plugin already handles; anywhere else
// it is Word's page break.
export class OpenLinkPlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    constructor(private readonly onNoLink?: () => void) {}

    getName() {
        return 'KvmbOpenLink';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        const editor = this.editor;

        if (!editor || event.eventType != 'keyDown') return;

        const raw = event.rawEvent;
        const modifier = editor.getEnvironment().isMac ? raw.metaKey : raw.ctrlKey;

        if (raw.key != 'Enter' || raw.defaultPrevented || !modifier || raw.shiftKey || raw.altKey) return;

        const selection = editor.getDOMSelection();
        const node = selection?.type == 'range' ? selection.range.commonAncestorContainer : null;
        const anchor = node && editor.getDOMHelper().findClosestElementAncestor(node, 'a[href]');
        const href = anchor?.getAttribute('href');

        if (!href && !this.onNoLink) return;

        raw.preventDefault();

        if (href) editor.getDocument().defaultView?.open(href, '_blank', 'noopener');
        else this.onNoLink?.();
    }
}

/** The character formatting under the caret, as a segment format. */
export const readSegmentFormat = (editor: IEditor): ContentModelSegmentFormat => {
    const state = getFormatState(editor);

    return {
        fontFamily: state.fontName,
        fontSize: state.fontSize,
        textColor: state.textColor,
        backgroundColor: state.backgroundColor,
        fontWeight: state.isBold ? 'bold' : 'normal',
        italic: !!state.isItalic,
        underline: !!state.isUnderline,
        strikethrough: !!state.isStrikeThrough,
        letterSpacing: state.letterSpacing,
    };
};

