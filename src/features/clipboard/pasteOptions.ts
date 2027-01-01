// Word's "Paste Options" button, for the two choices that matter when the clipboard holds
// formatted markup: keep the source's look, or take on the destination's styles.
//
// The plugin only watches. It remembers what was pasted, tells the host (through `onChange`)
// that the button should show, and — when the author picks the other choice — undoes the paste
// and runs it again from the same clipboard data. Nothing is read from the live clipboard, so
// the choice still works after the author has copied something else.

import { ChangeSource } from 'roosterjs-content-model-dom';
import { paste } from 'roosterjs-content-model-core';

import type {
    ClipboardData,
    ContentModelBlockFormat,
    EditorPlugin,
    FormatParser,
    IEditor,
    PasteType,
    PluginEvent,
    Snapshot,
} from 'roosterjs-content-model-types';

/** The two paste behaviours the button offers. */
export type FormattedPasteType = Extract<PasteType, 'normal' | 'mergeFormat'>;

export interface PasteOptionsState {
    /** What the paste on screen was done with. */
    pasteType: FormattedPasteType;
}

export interface PasteOptionsAnchor {
    left: number;
    top: number;
}

/** Edits a paste makes itself, right after the paste, that must not end the offer. */
const FOLLOW_UP_OF_PASTE = new Set(['paste', 'wordPasteOutline']);

const MODIFIER_KEYS = new Set(['Control', 'Shift', 'Alt', 'Meta', 'AltGraph', 'CapsLock']);

/**
 * What a paragraph looks like by the document it came from rather than by what it says: how it is
 * aligned, spaced and indented. Word counts these as part of a paragraph's style, so "use destination
 * styles" drops them. Emphasis (bold, italic, underline), links and list structure are not here.
 */
const SOURCE_PARAGRAPH_LOOK: (keyof ContentModelBlockFormat)[] = [
    'textAlign',
    'textIndent',
    'lineHeight',
    'marginTop',
    'marginBottom',
    'marginLeft',
    'marginRight',
    'paddingTop',
    'paddingBottom',
    'paddingLeft',
    'paddingRight',
    'backgroundColor',
];

const dropSourceParagraphLook: FormatParser<ContentModelBlockFormat> = (format) => {
    for (const key of SOURCE_PARAGRAPH_LOOK) delete format[key];
};

/**
 * Elements whose look comes from the browser's own stylesheet rather than from a style on them, so
 * clearing the formats leaves them looking as they did: a <mark> stays yellow. They are replaced by
 * what they hold.
 */
const BROWSER_STYLED_ELEMENTS = 'mark';

const unwrapBrowserStyled = (fragment: ParentNode) => {
    for (const element of Array.from(fragment.querySelectorAll(BROWSER_STYLED_ELEMENTS))) {
        element.replaceWith(...Array.from(element.childNodes));
    }
};

const isFormattedPasteType = (type: PasteType): type is FormattedPasteType =>
    type == 'normal' || type == 'mergeFormat';

export class PasteOptionsPlugin implements EditorPlugin {
    private editor: IEditor | null = null;
    private clipboard: ClipboardData | null = null;
    private pasteType: PasteType = 'normal';
    private anchor: Range | null = null;
    /** The document, caret included, as it stood the moment before the paste on screen. */
    private before: Snapshot | null = null;
    private repasting = false;

    constructor(private readonly onChange: (state: PasteOptionsState | null) => void) {}

    getName() {
        return 'KvmbPasteOptions';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
        this.clipboard = null;
        this.before = null;
        this.anchor = null;
    }

    /** Viewport position just under the end of the pasted content, or null when it is not on screen. */
    getAnchor(): PasteOptionsAnchor | null {
        const range = this.anchor;
        if (!range) return null;

        try {
            const rects = range.getClientRects();
            const rect =
                rects.length > 0
                    ? rects[rects.length - 1]
                    : (range.startContainer instanceof Element
                          ? range.startContainer
                          : range.startContainer.parentElement
                      )?.getBoundingClientRect();

            if (!rect || (rect.width == 0 && rect.height == 0 && rect.top == 0 && rect.left == 0)) {
                return null;
            }

            return { left: rect.right, top: rect.bottom };
        } catch {
            return null;
        }
    }

    /** Redo the last paste as `type`: put the document back as it was, then paste the same clipboard again. */
    choose(type: FormattedPasteType) {
        const editor = this.editor;
        const clipboard = this.clipboard;
        const before = this.before;

        if (!editor || editor.isDisposed() || !clipboard || !before || type == this.pasteType) return;

        this.dismiss();
        editor.focus();

        // Step the history back over the paste, so the new one replaces it instead of stacking on it.
        const history = editor.getSnapshotsManager();
        if (history.hasNewContent) editor.takeSnapshot();
        history.move(-1);

        // Restored from the snapshot taken for this paste, not from the history entry the step above
        // lands on. RoosterJS does not keep a second snapshot when the text has not changed since the
        // last one, so that entry can carry an older caret and the paste would land somewhere else.
        editor.restoreSnapshot(before);

        // RoosterJS keeps the document as it was before the first paste and puts it back on a
        // repeat paste of the same clipboard. That copy predates anything a plugin did in
        // `beforePaste` — change tracking redlines a replaced selection there — so restoring it
        // would silently undo that work. Forgetting it makes this paste start from what is on screen.
        clipboard.modelBeforePaste = undefined;

        this.repasting = true;

        try {
            paste(editor, clipboard, type);
        } finally {
            this.repasting = false;
        }
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor) return;

        switch (event.eventType) {
            case 'beforePaste':
                this.clipboard = event.clipboardData;
                this.pasteType = event.pasteType;

                // Runs after plugins ahead of this one, so it already holds whatever they did
                // before the paste (change tracking marks a replaced selection deleted).
                if (!this.repasting) this.before = this.editor.takeSnapshot();

                // Segment formats (typeface, size, color) are already taken from the caret by the merge
                // itself; this adds the paragraph side, which the merge leaves exactly as copied. Added
                // here, so it runs after the parsers the plugins ahead of this one register.
                if (event.pasteType == 'mergeFormat') unwrapBrowserStyled(event.fragment);

                if (event.pasteType == 'mergeFormat' && event.domToModelOption) {
                    const parsers = (event.domToModelOption.additionalFormatParsers ??= {});

                    (parsers.block ??= []).push(dropSourceParagraphLook);
                }
                return;

            case 'contentChanged':
                if (event.source == ChangeSource.Paste) {
                    this.show();
                } else if (!this.repasting && !FOLLOW_UP_OF_PASTE.has(event.formatApiName ?? '')) {
                    // Any other change to the document — a ribbon command, undo, a host control — ends the
                    // offer: choosing now would put back the document as it was before the paste and
                    // lose that change. Clicks and keys inside the editor are caught below; these are not.
                    this.dismiss();
                }
                return;

            // Anything the author does next means they have accepted the paste.
            case 'keyDown':
                if (!MODIFIER_KEYS.has(event.rawEvent.key)) this.dismiss();
                return;

            case 'mouseDown':
                this.dismiss();
                return;
        }
    }

    private show() {
        const editor = this.editor;
        const clipboard = this.clipboard;

        // With no markup on the clipboard, plain text has no source or destination style to pick between.
        if (!editor || !clipboard?.rawHtml || !isFormattedPasteType(this.pasteType)) {
            this.dismiss();
            return;
        }

        const selection = editor.getDOMSelection();

        this.anchor =
            selection?.type == 'range' ? selection.range.cloneRange() : null;

        if (!this.anchor) {
            this.dismiss();
            return;
        }

        this.anchor.collapse(false);
        this.onChange({ pasteType: this.pasteType });
    }

    private dismiss() {
        if (!this.anchor) return;

        this.anchor = null;
        this.onChange(null);
    }
}
