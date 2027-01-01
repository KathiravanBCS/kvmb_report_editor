// Closes gaps in RoosterJS's undo bookkeeping: typed text lost on redo, edits made outside it, and
// steps that change nothing visible.
import type { EditorPlugin, IEditor, PluginEvent, Snapshot } from 'roosterjs-content-model-types';

import { removePaginationArtifacts } from '../pagination/PaginationEngine';
import { removeHighlights } from '../references/model';

/** Row classes the table layout adds where a page break closes a split row. */
const SPLIT_EDGE_CLASS = /\bkvmb-ae-split-(top|bottom)\b/g;

const SELECTION_ID = /^(image|table)_\d+$/;

const keys = new WeakMap<Snapshot, string>();

/**
 * A snapshot's content without anything the layout or the comment margin paints on top of it.
 * Snapshots are whole-DOM strings, so two that differ only by where a page break fell or which
 * text a comment lit up read as different to RoosterJS and each take an undo step.
 */
const contentKey = (snapshot: Snapshot): string => {
    const known = keys.get(snapshot);
    if (known != undefined) return known;

    const body = new DOMParser().parseFromString(snapshot.html, 'text/html').body;

    removePaginationArtifacts(body);
    removeHighlights(body);

    for (const el of Array.from(body.querySelectorAll('[class*="kvmb-ae-split"]'))) {
        el.className = el.className.replace(SPLIT_EDGE_CLASS, '').trim();
        if (!el.className) el.removeAttribute('class');
    }

    // Ids RoosterJS gives a selected image or table so a snapshot can name it again.
    for (const el of Array.from(body.querySelectorAll('img[id^="image_"], table[id^="table_"]'))) {
        if (SELECTION_ID.test(el.id)) el.removeAttribute('id');
    }

    body.normalize();

    const key = body.innerHTML;
    keys.set(snapshot, key);

    return key;
};

/**
 * Undo that lands on a visibly different document. A step whose content matches the one being
 * left is skipped, since pressing Ctrl+Z for it would appear to do nothing.
 */
export const undoStep = (editor: IEditor): void => {
    editor.focus();

    const snapshots = editor.getSnapshotsManager();
    if (snapshots.hasNewContent) editor.takeSnapshot();

    let target = snapshots.move(-1);
    if (!target) return;

    // Stepping forward and back again hands over the snapshot being left without moving.
    const leaving = snapshots.move(1);
    snapshots.move(-1);

    if (leaving) {
        const leavingKey = contentKey(leaving);

        while (target && snapshots.canMove(-1) && contentKey(target) == leavingKey) {
            target = snapshots.move(-1);
        }
    }

    if (target) editor.restoreSnapshot(target);
};

/** Redo, stepping over states that match the one being left, as undoStep does. */
export const redoStep = (editor: IEditor): void => {
    editor.focus();

    const snapshots = editor.getSnapshotsManager();

    let target = snapshots.move(1);
    if (!target) return;

    const leaving = snapshots.move(-1);
    snapshots.move(1);

    if (leaving) {
        const leavingKey = contentKey(leaving);

        while (target && snapshots.canMove(1) && contentKey(target) == leavingKey) {
            target = snapshots.move(1);
        }
    }

    if (target) editor.restoreSnapshot(target);
};

/**
 * Runs `work` as one undo step. For edits RoosterJS does not see — a footnote's body, a comment
 * marker — which sit in no snapshot of their own: undo would drop them without a trace and redo
 * could not bring them back. Edits made through formatContentModel do not need this; setting
 * `skipUndoSnapshot` inside one that is part of `work` keeps it from adding steps of its own.
 */
export const asUndoStep = <T>(editor: IEditor, work: () => T): T => {
    editor.takeSnapshot();

    try {
        return work();
    } finally {
        editor.takeSnapshot();
    }
};

/** The api name keyboardInput formats under when it deletes a selection to type over it. */
const OVERTYPE_API = 'handleInputKey';

/**
 * Typing over a selection.
 *
 * keyboardInput snapshots the document, deletes the selection and leaves a selected
 * zero-width space for the browser to replace with the typed character. UndoPlugin then
 * sees that selection on keypress and snapshots the placeholder as a second undo step, and
 * having just snapshotted it does not mark the document as changed — so the character is in
 * no snapshot: redo brings back the placeholder and Ctrl+Z needs a second press to show
 * the text again.
 *
 * This takes that keypress from UndoPlugin and does what it does for ordinary typing:
 * clear redo and mark the document changed. Nothing else listens for keyPress.
 */
export class UndoHistoryPlugin implements EditorPlugin {
    private editor: IEditor | null = null;
    private overtyping = false;

    getName() {
        return 'KvmbUndoHistory';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    willHandleEventExclusively(event: PluginEvent) {
        return event.eventType == 'keyPress' && this.overtyping;
    }

    onPluginEvent(event: PluginEvent) {
        const editor = this.editor;
        if (!editor) return;

        switch (event.eventType) {
            case 'contentChanged':
                if (event.formatApiName == OVERTYPE_API) this.overtyping = true;
                break;

            case 'keyPress':
                if (this.overtyping) {
                    this.overtyping = false;

                    const snapshots = editor.getSnapshotsManager();
                    snapshots.clearRedo();
                    snapshots.hasNewContent = true;
                }
                break;

            // A keypress that never came (the key was cancelled) must not claim the next one.
            case 'keyUp':
            case 'mouseDown':
                this.overtyping = false;
                break;
        }
    }
}
