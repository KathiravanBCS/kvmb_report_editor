// Two editor plugins: one strips pagination artifacts from pasted content, the
// other keeps the caret from stalling beside a page break — and, through
// getSelectionGuard, hands the caret and the viewport back after a layout pass
// has moved the DOM under them.

import type { EditorPlugin, IEditor, PluginEvent } from 'roosterjs-content-model-types';

import { registerModelCacheGuard } from '../content-model/modelCache';
import { removePaginationArtifacts } from './PaginationEngine';
import { SPACER_ATTR } from './spacers';
import { getSyncLayout } from './syncLayout';

export class PaginationPastePlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    getName() {
        return 'KvmbPaginationPaste';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
    }

    dispose() {
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor || event.eventType != 'beforePaste') return;

        // Detached fragment: nothing the cache observer watches, nothing on the
        // undo stack.
        removePaginationArtifacts(event.fragment);
    }
}

/** How far to look for real content before giving up and letting the browser act. */
const MAX_SCAN = 64;

interface CaretPosition {
    node: Text;
    offset: number;
}

const isInSpacer = (node: Node | null): boolean => {
    const element = node?.nodeType == Node.TEXT_NODE ? node.parentElement : (node as Element | null);

    return !!element?.closest?.(`[${SPACER_ATTR}]`);
};

const isSpacer = (node: Node | null): boolean =>
    node?.nodeType == Node.ELEMENT_NODE && (node as Element).hasAttribute(SPACER_ATTR);

const textWalker = (root: Node) =>
    (root.ownerDocument ?? (root as Document)).createTreeWalker(root, NodeFilter.SHOW_TEXT, {
        acceptNode: (node) =>
            isInSpacer(node) || !(node as Text).length
                ? NodeFilter.FILTER_REJECT
                : NodeFilter.FILTER_ACCEPT,
    });

/** First or last usable text node within `node`, ignoring anything in a spacer. */
const textWithin = (node: Node, last: boolean): Text | null => {
    if (isInSpacer(node)) return null;
    if (node.nodeType == Node.TEXT_NODE) return (node as Text).length ? (node as Text) : null;

    const walker = textWalker(node);
    if (!last) return walker.nextNode() as Text | null;

    let found: Text | null = null;
    for (let next = walker.nextNode(); next; next = walker.nextNode()) found = next as Text;
    return found;
};

/**
 * The nearest position in `direction` that is real editable text, or null when
 * there is none (the caller then leaves the browser alone). Shared by every key
 * path so the caret rules stay in one place.
 */
const findEditablePosition = (
    root: HTMLElement,
    node: Node,
    offset: number,
    direction: 'forward' | 'backward'
): CaretPosition | null => {
    const forward = direction == 'forward';
    const atElement = node.nodeType != Node.TEXT_NODE;

    // An element-level position names the gap between two children; the child
    // the caret sits beside is where the search starts.
    const seed = atElement ? (node.childNodes[forward ? offset : offset - 1] ?? null) : node;
    if (!seed) return null;

    // Coming from an element-level position, the neighbour child may itself
    // hold the text we want (the caret is beside it, not past it).
    if (atElement) {
        const inside = textWithin(seed, !forward);
        if (inside) return { node: inside, offset: forward ? 0 : inside.length };
    }

    const walker = textWalker(root);
    walker.currentNode = seed;

    const found = (forward ? walker.nextNode() : walker.previousNode()) as Text | null;
    return found ? { node: found, offset: forward ? 0 : found.length } : null;
};

/**
 * True when a spacer is the next thing the caret would meet in `direction`. Gates
 * the plugin so it acts only when a page break is genuinely in the way.
 */
const spacerIsNext = (
    root: HTMLElement,
    node: Node,
    offset: number,
    direction: 'forward' | 'backward'
): boolean => {
    const forward = direction == 'forward';

    if (node.nodeType == Node.TEXT_NODE) {
        // Still inside the text: the browser has somewhere ordinary to go.
        if (forward ? offset < (node as Text).length : offset > 0) return false;
    } else {
        const neighbour = node.childNodes[forward ? offset : offset - 1] ?? null;
        if (isSpacer(neighbour)) return true;
    }

    const walker = (root.ownerDocument as Document).createTreeWalker(
        root,
        NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT
    );
    walker.currentNode = node.nodeType == Node.TEXT_NODE ? node : (node.childNodes[offset] ?? node);

    for (let step = 0; step < MAX_SCAN; step++) {
        const next = forward ? walker.nextNode() : walker.previousNode();
        if (!next) return false;
        if (isSpacer(next)) return true;
        // Real text before any spacer: nothing for us to do.
        if (next.nodeType == Node.TEXT_NODE && (next as Text).length && !isInSpacer(next)) {
            return false;
        }
    }

    return false;
};

/**
 * Where the caret was, as plain node references. A layout pass moves nodes
 * rather than replacing them, so the nodes a snapshot names still hold the same
 * characters afterwards even though the DOM Range that pointed at them does not.
 */
export interface CaretSnapshot {
    startContainer: Node;
    startOffset: number;
    endContainer: Node;
    endOffset: number;
    isReverted: boolean;
}

const guards = new WeakMap<HTMLElement, PaginationSelectionPlugin>();

/*
 * The cache observer, reached through the core.
 *
 * `getCore` is protected rather than private: RoosterJS means it for code that
 * extends the editor, and there is no public route to the observer. The shape
 * is checked before it is used, so a version that moves or renames it leaves
 * the guard inert — the pass still runs, at the cost of the cache — rather than
 * throwing inside a keystroke.
 */
interface CacheObserver {
    startObserving(): void;
    stopObserving(): void;
    flushMutations(ignoreMutations?: boolean): void;
}

const cacheObserverOf = (editor: IEditor): CacheObserver | null => {
    const core = (
        editor as unknown as {
            getCore?: () => { cache?: { textMutationObserver?: Partial<CacheObserver> } };
        }
    ).getCore?.();

    const observer = core?.cache?.textMutationObserver;

    return typeof observer?.startObserving == 'function' &&
        typeof observer.stopObserving == 'function' &&
        typeof observer.flushMutations == 'function'
        ? (observer as CacheObserver)
        : null;
};

/** The plugin watching over `root`, while an editor is attached to it. */
export const getSelectionGuard = (root: HTMLElement): PaginationSelectionPlugin | null =>
    guards.get(root) ?? null;

export class PaginationSelectionPlugin implements EditorPlugin {
    private editor: IEditor | null = null;

    /** Set by a model-to-DOM write, consumed by the contentChanged that closes it. */
    private rewrote = false;

    /** Undoes the cache guard registration made in initialize(). */
    private unguard: (() => void) | null = null;

    /** Nesting depth of protect(), so only the outermost pair detaches. */
    private protecting = 0;

    /**
     * @param root the editor's content div, so the layout pass — which knows the
     * root and not the editor — can find this plugin through getSelectionGuard
     */
    constructor(private readonly root?: HTMLElement) {}

    getName() {
        return 'KvmbPaginationSelection';
    }

    initialize(editor: IEditor) {
        this.editor = editor;

        if (this.root) {
            guards.set(this.root, this);
            this.unguard = registerModelCacheGuard(this.root, (write) => this.protect(write));
        }
    }

    dispose() {
        if (this.root) guards.delete(this.root);
        this.unguard?.();
        this.unguard = null;
        this.editor = null;
    }

    /**
     * Runs `write` with the content-model cache observer detached, so the
     * spacers it inserts and removes do not cost RoosterJS its model. See
     * modelCache.ts for why that is sound.
     */
    protect<T>(write: () => T): T {
        const editor = this.editor;
        const observer = editor && !editor.isDisposed() ? cacheObserverOf(editor) : null;

        if (!observer || this.protecting > 0) {
            this.protecting += 1;
            try {
                return write();
            } finally {
                this.protecting -= 1;
            }
        }

        /*
         * Mutations already queued are somebody else's and the cache still has
         * to hear about them: disconnecting drops the queue, which would leave
         * the model describing a document that no longer exists. Deliver them
         * first, then detach.
         */
        observer.flushMutations();
        observer.stopObserving();
        this.protecting = 1;

        try {
            return write();
        } finally {
            this.protecting = 0;
            observer.startObserving();
        }
    }

    /**
     * The caret, but only while the editor owns it. A pass that runs with the
     * focus somewhere else captures nothing and so restores nothing, which is
     * what keeps a toolbar, dialog or panel from having it pulled back out.
     */
    capture(): CaretSnapshot | null {
        const editor = this.editor;
        if (!editor || editor.isDisposed() || !editor.getDOMHelper().hasFocus()) return null;

        const selection = editor.getDOMSelection();
        if (selection?.type != 'range') return null;

        const { startContainer, startOffset, endContainer, endOffset } = selection.range;

        return {
            startContainer,
            startOffset,
            endContainer,
            endOffset,
            isReverted: selection.isReverted,
        };
    }

    /**
     * Hands the caret back after a layout pass. `wrote` says whether the pass
     * touched the editable DOM at all; a pass that did not cannot have disturbed
     * it, and gets no further work.
     *
     * Nothing here touches the viewport. The pass now runs inside the same task
     * as the write that displaced the page gaps, so by the time anything
     * measures the caret the gaps are back and the scroll was never wrong.
     */
    restore(snapshot: CaretSnapshot | null, wrote: boolean): void {
        const editor = this.editor;
        if (!editor || editor.isDisposed()) return;
        if (!wrote || !editor.getDOMHelper().hasFocus()) return;

        if (snapshot) this.restoreCaret(editor, snapshot);

        // A spacer inserted at the head of the caret's own block strands the
        // caret without moving it at all, so this runs either way.
        this.repairStrandedCaret();
    }

    /**
     * Re-parenting a node resets every live Range inside it to the node's old
     * parent, so the caret can end up at an element-level position in a table
     * section with the text it named still perfectly alive one row away.
     */
    private restoreCaret(editor: IEditor, snapshot: CaretSnapshot) {
        const current = editor.getDOMSelection();
        const moved =
            current?.type != 'range' ||
            current.range.startContainer != snapshot.startContainer ||
            current.range.startOffset != snapshot.startOffset ||
            current.range.endContainer != snapshot.endContainer ||
            current.range.endOffset != snapshot.endOffset;

        const doc = snapshot.startContainer.ownerDocument;
        if (!moved || !doc || !this.stillAddressable(snapshot)) return;

        const range = doc.createRange();

        range.setStart(snapshot.startContainer, snapshot.startOffset);
        range.setEnd(snapshot.endContainer, snapshot.endOffset);

        editor.setDOMSelection({ type: 'range', range, isReverted: snapshot.isReverted });
    }

    /** True when both ends still name a live position inside editable content. */
    private stillAddressable(snapshot: CaretSnapshot): boolean {
        const domHelper = this.editor?.getDOMHelper();
        if (!domHelper) return false;

        const ends: [Node, number][] = [
            [snapshot.startContainer, snapshot.startOffset],
            [snapshot.endContainer, snapshot.endOffset],
        ];

        for (const [node, offset] of ends) {
            if (!node.isConnected || !domHelper.isNodeInEditor(node)) return false;
            if (isInSpacer(node)) return false;

            const length =
                node.nodeType == Node.TEXT_NODE
                    ? (node as Text).length
                    : node.childNodes.length;

            if (offset > length) return false;
        }

        return true;
    }

    onPluginEvent(event: PluginEvent) {
        if (!this.editor) return;

        /*
         * Broadcast after contentModelToDom has rebuilt the DOM — which deletes
         * every spacer, because a spacer is absent from the content model — and
         * before formatContentModel's scrollCaretIntoView measures the caret.
         *
         * Laying out here, synchronously, is what keeps the document stable:
         * the page gaps are back before anything measures against them, so the
         * caret scroll is computed against the layout the user can see, the
         * document height never dips, and the whole edit lands in one painted
         * frame instead of settling over several. Every operation that rewrites
         * from the model — Enter, Backspace, paste, formatting, lists, tables —
         * passes through here.
         */
        if (event.eventType == 'rewriteFromModel') {
            this.rewrote = true;
            if (this.root) getSyncLayout(this.root)?.();
            return;
        }

        /*
         * The edit is finished here: the selection has been set, pending format
         * applied and the caret scrolled, and any of those can have moved the
         * DOM again since the rewrite laid it out. Settling once more is the
         * difference between the final page count being painted and the
         * rewrite's provisional one being painted first — a whole page of
         * height appearing and then vanishing. Same task as the rewrite, so the
         * two never reach the screen separately.
         *
         * Only after a rewrite, though. Typing an ordinary character never
         * rebuilds the DOM from the model — RoosterJS reconciles the text node
         * the browser already changed — so there are no page gaps to put back
         * and nothing to settle. Laying out here anyway would put a pass, and
         * the render that follows it, on the critical path of every keystroke,
         * where the ordinary deferred path coalesces a burst into one.
         */
        if (event.eventType == 'contentChanged') {
            if (!this.rewrote) return;

            this.rewrote = false;
            if (this.root) getSyncLayout(this.root)?.();
            return;
        }

        // Enter keeps RoosterJS's semantics; we only repair the element-level
        // caret position its new block can land on beside a spacer, after the
        // default has run.
        if (event.eventType == 'keyUp') {
            if (event.rawEvent.key == 'Enter') this.repairStrandedCaret();
            return;
        }

        if (event.eventType != 'keyDown') return;

        const raw = event.rawEvent;
        const key = raw.key;

        if (key != 'ArrowLeft' && key != 'ArrowRight' && key != 'Enter') return;

        const selection = this.editor.getDOMSelection();
        if (selection?.type != 'range' || !selection.range.collapsed) return;

        const { startContainer, startOffset } = selection.range;

        const root = this.editorRoot(startContainer);
        if (!root) return;

        if (key == 'Enter') {
            // Repair the caret, then let the default run from it: no
            // preventDefault, no paragraph-splitting of our own.
            this.repairStrandedCaret();
            return;
        }

        const direction = key == 'ArrowRight' ? 'forward' : 'backward';
        if (!spacerIsNext(root, startContainer, startOffset, direction)) return;

        const target = findEditablePosition(root, startContainer, startOffset, direction);
        if (!target) return;

        raw.preventDefault();
        this.select(target);
    }

    /**
     * Moves a caret stranded at an element-level position beside a spacer AWAY
     * from that spacer without crossing it, so it stays on the same side of the
     * break. Uses the same position finder as the arrow keys.
     */
    private repairStrandedCaret() {
        const selection = this.editor?.getDOMSelection();
        if (selection?.type != 'range' || !selection.range.collapsed) return;

        const { startContainer, startOffset } = selection.range;
        if (startContainer.nodeType == Node.TEXT_NODE) return;

        const root = this.editorRoot(startContainer);
        if (!root) return;

        const ahead = startContainer.childNodes[startOffset] ?? null;
        const behind = startContainer.childNodes[startOffset - 1] ?? null;

        const direction = isSpacer(ahead)
            ? 'backward'
            : isSpacer(behind)
              ? 'forward'
              : null;
        if (!direction) return;

        const repaired = findEditablePosition(root, startContainer, startOffset, direction);
        if (repaired) this.select(repaired);
    }

    /**
     * The editor's content element, walked up from the selection. DOMHelper has
     * no accessor for it, but `isNodeInEditor` is true for the content div and
     * false for its parent, so climb while the parent is still "in editor".
     */
    private editorRoot(from: Node): HTMLElement | null {
        const domHelper = this.editor?.getDOMHelper();
        if (!domHelper) return null;

        let node =
            from.nodeType == Node.TEXT_NODE ? from.parentElement : (from as HTMLElement | null);

        while (node?.parentElement && domHelper.isNodeInEditor(node.parentElement)) {
            node = node.parentElement;
        }

        return node && domHelper.isNodeInEditor(node) ? node : null;
    }

    private select(position: CaretPosition) {
        const range = position.node.ownerDocument.createRange();
        range.setStart(position.node, Math.min(position.offset, position.node.length));
        range.collapse(true);

        this.editor?.setDOMSelection({ type: 'range', range, isReverted: false });
    }
}
