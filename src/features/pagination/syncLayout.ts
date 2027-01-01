/*
 * The one-way channel from the editor plugin to the layout scheduler.
 *
 * A model-to-DOM write deletes every spacer, because a spacer is deliberately
 * absent from the content model (see PAGINATION_DOM_TO_MODEL_OPTIONS) and
 * RoosterJS removes any node it does not find there. Between that write and the
 * repair, the document is short by the total height of its page gaps — and
 * RoosterJS measures the caret in exactly that window, so the further into the
 * document the caret is, the further the viewport is thrown.
 *
 * The repair therefore has to happen in the same task as the write, before the
 * caret is measured and before the frame is painted. The plugin sees the write
 * (`rewriteFromModel`); the scheduler owns the pass. This registry joins them
 * without making the scheduler import the plugin that already imports it.
 */

/** Lays the document out now, settling rechecks, and returns when it is stable. */
export type SyncLayout = () => void;

const registry = new WeakMap<HTMLElement, SyncLayout>();

/** Returns the unregister function, for the effect that installed it. */
export const registerSyncLayout = (root: HTMLElement, layout: SyncLayout): (() => void) => {
    registry.set(root, layout);

    return () => {
        if (registry.get(root) == layout) registry.delete(root);
    };
};

export const getSyncLayout = (root: HTMLElement): SyncLayout | null => registry.get(root) ?? null;
