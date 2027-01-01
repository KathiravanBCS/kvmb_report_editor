/*
 * Hides the layout pass's DOM writes from RoosterJS's content-model cache.
 *
 * RoosterJS keeps a parsed content model beside the DOM and reuses each block's
 * element on the way back out, so an edit rebuilds only the paragraph it
 * touched. It protects that cache with its own MutationObserver, and the
 * observer's rule is strict: anything but a single text-node insertion or a
 * handful of known attributes is "unknown", and the whole model is thrown away.
 *
 * A spacer insertion is exactly that kind of mutation. So every layout pass
 * dropped the cache, and the next structural edit — Enter, Delete, paste —
 * had to
 *
 *     re-parse the whole document into a model, then
 *     write the whole model back out, recreating every block element,
 *
 * because a model parsed from the DOM carries no cached elements to reuse. On a
 * 40-page document that measured as ~5800 nodes created and ~11000 attributes
 * written per keystroke, 2.4% of blocks surviving, and — since the geometry
 * cache is keyed on the element — a full re-measure of the document on top.
 *
 * A spacer is deliberately absent from the content model (see
 * PAGINATION_DOM_TO_MODEL_OPTIONS), so a cache that has not seen one is not
 * stale: it describes exactly the document RoosterJS believes in. Detaching the
 * observer across the write is therefore not a trick to make it miss something
 * it needs — it is telling the truth about a mutation that has no model
 * meaning.
 *
 * This covers every write a pass makes — insertion, removal, each spacer's size
 * properties (see spacers.ts), the tbody a row break splits, and the header rows
 * it clones.
 */

/** Runs `write` with the editor's cache observer detached. */
export type ModelCacheGuard = <T>(write: () => T) => T;

const registry = new WeakMap<HTMLElement, ModelCacheGuard>();

/** Returns the unregister function, for whoever installed it. */
export const registerModelCacheGuard = (
    root: HTMLElement,
    guard: ModelCacheGuard
): (() => void) => {
    registry.set(root, guard);

    return () => {
        if (registry.get(root) == guard) registry.delete(root);
    };
};

/**
 * Runs `write` so that nothing it does to the DOM reaches the editor's cache
 * observer. Falls back to running it plainly when no editor is attached — the
 * pass still has to happen; it just costs the cache.
 */
export const protectModelCache = <T>(root: HTMLElement, write: () => T): T => {
    const guard = registry.get(root);

    return guard ? guard(write) : write();
};

/** How far up to look for the editor root. Content nests, but not unboundedly. */
const MAX_ROOT_DEPTH = 64;

/**
 * The same, for a writer that knows a node inside the editor rather than the
 * root itself — a model processor, say, which is handed an element and nothing
 * else.
 */
export const protectModelCacheAround = <T>(node: Node, write: () => T): T => {
    let element: HTMLElement | null =
        node.nodeType == Node.ELEMENT_NODE
            ? (node as HTMLElement)
            : (node.parentElement ?? null);

    for (let depth = 0; element && depth < MAX_ROOT_DEPTH; depth++) {
        const guard = registry.get(element);
        if (guard) return guard(write);

        element = element.parentElement;
    }

    return write();
};
