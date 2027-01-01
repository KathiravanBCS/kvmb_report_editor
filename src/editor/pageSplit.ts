/*
 * Reads the laid-out canvas and returns its top-level blocks, cloned and
 * stripped of editing chrome, with the position pagination gave them.
 *
 * This is measurement only. Deciding which page a block belongs to was once
 * done here, from block heights; that duplicated the pagination engine and
 * disagreed with it. Page assignment now comes from the engine's own Page[] by
 * way of materialize/pageMaterializer.ts, and both exports consume that.
 *
 * What remains is used by the readable single-file HTML export, which lays the
 * whole document out as one flow and needs positions rather than pages.
 *
 * Measurement happens only when an export is requested. Nothing here runs while
 * the user is typing.
 */
import { SPACER_ATTR } from './pagination/spacers';

/** A top-level block, cloned, with the position pagination gave it. */
export interface PlacedBlock {
    element: HTMLElement;
    /** Root-local top, in CSS px. */
    top: number;
    height: number;
}

/** Classes and attributes that exist only for editing. */
const EDITING_ONLY_CLASSES = [
    'kvmb-ae-variable-highlight',
    'rte-comment-highlight',
    'rte-comment-highlight-hovered',
    'kvmb-ae-footnote-flash',
];

/**
 * Comment anchors. They hold a zero-width space to occupy a position without
 * showing, and never survive into an export — so anything comparing the live
 * tree against exported pages has to drop them from both sides.
 */
export const COMMENT_MARKER_SELECTOR = '.kvmb-comment-marker';

export const stripEditingChrome = (element: HTMLElement): void => {
    for (const marker of Array.from(element.querySelectorAll(COMMENT_MARKER_SELECTOR))) {
        marker.remove();
    }

    for (const className of EDITING_ONLY_CLASSES) {
        for (const node of Array.from(element.querySelectorAll<HTMLElement>(`.${className}`))) {
            node.classList.remove(className);
        }
    }

    // The block itself included: it is the cloned root here, so querySelectorAll
    // alone would leave its own attributes behind.
    for (const node of [element, ...Array.from(element.querySelectorAll<HTMLElement>('*'))]) {
        // A spacer keeps its `contenteditable=false`: that is load-bearing for how
        // it sits in the flow, not an editing affordance.
        if (!node.hasAttribute(SPACER_ATTR)) node.removeAttribute('contenteditable');

        node.removeAttribute('spellcheck');
        node.removeAttribute('data-comment-highlight');
    }
};

/** Top of `element` relative to `root`, following the offset chain. */
const resolveTop = (element: HTMLElement, root: HTMLElement): number => {
    let top = 0;
    let node: HTMLElement | null = element;

    while (node && node != root) {
        top += node.offsetTop;
        const parent = node.offsetParent as HTMLElement | null;
        if (parent && parent != root) top += parent.clientTop;
        node = parent;
    }

    return top;
};

/**
 * Every top-level block, cloned and cleaned, in the position the layout pass
 * left it. The editor's in-body footnote list is excluded: footnotes are emitted
 * per page by the caller, and leaving the list here would print them twice.
 */
export const measurePlacedBlocks = (content: HTMLElement): PlacedBlock[] => {
    const blocks: PlacedBlock[] = [];

    for (const child of Array.from(content.children)) {
        const element = child as HTMLElement;

        // Between-block spacers carry the page offsets. Their contribution is
        // already in the positions read here, so they are not emitted.
        if (element.hasAttribute(SPACER_ATTR)) continue;
        if (element.classList.contains('footnotes') || element.hasAttribute('data-footnotes')) {
            continue;
        }

        const top = resolveTop(element, content);
        const height = element.offsetHeight;
        if (height <= 0 && !element.textContent?.trim()) continue;

        const clone = element.cloneNode(true) as HTMLElement;
        stripEditingChrome(clone);

        blocks.push({ element: clone, top, height });
    }

    return blocks;
};

/** Rewrites every image source through the resolved asset map, in place. */
export const inlineBlockImages = (element: HTMLElement, assets: Map<string, string>): void => {
    for (const image of Array.from(element.querySelectorAll('img'))) {
        const inlined = assets.get(image.getAttribute('src') ?? '');
        if (inlined) image.setAttribute('src', inlined);

        // Only the resolved src survives; a srcset would send a renderer back to
        // the network for a candidate it cannot reach.
        image.removeAttribute('srcset');
    }
};
