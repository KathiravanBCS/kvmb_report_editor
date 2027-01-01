/*
 * Structural classification of editor content. Every helper here reads tags and
 * attributes only, never geometry, so the layout engine can walk the document
 * without forcing a reflow.
 */
import { KEEP_ATTR, KEEP_LINES, KEEP_NEXT, KEEP_NO_WIDOW } from './keepFormat';
import { SPACER_ATTR } from './spacers';

export const HARD_BREAK_ATTR = 'data-kvmb-break';
export const HARD_BREAK_CLASS = 'kvmb-ae-hard-break';
/** On a hard break that stands for something other than a typed break; see PARAGRAPH_BREAK_ORIGIN. */
export const BREAK_ORIGIN_ATTR = 'data-kvmb-break-origin';
/** Imported from Word's "page break before" paragraph setting: kept by the keyboard, unmarked on screen. */
export const PARAGRAPH_BREAK_ORIGIN = 'paragraph';

const KEEP_TOGETHER_ATTR = 'data-keep-together';

const BLOCK_TAGS = new Set([
    'ADDRESS', 'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DD', 'DIV', 'DL', 'DT',
    'FIELDSET', 'FIGCAPTION', 'FIGURE', 'FOOTER', 'FORM', 'H1', 'H2', 'H3',
    'H4', 'H5', 'H6', 'HEADER', 'HR', 'LI', 'MAIN', 'NAV', 'OL', 'P', 'PRE',
    'SECTION', 'TABLE', 'UL',
]);

/** Every block tag the layout paginates, as a selector: what a scan for blocks must visit to see what the layout saw. */
export const BLOCK_SELECTOR = Array.from(BLOCK_TAGS, (tag) => tag.toLowerCase()).join(', ');

const CONTAINER_TAGS = new Set([
    'ARTICLE', 'ASIDE', 'BLOCKQUOTE', 'DD', 'DIV', 'DL', 'FIELDSET', 'FOOTER',
    'HEADER', 'LI', 'MAIN', 'NAV', 'OL', 'SECTION', 'UL',
]);

const ATOM_TAGS = new Set(['CANVAS', 'FIGURE', 'HR', 'IFRAME', 'IMG', 'OBJECT', 'SVG', 'VIDEO']);

export type BlockKind = 'hardbreak' | 'table' | 'container' | 'text' | 'atom';

export const isElement = (node: Node | null): node is HTMLElement => node?.nodeType == 1;

export const asSpacer = (node: Node | null): HTMLElement | null =>
    isElement(node) && node.hasAttribute(SPACER_ATTR) ? node : null;

export const isSpacer = (node: Node | null): boolean => asSpacer(node) != null;

export const isHardBreak = (el: Element): boolean =>
    el.getAttribute(HARD_BREAK_ATTR) == 'page' ||
    (el.children.length == 1 &&
        el.children[0].getAttribute(HARD_BREAK_ATTR) == 'page' &&
        !el.textContent?.trim());

export const containsHardBreak = (el: Element): boolean =>
    !!el.querySelector(`[${HARD_BREAK_ATTR}="page"]`);

const keepRules = (el: Element) => el.getAttribute(KEEP_ATTR) ?? '';

export const keepsWithNext = (el: Element): boolean => keepRules(el).includes(KEEP_NEXT);

export const keepsLines = (el: Element): boolean => keepRules(el).includes(KEEP_LINES);

/** An empty paragraph straight before a hard break: what a page break alone in its Word paragraph leaves. */
export const carriesBreakOnly = (el: Element): boolean => {
    if (el.textContent?.trim() || el.querySelector('img, table, svg, canvas, iframe')) return false;

    let next = el.nextElementSibling;
    while (next && isSpacer(next)) next = next.nextElementSibling;

    return !!next && isHardBreak(next);
};

/** Word's widow/orphan control is off for this paragraph: a single line may stand on either page. */
export const allowsWidows = (el: Element): boolean => keepRules(el).includes(KEEP_NO_WIDOW);

const previousSiblingBlock = (el: Element): Element | null => {
    let node = el.previousElementSibling;
    while (node && isSpacer(node)) node = node.previousElementSibling;
    return node;
};

export const firstChildBlock = (el: Element): Element | null => {
    let node = el.firstElementChild;
    while (node && isSpacer(node)) node = node.nextElementSibling;
    return node;
};

const lastChildBlock = (el: Element): Element | null => {
    let node = el.lastElementChild;
    while (node && isSpacer(node)) node = node.previousElementSibling;
    return node;
};

/** The block that renders immediately before `el`, descending into containers. */
export const previousBlock = (el: Element, root: Element): HTMLElement | null => {
    let node: Element = el;
    let sibling = previousSiblingBlock(node);

    while (!sibling) {
        const parent = node.parentElement;
        if (!parent || parent == root) return null;
        node = parent;
        sibling = previousSiblingBlock(node);
    }

    node = sibling;
    for (;;) {
        const last = lastChildBlock(node);
        if (!last || !BLOCK_TAGS.has(last.tagName)) break;
        node = last;
    }

    return isElement(node) ? node : null;
};

/**
 * The outermost ancestor `el` starts, so a break placed before it also clears
 * the list or section wrapper it opens rather than splitting the wrapper.
 */
export const outermostAt = (el: HTMLElement, root: Element): HTMLElement => {
    let node = el;
    while (node.parentElement && node.parentElement != root) {
        if (firstChildBlock(node.parentElement) != node) break;
        node = node.parentElement;
    }
    return node;
};

const hasBlockChildren = (el: Element) => {
    for (const child of Array.from(el.children)) {
        if (!isSpacer(child) && BLOCK_TAGS.has(child.tagName)) return true;
    }
    return false;
};

export const classify = (el: HTMLElement): BlockKind => {
    if (isHardBreak(el)) return 'hardbreak';
    if (el.hasAttribute(KEEP_TOGETHER_ATTR)) return 'atom';
    if (el.getAttribute('contenteditable') == 'false') return 'atom';
    if (el.tagName == 'TABLE') return 'table';
    if (ATOM_TAGS.has(el.tagName)) return 'atom';
    if (CONTAINER_TAGS.has(el.tagName) && hasBlockChildren(el)) return 'container';
    return 'text';
};

export const hardBreakHtml = (): string =>
    `<div class="${HARD_BREAK_CLASS}" ${HARD_BREAK_ATTR}="page" contenteditable="false" ` +
    `style="break-before:page;page-break-before:always"></div>`;
