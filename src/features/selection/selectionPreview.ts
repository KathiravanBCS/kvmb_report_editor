// Word's look for a selection, and Word's live preview of a colour before it is picked. Both are
// stylesheet rules scoped to the editor (setEditorStyle), never writes to the document: nothing to
// undo, nothing for the model cache, pagination or change tracking to see.
import type { IEditor, SetEditorStyle } from 'roosterjs-content-model-types';

/** RoosterJS's own key for the stylesheet that paints a table, image or hidden-text selection. */
const DOM_SELECTION_KEY = '_DOMSelection';
const PREVIEW_KEY = 'kvmbColorPreview';
/** A second rule for previews that also restyle particular elements (see selectedElementSelectors). */
const PREVIEW_ELEMENTS_KEY = 'kvmbColorPreviewElements';

/** A CSS custom highlight standing in for a parked selection (see parkSelection). */
const PREVIEW_HIGHLIGHT = 'kvmb-preview';

let parked: Range | null = null;

/**
 * Lifts the native selection off the page for the length of a preview, keeping its range. Chrome
 * paints every underline inside highlighted text in that text's own colour — native selection or
 * custom highlight alike — so an underline-colour preview cannot show while the text is selected.
 * Put back by clearPreview, which every preview path ends with before anything is applied.
 */
export const parkSelection = (editor: IEditor): Range | null => {
    if (parked) return parked;

    const selection = editor.getDOMSelection();
    if (selection?.type != 'range' || selection.range.collapsed) return null;

    parked = selection.range.cloneRange();
    document.getSelection()?.removeAllRanges();
    return parked;
};

/** Paints `ranges` as a custom highlight; its look comes from a `::highlight(kvmb-preview)` rule. */
export const highlightRanges = (ranges: Range[]): void => {
    if (ranges.length) CSS.highlights?.set(PREVIEW_HIGHLIGHT, new Highlight(...ranges));
    else CSS.highlights?.delete(PREVIEW_HIGHLIGHT);
};

export const PREVIEW_HIGHLIGHT_SELECTOR = `::highlight(${PREVIEW_HIGHLIGHT})`;

export const clearPreview = (editor: IEditor): void => {
    CSS.highlights?.delete(PREVIEW_HIGHLIGHT);

    // Native calls, not setDOMSelection: putting the same range back is not a selection change.
    if (parked) {
        const selection = document.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(parked);
        parked = null;
    }

    if (editor.isDisposed()) return;

    editor.setEditorStyle(PREVIEW_KEY, null);
    editor.setEditorStyle(PREVIEW_ELEMENTS_KEY, null);
};

/**
 * Sets a preview's two stylesheet rules — `rule` on `ruleSelectors`, `elementRule` on `elements`
 * (from selectedElements) — replacing the last preview's. Leaves a parked selection parked.
 */
export const setPreview = (
    editor: IEditor,
    rule: string | null,
    ruleSelectors: string[],
    elementRule?: string,
    elements: string[] = []
): void => {
    if (editor.isDisposed()) return;

    editor.setEditorStyle(PREVIEW_KEY, null);
    editor.setEditorStyle(PREVIEW_ELEMENTS_KEY, null);
    if (rule && ruleSelectors.length) editor.setEditorStyle(PREVIEW_KEY, rule, ruleSelectors);
    if (elementRule && elements.length) editor.setEditorStyle(PREVIEW_ELEMENTS_KEY, elementRule, elements);
};

/** Each text node `range` touches, clipped to the range. */
const textPieces = (range: Range): Range[] => {
    const pieces: Range[] = [];
    const walker = document.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);

    for (let node: Node | null = walker.currentNode; node; node = walker.nextNode()) {
        if (node.nodeType != Node.TEXT_NODE || !range.intersectsNode(node)) continue;

        const piece = document.createRange();
        piece.selectNodeContents(node);
        if (node == range.startContainer) piece.setStart(node, range.startOffset);
        if (node == range.endContainer) piece.setEnd(node, range.endOffset);
        if (!piece.collapsed) pieces.push(piece);
    }

    return pieces;
};

/**
 * The elements in `range` that `matches`, as child-index paths from the editor root — the way
 * RoosterJS addresses selected table cells, so a preview can restyle exact elements through a
 * stylesheet without an id or class (a DOM write the model cache would have to throw away) —
 * and the pieces of `range`'s text that sit in none of them.
 */
export const selectedElements = (
    editor: IEditor,
    range: Range,
    matches: (element: HTMLElement) => boolean
): { selectors: string[]; outside: Range[] } => {
    const helper = editor.getDOMHelper();
    const found = new Set<HTMLElement>();
    const outside: Range[] = [];

    for (const piece of textPieces(range)) {
        let inMatch = false;
        for (let el = piece.startContainer.parentElement; el && helper.isNodeInEditor(el, true); el = el.parentElement) {
            if (matches(el)) {
                found.add(el);
                inMatch = true;
            }
        }
        if (!inMatch) outside.push(piece);
    }

    const selectors = [...found].map((element) => {
        const steps: string[] = [];
        for (let el: HTMLElement | null = element; el && helper.isNodeInEditor(el, true); el = el.parentElement) {
            steps.unshift(`>:nth-child(${Array.prototype.indexOf.call(el.parentElement!.children, el) + 1})`);
        }
        return steps.join('');
    });

    return { selectors, outside };
};

/** The translucent grey both text and cell selections are drawn with (styles/report-editor.css sets it per theme). */
const OVERLAY = 'var(--kvmb-ae-selection, rgb(0 0 0 / 20%))';

/** The cells RoosterJS last painted as selected, and every element inside them (its " *" twins). */
let selectedCells: { tableId: string; selectors: string[] } | null = null;

const isCellSelector = (selector: string) => !selector.endsWith(' *');

/*
 * RoosterJS paints selected cells, and everything in them, a solid #C6C6C6 with !important, which
 * hides the cells' shading and any highlighted text. Word lays a translucent grey over the cell
 * instead, so the shading and the text's colour still read through. Swapped in through
 * coreApiOverride; every other style RoosterJS sets passes through untouched.
 */
export const wordSelectionStyle: SetEditorStyle = (core, key, cssRule, subSelectors, maxRuleLength) => {
    if (key == DOM_SELECTION_KEY) selectedCells = null;

    if (key == DOM_SELECTION_KEY && cssRule?.startsWith('background-color:') && Array.isArray(subSelectors)) {
        const tableId = /^#([^\s>:[]+)/.exec(subSelectors[0] ?? '')?.[1] ?? '';
        selectedCells = { tableId, selectors: subSelectors };

        // A whole-table selection names the table itself, under which a shaded cell would cover the grey.
        const cells = subSelectors
            .filter(isCellSelector)
            .map((selector) => (selector.endsWith(')') ? selector : `${selector} :is(td, th)`));

        return core.originalApi.setEditorStyle(
            core,
            key,
            `background-image: linear-gradient(${OVERLAY}, ${OVERLAY}) !important;`,
            cells,
            maxRuleLength
        );
    }

    return core.originalApi.setEditorStyle(core, key, cssRule, subSelectors, maxRuleLength);
};

/** What a ribbon colour sets, for its preview. */
export type PreviewTarget = 'text' | 'highlight' | 'cellShade' | 'imageBorder';

/** The cells (or everything in them) of the live table selection, when RoosterJS painted it. */
const cellsOf = (editor: IEditor, inner: boolean): string[] | null => {
    const selection = editor.getDOMSelection();
    if (selection?.type != 'table' || !selectedCells || selection.table.id != selectedCells.tableId) return null;

    return selectedCells.selectors.filter((selector) => isCellSelector(selector) != inner);
};

/** Shows `color` on the selection as `target` would set it, or clears the preview with null. */
export const previewColor = (editor: IEditor, target: PreviewTarget, color: string | null): void => {
    if (editor.isDisposed()) return;

    const set = (rule: string, selectors: string[]) => editor.setEditorStyle(PREVIEW_KEY, rule, selectors);
    clearPreview(editor);
    if (!color) return;

    const selection = editor.getDOMSelection();
    const cells = cellsOf(editor, false);

    switch (target) {
        case 'text':
            if (cells) set(`color: ${color} !important; background-image: none !important;`, [...cells, ...cellsOf(editor, true)!]);
            else set(`color: ${color} !important; background-color: transparent !important;`, ['*::selection']);
            break;

        case 'highlight':
            if (cells) set(`background-color: ${color} !important; background-image: none !important;`, cellsOf(editor, true)!);
            else set(`background-color: ${color} !important;`, ['*::selection']);
            break;

        case 'cellShade':
            if (cells) set(`background-color: ${color} !important; background-image: none !important;`, cells);
            break;

        case 'imageBorder':
            if (selection?.type == 'image' && selection.image.id) {
                set(`border: 5px solid ${color} !important;`, [`#${CSS.escape(selection.image.id)}`]);
            }
            break;
    }
};

const PAGE_PREVIEW_CLASS = 'kvmb-ae-page-preview';

/** Page colour lives on the sheets outside the editor, so its preview rides on <body> (styles/report-editor.css). */
export const previewPageColor = (color: string | null): void => {
    document.body.classList.toggle(PAGE_PREVIEW_CLASS, !!color);
    if (color) document.body.style.setProperty('--kvmb-ae-page-preview', color);
    else document.body.style.removeProperty('--kvmb-ae-page-preview');
};
