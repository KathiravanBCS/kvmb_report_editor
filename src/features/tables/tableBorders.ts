/*
 * Applies the Table borders dialog's choice. RoosterJS paints only the selected cells, so a bare
 * caret would border one cell; here it means the whole table, as the dialog says.
 */
import { applyTableBorderFormat } from 'roosterjs-content-model-api';
import type { BorderOperations, IEditor } from 'roosterjs-content-model-types';

import type { TableBorderState } from '../../core/editor.types';

export type TableBorderResult = 'applied' | 'unchanged' | 'no-table';

interface Caret {
    cell: number;
    offset: number;
}

const tableOf = (editor: IEditor, node: Node): HTMLTableElement | null => {
    const element = node.nodeType == Node.ELEMENT_NODE ? (node as Element) : node.parentElement;
    const table = element?.closest('table');

    return table && editor.getDOMHelper().isNodeInEditor(table) ? table : null;
};

const columnCount = (table: HTMLTableElement) =>
    Math.max(
        ...Array.from(table.rows, (row) =>
            Array.from(row.cells).reduce((sum, cell) => sum + cell.colSpan, 0)
        )
    );

const cellsOf = (table: HTMLTableElement) => Array.from(table.querySelectorAll('td, th'));

/** What every cell edge looks like, so an apply that repainted identical borders can be told from one that changed them. */
const bordersOf = (table: HTMLTableElement) => {
    const view = table.ownerDocument.defaultView;

    return cellsOf(table)
        .map((cell) => {
            const style = view?.getComputedStyle(cell);

            return ['Top', 'Right', 'Bottom', 'Left']
                .map((side) =>
                    ['Style', 'Width', 'Color']
                        .map((part) => style?.getPropertyValue(`border-${side}-${part}`.toLowerCase()))
                        .join(' ')
                )
                .join('|');
        })
        .join(';');
};

const caretIn = (table: HTMLTableElement, range: Range): Caret | undefined => {
    const cell = cellsOf(table).findIndex((each) => each.contains(range.startContainer));

    if (cell < 0) return undefined;

    const before = range.cloneRange();

    before.selectNodeContents(cellsOf(table)[cell]);
    before.setEnd(range.startContainer, range.startOffset);

    return { cell, offset: before.toString().length };
};

const restoreCaret = (editor: IEditor, table: HTMLTableElement, caret: Caret) => {
    const cell = cellsOf(table)[caret.cell];

    if (!cell) return;

    const walker = cell.ownerDocument.createTreeWalker(cell, NodeFilter.SHOW_TEXT);
    const range = cell.ownerDocument.createRange();
    let remaining = caret.offset;

    range.selectNodeContents(cell);
    range.collapse(true);

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const length = node.textContent?.length ?? 0;

        if (remaining <= length) {
            range.setStart(node, remaining);
            range.collapse(true);
            break;
        }

        remaining -= length;
    }

    editor.setDOMSelection({ type: 'range', range, isReverted: false });
};

export const applyTableBorders = (
    editor: IEditor,
    border: TableBorderState,
    operation: BorderOperations
): TableBorderResult => {
    const selection = editor.getDOMSelection();
    const anchor =
        selection?.type == 'table'
            ? selection.table
            : selection?.type == 'range'
              ? tableOf(editor, selection.range.startContainer)
              : null;

    if (!anchor) return 'no-table';

    const doc = anchor.ownerDocument;
    const index = Array.from(doc.querySelectorAll('table')).indexOf(anchor);
    const caret =
        selection?.type == 'range' && selection.range.collapsed
            ? caretIn(anchor, selection.range)
            : undefined;

    if (caret) {
        editor.setDOMSelection({
            type: 'table',
            table: anchor,
            firstRow: 0,
            firstColumn: 0,
            lastRow: anchor.rows.length - 1,
            lastColumn: columnCount(anchor) - 1,
        });
    }

    const before = bordersOf(anchor);

    applyTableBorderFormat(editor, border, operation);

    const table = doc.querySelectorAll('table')[index] as HTMLTableElement | undefined;

    if (caret && table) restoreCaret(editor, table, caret);

    return table && bordersOf(table) == before ? 'unchanged' : 'applied';
};
