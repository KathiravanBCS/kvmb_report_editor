// A host can keep the table under the caret at its present number of rows; the ribbon greys the
// entries that would add one. What makes a table locked is the host's to say.
import type { IEditor } from 'roosterjs-content-model-types';

const locks = new WeakMap<IEditor, () => boolean>();

/** Registers (or, with null, removes) the question "is the table under the caret row-locked?". */
export const setTableRowLock = (editor: IEditor, isLocked: (() => boolean) | null): void => {
    if (isLocked) locks.set(editor, isLocked);
    else locks.delete(editor);
};

export const isTableRowLocked = (editor: IEditor): boolean => locks.get(editor)?.() ?? false;

/** The Table-tab entries that add a row. */
export const ROW_ADDING_KEYS = ['insertAbove', 'insertBelow', 'splitHorizontally'] as const;
