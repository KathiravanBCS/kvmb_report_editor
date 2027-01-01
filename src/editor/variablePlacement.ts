// Where a variable may be placed. An Array variable is repeated once per item as table rows, so it can
// only go inside a table; the panel and the Map dialog grey it out elsewhere and say why.
import type { Variable } from '../shared/variables';

export const ARRAY_IN_TABLE_ONLY = 'Array variables can only be used inside a table.';

/** The reason this variable cannot be placed at the caret, or null when it can. */
export type VariableBlockReason = (variable: Variable) => string | null;

export const variableBlockReason =
    (inTable: boolean): VariableBlockReason =>
    (variable) =>
        variable.variable_type == 'Array' && !inTable ? ARRAY_IN_TABLE_ONLY : null;
