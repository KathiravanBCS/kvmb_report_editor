/*
 * A table style's thumbnail for the Format table gallery: a small table formatted by the same roosterjs
 * call that formats the real one, so the gallery shows what a click applies.
 */
import { applyTableFormat, createTable, createTableCell } from 'roosterjs-content-model-dom';
import type { TableMetadataFormat } from 'roosterjs-content-model-types';

import { textColorOn } from '../../features/tables/tableStyles';

const ROWS = 5;
const COLUMNS = 5;
const DASH = '#8a9099';

interface ThumbCell {
    fill?: string;
    top?: string;
    right?: string;
    bottom?: string;
    left?: string;
    dash: string;
    heavy: boolean;
}

const cache = new WeakMap<TableMetadataFormat, ThumbCell[][]>();

const isBold = (weight: string | undefined) => (weight ?? 'bold') == 'bold';

const previewOf = (format: TableMetadataFormat): ThumbCell[][] => {
    const cached = cache.get(format);

    if (cached) return cached;

    const table = createTable(ROWS);

    table.rows.forEach((row) => {
        row.cells = Array.from({ length: COLUMNS }, () => createTableCell());
    });

    applyTableFormat(table, format);

    const cells = table.rows.map((row, rowIndex) =>
        row.cells.map((cell, columnIndex): ThumbCell => {
            const fill = cell.format.backgroundColor;

            return {
                fill,
                top: cell.format.borderTop,
                right: cell.format.borderRight,
                bottom: cell.format.borderBottom,
                left: cell.format.borderLeft,
                dash: textColorOn(fill) ?? DASH,
                heavy:
                    (rowIndex == 0 &&
                        !!format.hasHeaderRow &&
                        isBold(format.headerRowCustomStyles?.fontWeight)) ||
                    (columnIndex == 0 &&
                        !!format.hasFirstColumn &&
                        isBold(format.firstColumnCustomStyles?.fontWeight)),
            };
        })
    );

    cache.set(format, cells);

    return cells;
};

export const TableStyleThumb = ({ format }: { format: TableMetadataFormat }) => (
    <table className="kvmb-ae-style-thumb" aria-hidden="true">
        <tbody>
            {previewOf(format).map((row, rowIndex) => (
                <tr key={rowIndex}>
                    {row.map((cell, columnIndex) => (
                        <td
                            key={columnIndex}
                            style={{
                                background: cell.fill,
                                borderTop: cell.top,
                                borderRight: cell.right,
                                borderBottom: cell.bottom,
                                borderLeft: cell.left,
                            }}
                        >
                            <i style={{ background: cell.dash, height: cell.heavy ? 2 : 1 }} />
                        </td>
                    ))}
                </tr>
            ))}
        </tbody>
    </table>
);
