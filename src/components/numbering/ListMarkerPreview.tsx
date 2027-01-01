/*
 * The List Marker Stylist's preview: the sample outline on a ruled strip, drawn at
 * about one pixel per point, with guides at the edited level's number and text.
 */
import { Text } from '@mantine/core';

import { POINTS_PER_INCH } from '../../features/numbering/listLevelStyle';
import type { ListLevelStyle } from '../../features/numbering/listLevelStyle';
import type { MarkerPreviewRow } from '../../features/numbering/markerPreview';

interface ListMarkerPreviewProps {
    rows: MarkerPreviewRow[];
    /** The edited level as the form holds it now. */
    draft: ListLevelStyle;
    /** How the paragraph text itself is drawn, when the caret is in a list item. */
    textStyle?: ListLevelStyle;
}

/** Inner width of the preview column, in px, and the room the text keeps at least. */
const SHEET_WIDTH = 296;
const MIN_TEXT_POINTS = 110;
const MIN_SCALE = 0.7;
const MAX_SCALE = 1.25;
const ORIGIN = 12;
const DEFAULT_SIZE = 11;
const DEFAULT_GAP_INCHES = 0.25;

const points = (inches: number) => inches * POINTS_PER_INCH;

const sizeOf = (value: string | undefined) => {
    const size = Number.parseFloat(value ?? '');

    return Number.isFinite(size) && size > 0 ? size : undefined;
};

export const ListMarkerPreview = ({ rows, draft, textStyle }: ListMarkerPreviewProps) => {
    const own = rows.find((row) => row.role == 'level')?.style ?? {};
    const markerAt = points(draft.indentAt ?? own.indentAt ?? 0);
    const textAt = points(
        draft.textIndent ?? (draft.indentAt ?? own.indentAt ?? 0) + DEFAULT_GAP_INCHES
    );

    const geometry = (row: MarkerPreviewRow) =>
        row.role == 'level'
            ? { marker: markerAt, text: textAt }
            : {
                  marker: points(row.style.indentAt ?? 0),
                  text: points(
                      row.style.textIndent ?? (row.style.indentAt ?? 0) + DEFAULT_GAP_INCHES
                  ),
              };

    const reach = Math.max(...rows.map((row) => geometry(row).text));
    const scale = Math.min(
        MAX_SCALE,
        Math.max(MIN_SCALE, (SHEET_WIDTH - ORIGIN) / (reach + MIN_TEXT_POINTS))
    );

    const textSize = sizeOf(textStyle?.fontSize) ?? DEFAULT_SIZE;
    const inches = Math.floor((SHEET_WIDTH - ORIGIN) / (POINTS_PER_INCH * scale));

    return (
        <div className="kvmb-ae-marker-preview">
            <div className="kvmb-ae-marker-sheet">
                <div
                    className="kvmb-ae-marker-ruler"
                    style={{
                        backgroundImage: `repeating-linear-gradient(90deg, var(--mantine-color-gray-5) 0 1px, transparent 1px ${(POINTS_PER_INCH / 4) * scale}px)`,
                        backgroundPosition: `${ORIGIN}px 100%`,
                    }}
                >
                    {Array.from({ length: inches + 1 }, (_, inch) => (
                        <span
                            key={inch}
                            className="kvmb-ae-marker-inch"
                            style={{ left: ORIGIN + inch * POINTS_PER_INCH * scale }}
                        >
                            {inch}
                        </span>
                    ))}
                    <span
                        className="kvmb-ae-marker-tag"
                        data-kind="marker"
                        style={{ left: ORIGIN + markerAt * scale }}
                    />
                    <span
                        className="kvmb-ae-marker-tag"
                        data-kind="text"
                        style={{ left: ORIGIN + textAt * scale }}
                    />
                </div>

                <div className="kvmb-ae-marker-body">
                    <span
                        className="kvmb-ae-marker-guide"
                        data-kind="marker"
                        style={{ left: ORIGIN + markerAt * scale }}
                    />
                    <span
                        className="kvmb-ae-marker-guide"
                        data-kind="text"
                        style={{ left: ORIGIN + textAt * scale }}
                    />

                    {rows.map((row, index) => {
                        const { marker, text } = geometry(row);
                        const format = row.role == 'level' ? draft : row.style;
                        const markerSize = sizeOf(format.fontSize);

                        return (
                            <div
                                key={index}
                                className="kvmb-ae-marker-row"
                                data-role={row.role}
                                style={{
                                    marginLeft: ORIGIN + marker * scale,
                                    fontFamily: textStyle?.fontFamily,
                                    fontSize: textSize * scale,
                                    fontWeight: textStyle?.fontWeight,
                                }}
                            >
                                <span
                                    className="kvmb-ae-marker-number"
                                    style={{
                                        minWidth: Math.max(0, text - marker) * scale,
                                        fontFamily: format.fontFamily,
                                        fontSize: markerSize && markerSize * scale,
                                        fontWeight: format.fontWeight,
                                        fontStyle: format.italic
                                            ? 'italic'
                                            : format.italic === false
                                              ? 'normal'
                                              : undefined,
                                        color: format.textColor,
                                    }}
                                >
                                    {row.marker}
                                </span>
                                <span className="kvmb-ae-marker-text">{row.sample}</span>
                            </div>
                        );
                    })}
                </div>
            </div>

            <div className="kvmb-ae-marker-legend">
                <Text size="xs" c="dimmed" component="span">
                    <i data-kind="marker" /> Number at {Math.round(markerAt)} pt
                </Text>
                <Text size="xs" c="dimmed" component="span">
                    <i data-kind="text" /> Text at {Math.round(textAt)} pt
                </Text>
            </div>
        </div>
    );
};
