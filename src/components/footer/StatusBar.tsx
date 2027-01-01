// Status bar for the current page, layout state, and zoom controls.
// It sits below the canvas and summarizes the visible page state.

import { ActionIcon, Slider, Text, Tooltip } from '@mantine/core';
import { IconAlertTriangle, IconMinus, IconPlus } from '@tabler/icons-react';

import { ZOOM_LEVELS } from '../../core/editor.constants';
import { describePageSize, getPageSizeDef } from '../../features/pagination/pageGeometry';
import type { MeasurementUnit, PageSetup } from '../../features/pagination/pageGeometry';

interface StatusBarProps {
    currentPage: number;
    pageCount: number;
    paginated: boolean;
    overflowCount: number;
    pageSetup: PageSetup;
    unit: MeasurementUnit;
    /** Double-clicking the page size switches between centimetres and inches. */
    onUnitChange(unit: MeasurementUnit): void;
    onOpenPageSetup(): void;
    zoom: number;
    onZoomChange(zoom: number): void;
}

const MIN_ZOOM = ZOOM_LEVELS[0];
const MAX_ZOOM = ZOOM_LEVELS[ZOOM_LEVELS.length - 1];

const step = (zoom: number, direction: 1 | -1) => {
    const ordered = direction > 0 ? ZOOM_LEVELS : [...ZOOM_LEVELS].reverse();
    const next = ordered.find((level) => (direction > 0 ? level > zoom + 0.001 : level < zoom - 0.001));

    return next ?? zoom;
};

export const StatusBar = ({
    currentPage,
    pageCount,
    paginated,
    overflowCount,
    pageSetup,
    unit,
    onUnitChange,
    onOpenPageSetup,
    zoom,
    onZoomChange,
}: StatusBarProps) => {
    const size = getPageSizeDef(pageSetup);
    const otherUnit: MeasurementUnit = unit == 'cm' ? 'in' : 'cm';
    const switchUnit = () => onUnitChange(otherUnit);

    return (
        <div className="kvmb-ae-status">
            <Text size="xs" className="kvmb-ae-status-item">
                {paginated
                    ? `Page ${Math.min(currentPage, pageCount)} of ${pageCount}`
                    : 'Laying out…'}
            </Text>

            <Text size="xs" c="dimmed" className="kvmb-ae-status-item">
                <Tooltip withArrow openDelay={400} label="Double-click to open Page setup">
                    <span
                        role="button"
                        tabIndex={0}
                        className="kvmb-ae-status-unit"
                        aria-label="Paper and orientation; double-click or press Enter to open Page setup"
                        onDoubleClick={onOpenPageSetup}
                        onKeyDown={(event) => {
                            if (event.key == 'Enter' || event.key == ' ') {
                                event.preventDefault();
                                onOpenPageSetup();
                            }
                        }}
                    >
                        {size.label} · {pageSetup.orientation == 'landscape' ? 'Landscape' : 'Portrait'}
                    </span>
                </Tooltip>
                {' '}·{' '}
                <Tooltip
                    withArrow
                    openDelay={400}
                    label={`Double-click to show ${otherUnit == 'in' ? 'inches' : 'centimetres'}`}
                >
                    <span
                        role="button"
                        tabIndex={0}
                        className="kvmb-ae-status-unit"
                        aria-label={`Page size in ${unit == 'in' ? 'inches' : 'centimetres'}; double-click or press Enter to switch`}
                        onDoubleClick={switchUnit}
                        onKeyDown={(event) => {
                            if (event.key == 'Enter' || event.key == ' ') {
                                event.preventDefault();
                                switchUnit();
                            }
                        }}
                    >
                        {describePageSize(size, pageSetup.orientation, unit)}
                    </span>
                </Tooltip>
            </Text>

            {overflowCount > 0 && (
                <Tooltip
                    withArrow
                    label={`${overflowCount} block${overflowCount == 1 ? '' : 's'} taller than one page — the content spills past the page edge.`}
                >
                    <Text size="xs" c="orange" className="kvmb-ae-status-item kvmb-ae-status-warn">
                        <IconAlertTriangle size={13} />
                        {overflowCount} oversized
                    </Text>
                </Tooltip>
            )}

            <div className="kvmb-ae-status-zoom">
                <ActionIcon
                    variant="subtle"
                    color="gray"
                    size="sm"
                    aria-label="Zoom out"
                    disabled={zoom <= MIN_ZOOM}
                    onClick={() => onZoomChange(step(zoom, -1))}
                >
                    <IconMinus size={14} />
                </ActionIcon>

                <Slider
                    value={zoom}
                    onChange={onZoomChange}
                    min={MIN_ZOOM}
                    max={MAX_ZOOM}
                    step={0.05}
                    label={(value) => `${Math.round(value * 100)}%`}
                    className="kvmb-ae-status-slider"
                    size="xs"
                    aria-label="Zoom"
                />

                <ActionIcon
                    variant="subtle"
                    color="gray"
                    size="sm"
                    aria-label="Zoom in"
                    disabled={zoom >= MAX_ZOOM}
                    onClick={() => onZoomChange(step(zoom, 1))}
                >
                    <IconPlus size={14} />
                </ActionIcon>

                <Text size="xs" className="kvmb-ae-status-percent">
                    {Math.round(zoom * 100)}%
                </Text>
            </div>
        </div>
    );
};
