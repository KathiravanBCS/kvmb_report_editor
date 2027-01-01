// Page geometry for the editor and DOCX import/export.

import { runningInset } from '../header-footer/headerFooter';

export type Twips = number;

const TWIPS_PER_INCH = 1440;
const TWIPS_PER_CM = TWIPS_PER_INCH / 2.54;
const PX_PER_TWIP = 96 / TWIPS_PER_INCH;
const PAGE_GAP_PX = 24;

const twipsToPx = (value: Twips) => value * PX_PER_TWIP;
export const cmToTwips = (value: number) => Math.round(value * TWIPS_PER_CM);
export const inchToTwips = (value: number) => Math.round(value * TWIPS_PER_INCH);
export const twipsToCm = (value: Twips) => value / TWIPS_PER_CM;
export const twipsToInch = (value: Twips) => value / TWIPS_PER_INCH;

export type PageSizeId =
    | 'letter'
    | 'tabloid'
    | 'legal'
    | 'statement'
    | 'executive'
    | 'a3'
    | 'a4'
    | 'a5'
    | 'b4jis'
    | 'b5jis'
    | 'custom';

interface PageSizeDef {
    id: PageSizeId;
    label: string;
    width: Twips;
    height: Twips;
}

export const PAGE_SIZES: PageSizeDef[] = [
    { id: 'letter', label: 'Letter', width: 12240, height: 15840 },
    { id: 'tabloid', label: 'Tabloid', width: 15840, height: 24480 },
    { id: 'legal', label: 'Legal', width: 12240, height: 20160 },
    { id: 'statement', label: 'Statement', width: 7920, height: 12240 },
    { id: 'executive', label: 'Executive', width: 10440, height: 15120 },
    { id: 'a3', label: 'A3', width: 16838, height: 23811 },
    { id: 'a4', label: 'A4', width: 11906, height: 16838 },
    { id: 'a5', label: 'A5', width: 8391, height: 11906 },
    { id: 'b4jis', label: 'B4 (JIS)', width: 14570, height: 20636 },
    { id: 'b5jis', label: 'B5 (JIS)', width: 10319, height: 14570 },
];

/** The longest side of any listed paper, which the size pictures are scaled against. */
export const LONGEST_PAPER_SIDE = Math.max(
    ...PAGE_SIZES.map((size) => Math.max(size.width, size.height))
);

export const MIN_PAGE_TWIPS = inchToTwips(1);
export const MAX_PAGE_TWIPS = inchToTwips(22);

export type Orientation = 'portrait' | 'landscape';

export interface Margins {
    top: Twips;
    right: Twips;
    bottom: Twips;
    left: Twips;
}

type MarginPresetId = 'normal' | 'narrow' | 'moderate' | 'wide' | 'custom';

export const MARGIN_PRESETS: Record<Exclude<MarginPresetId, 'custom'>, Margins> = {
    normal: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    narrow: { top: 720, right: 720, bottom: 720, left: 720 },
    moderate: { top: 1440, right: 1080, bottom: 1440, left: 1080 },
    wide: { top: 1440, right: 2880, bottom: 1440, left: 2880 },
};

export const MARGIN_PRESET_LABELS: Record<Exclude<MarginPresetId, 'custom'>, string> = {
    normal: 'Normal',
    narrow: 'Narrow',
    moderate: 'Moderate',
    wide: 'Wide',
};

export interface PageSetup {
    sizeId: PageSizeId;
    customWidth?: Twips;
    customHeight?: Twips;
    orientation: Orientation;
    margins: Margins;
    headerDistance?: Twips;
    footerDistance?: Twips;
}

export const DEFAULT_PAGE_SETUP: PageSetup = {
    sizeId: 'a4',
    orientation: 'portrait',
    margins: { ...MARGIN_PRESETS.normal },
};

const A4 = PAGE_SIZES.find((size) => size.id == 'a4')!;

export const getPageSizeDef = (setup: PageSetup): PageSizeDef =>
    setup.sizeId == 'custom'
        ? {
              id: 'custom',
              label: 'Custom',
              width: setup.customWidth || A4.width,
              height: setup.customHeight || A4.height,
          }
        : (PAGE_SIZES.find((size) => size.id == setup.sizeId) ?? A4);

export const findMarginPreset = (margins: Margins): MarginPresetId => {
    const match = (Object.keys(MARGIN_PRESETS) as Exclude<MarginPresetId, 'custom'>[]).find(
        (id) => {
            const preset = MARGIN_PRESETS[id];
            return (
                preset.top == margins.top &&
                preset.right == margins.right &&
                preset.bottom == margins.bottom &&
                preset.left == margins.left
            );
        }
    );

    return match ?? 'custom';
};

export type MeasurementUnit = 'cm' | 'in';

export const formatLength = (value: Twips, unit: MeasurementUnit): string => {
    const converted = unit == 'cm' ? twipsToCm(value) : twipsToInch(value);
    return `${Number(converted.toFixed(2))} ${unit}`;
};

export const describePageSize = (
    size: PageSizeDef,
    orientation: Orientation,
    unit: MeasurementUnit
): string => {
    const [width, height] =
        orientation == 'landscape' ? [size.height, size.width] : [size.width, size.height];

    return `${formatLength(width, unit)} x ${formatLength(height, unit)}`;
};

export interface PageMetrics {
    pageWidthPx: number;
    pageHeightPx: number;
    marginTopPx: number;
    marginRightPx: number;
    marginBottomPx: number;
    marginLeftPx: number;
    contentWidthPx: number;
    usableHeightPx: number;
    headerDistancePx: number;
    footerDistancePx: number;
    gapPx: number;
    stridePx: number;
}

const MIN_BODY_HEIGHT_PX = 48;

/** Rendered height of the running regions, measured from the page frame. */
export interface RunningReserve {
    header: number;
    footer: number;
}

/**
 * A running region taller than the space its distance leaves in the margin grows the margin to
 * clear it, the way Word does: the body starts exactly where the header's last line ends, and ends
 * exactly where the footer's first line begins.
 */
export const getPageMetrics = (setup: PageSetup, running?: RunningReserve): PageMetrics => {
    const size = getPageSizeDef(setup);
    const landscape = setup.orientation == 'landscape';

    const widthTwips = landscape ? size.height : size.width;
    const heightTwips = landscape ? size.width : size.height;

    const pageWidthPx = twipsToPx(widthTwips);
    const pageHeightPx = twipsToPx(heightTwips);
    const marginRightPx = twipsToPx(setup.margins.right);
    const marginLeftPx = twipsToPx(setup.margins.left);

    const declaredTopPx = twipsToPx(setup.margins.top);
    const declaredBottomPx = twipsToPx(setup.margins.bottom);
    const headerDistancePx =
        setup.headerDistance == undefined
            ? runningInset(declaredTopPx)
            : twipsToPx(setup.headerDistance);
    const footerDistancePx =
        setup.footerDistance == undefined
            ? runningInset(declaredBottomPx)
            : twipsToPx(setup.footerDistance);

    const clears = (distance: number, height: number) => (height > 0 ? distance + height : 0);

    const marginTopPx = Math.max(
        declaredTopPx,
        clears(headerDistancePx, running?.header ?? 0)
    );
    const marginBottomPx = Math.max(
        declaredBottomPx,
        clears(footerDistancePx, running?.footer ?? 0)
    );

    return {
        pageWidthPx,
        pageHeightPx,
        marginTopPx,
        marginRightPx,
        marginBottomPx,
        marginLeftPx,
        contentWidthPx: Math.max(48, pageWidthPx - marginLeftPx - marginRightPx),
        usableHeightPx: Math.max(
            MIN_BODY_HEIGHT_PX,
            pageHeightPx - marginTopPx - marginBottomPx
        ),
        headerDistancePx,
        footerDistancePx,
        gapPx: PAGE_GAP_PX,
        stridePx: pageHeightPx + PAGE_GAP_PX,
    };
};

/** The header and footer distances in force — Word's "Header from Top" and "Footer from Bottom". */
export const runningDistances = (setup: PageSetup): { header: Twips; footer: Twips } => ({
    header:
        setup.headerDistance ??
        Math.round(runningInset(twipsToPx(setup.margins.top)) / PX_PER_TWIP),
    footer:
        setup.footerDistance ??
        Math.round(runningInset(twipsToPx(setup.margins.bottom)) / PX_PER_TWIP),
});

export type PageReserve = (pageIndex: number) => number;

const NO_RESERVE: PageReserve = () => 0;

export const getPageTop = (pageIndex: number, metrics: PageMetrics): number =>
    pageIndex * metrics.stridePx;

export const getContentTop = (pageIndex: number, metrics: PageMetrics): number =>
    getPageTop(pageIndex, metrics) + metrics.marginTopPx;

export const getContentBottom = (
    pageIndex: number,
    metrics: PageMetrics,
    reserve: PageReserve = NO_RESERVE
): number => {
    const top = getContentTop(pageIndex, metrics);
    const bottom =
        getPageTop(pageIndex, metrics) + metrics.pageHeightPx - metrics.marginBottomPx;

    return Math.max(top + MIN_BODY_HEIGHT_PX, bottom - Math.max(0, reserve(pageIndex)));
};

export const getPageAt = (y: number, metrics: PageMetrics): number =>
    Math.max(0, Math.floor(y / metrics.stridePx));

export const getDocumentHeightPx = (metrics: PageMetrics, pageCount: number): number =>
    Math.max(1, pageCount) * metrics.stridePx - metrics.gapPx;

const PAGE_SETUP_ATTRS = {
    size: 'data-kvmb-page-size',
    orientation: 'data-kvmb-orientation',
    margins: 'data-kvmb-margins',
    custom: 'data-kvmb-page-custom',
    running: 'data-kvmb-running-distance',
} as const;

export const serializePageSetup = (setup: PageSetup): Record<string, string> => {
    const { margins } = setup;
    const attrs: Record<string, string> = {
        [PAGE_SETUP_ATTRS.size]: setup.sizeId,
        [PAGE_SETUP_ATTRS.orientation]: setup.orientation,
        [PAGE_SETUP_ATTRS.margins]: `${margins.top},${margins.right},${margins.bottom},${margins.left}`,
    };

    if (setup.sizeId == 'custom') {
        attrs[PAGE_SETUP_ATTRS.custom] = `${setup.customWidth ?? 0},${setup.customHeight ?? 0}`;
    }

    if (setup.headerDistance != undefined || setup.footerDistance != undefined) {
        attrs[PAGE_SETUP_ATTRS.running] = `${setup.headerDistance ?? ''},${setup.footerDistance ?? ''}`;
    }

    return attrs;
};

const clampTwips = (value: number, fallback: number) =>
    Number.isFinite(value) && value >= 0 ? value : fallback;

export const parsePageSetup = (source: Element | null): PageSetup => {
    if (!source) return { ...DEFAULT_PAGE_SETUP, margins: { ...DEFAULT_PAGE_SETUP.margins } };

    const sizeId = source.getAttribute(PAGE_SETUP_ATTRS.size) as PageSizeId | null;
    const orientation = source.getAttribute(PAGE_SETUP_ATTRS.orientation);
    const margins = (source.getAttribute(PAGE_SETUP_ATTRS.margins) ?? '')
        .split(',')
        .map((part) => Number.parseFloat(part));
    const custom = (source.getAttribute(PAGE_SETUP_ATTRS.custom) ?? '')
        .split(',')
        .map((part) => Number.parseFloat(part));
    const running = (source.getAttribute(PAGE_SETUP_ATTRS.running) ?? '')
        .split(',')
        .map((part) => Number.parseFloat(part));
    const distance = (value: number) => (Number.isFinite(value) && value >= 0 ? value : undefined);

    const known =
        sizeId && (sizeId == 'custom' || PAGE_SIZES.some((size) => size.id == sizeId))
            ? sizeId
            : DEFAULT_PAGE_SETUP.sizeId;

    return {
        sizeId: known,
        orientation: orientation == 'landscape' ? 'landscape' : 'portrait',
        margins:
            margins.length == 4
                ? {
                      top: clampTwips(margins[0], MARGIN_PRESETS.normal.top),
                      right: clampTwips(margins[1], MARGIN_PRESETS.normal.right),
                      bottom: clampTwips(margins[2], MARGIN_PRESETS.normal.bottom),
                      left: clampTwips(margins[3], MARGIN_PRESETS.normal.left),
                  }
                : { ...DEFAULT_PAGE_SETUP.margins },
        customWidth: custom.length == 2 ? clampTwips(custom[0], 11906) : undefined,
        customHeight: custom.length == 2 ? clampTwips(custom[1], 16838) : undefined,
        headerDistance: distance(running[0]),
        footerDistance: distance(running[1]),
    };
};
