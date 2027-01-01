// Page design stores page decoration: page colour, watermarks (text or picture, the editor's only
// page-image concept) and borders. It is rendered on the editor shell, not in the editable body.

import type { CSSProperties } from 'react';

import type { PageMetrics } from '../pagination/pageGeometry';

export const ptToPx = (value: number) => (value * 96) / 72;

type PageScope = 'document' | 'firstPage' | 'exceptFirst';

const pageScopeApplies = (scope: PageScope, pageIndex: number): boolean =>
    scope == 'document' || (scope == 'firstPage' ? pageIndex == 0 : pageIndex > 0);

type WatermarkKind = 'none' | 'text' | 'image';
type WatermarkLayout = 'diagonal' | 'horizontal';

/** How a picture covers the sheet: `center` places it at its scale, as Word's own watermark does. */
export type WatermarkFit = 'center' | 'fill' | 'fit' | 'stretch' | 'tile';

export const WATERMARK_FITS: readonly WatermarkFit[] = ['center', 'fill', 'fit', 'stretch', 'tile'];

export interface WatermarkSetting {
    kind: WatermarkKind;
    text: string;
    fontFamily: string;
    fontSize: number;
    color: string;
    semitransparent: boolean;
    layout: WatermarkLayout;
    imageUrl: string;
    /** Picture width as a percentage of the page width, for `center` and `tile`; 0 is Auto. */
    imageScale: number;
    fit: WatermarkFit;
    /** Picture transparency, 0 (opaque) to 100. */
    transparency: number;
    washout: boolean;
}

export const EMPTY_WATERMARK: WatermarkSetting = {
    kind: 'none',
    text: '',
    fontFamily: 'Calibri,Helvetica,sans-serif',
    fontSize: 0,
    color: '#c0c0c0',
    semitransparent: true,
    layout: 'diagonal',
    imageUrl: '',
    imageScale: 0,
    fit: 'center',
    transparency: 0,
    washout: false,
};

interface WatermarkPreset {
    key: string;
    label: string;
    group: string;
    text: string;
    layout: WatermarkLayout;
}

export const WATERMARK_PRESETS: WatermarkPreset[] = [
    { key: 'confidential1', label: 'CONFIDENTIAL 1', group: 'Confidential', text: 'CONFIDENTIAL', layout: 'diagonal' },
    { key: 'confidential2', label: 'CONFIDENTIAL 2', group: 'Confidential', text: 'CONFIDENTIAL', layout: 'horizontal' },
    { key: 'doNotCopy1', label: 'DO NOT COPY 1', group: 'Confidential', text: 'DO NOT COPY', layout: 'diagonal' },
    { key: 'doNotCopy2', label: 'DO NOT COPY 2', group: 'Confidential', text: 'DO NOT COPY', layout: 'horizontal' },
    { key: 'draft1', label: 'DRAFT 1', group: 'Disclaimers', text: 'DRAFT', layout: 'diagonal' },
    { key: 'draft2', label: 'DRAFT 2', group: 'Disclaimers', text: 'DRAFT', layout: 'horizontal' },
    { key: 'sample1', label: 'SAMPLE 1', group: 'Disclaimers', text: 'SAMPLE', layout: 'diagonal' },
    { key: 'sample2', label: 'SAMPLE 2', group: 'Disclaimers', text: 'SAMPLE', layout: 'horizontal' },
    { key: 'asap1', label: 'ASAP 1', group: 'Urgent', text: 'ASAP', layout: 'diagonal' },
    { key: 'urgent1', label: 'URGENT 1', group: 'Urgent', text: 'URGENT', layout: 'diagonal' },
];

export const watermarkFromPreset = (key: string): WatermarkSetting | undefined => {
    const preset = WATERMARK_PRESETS.find((entry) => entry.key == key);

    return preset
        ? { ...EMPTY_WATERMARK, kind: 'text', text: preset.text, layout: preset.layout }
        : undefined;
};

export const matchWatermarkPreset = (watermark: WatermarkSetting): string | undefined => {
    if (watermark.kind != 'text') return undefined;

    return WATERMARK_PRESETS.find(
        (preset) =>
            preset.text == watermark.text.trim().toUpperCase() &&
            preset.layout == watermark.layout &&
            watermark.color == EMPTY_WATERMARK.color &&
            watermark.fontFamily == EMPTY_WATERMARK.fontFamily &&
            watermark.fontSize == EMPTY_WATERMARK.fontSize &&
            watermark.semitransparent == EMPTY_WATERMARK.semitransparent
    )?.key;
};

export const hasWatermark = (watermark: WatermarkSetting): boolean =>
    (watermark.kind == 'text' && !!watermark.text.trim()) ||
    (watermark.kind == 'image' && !!watermark.imageUrl);

/** One watermark and the pages it prints on; later rules win where they overlap. */
export interface WatermarkRule extends WatermarkSetting {
    id: string;
    spans: PageSpan[];
}

export interface WatermarkSet {
    rules: WatermarkRule[];
}

/** The watermark alone, without the rule's id and pages. */
export const watermarkSettingOf = ({
    kind,
    text,
    fontFamily,
    fontSize,
    color,
    semitransparent,
    layout,
    imageUrl,
    imageScale,
    fit,
    transparency,
    washout,
}: WatermarkSetting): WatermarkSetting => ({
    kind,
    text,
    fontFamily,
    fontSize,
    color,
    semitransparent,
    layout,
    imageUrl,
    imageScale,
    fit,
    transparency,
    washout,
});

const MEASURE_SIZE_PX = 100;
// Calibri's line box, the line height when the font's own metrics are unavailable.
const FALLBACK_LINE_RATIO = 1.22;

interface WatermarkTextMetrics {
    width: number;
    lineHeight: number;
}

const measuredText = new Map<string, WatermarkTextMetrics>();
let measureContext: CanvasRenderingContext2D | null | undefined;

const measureWatermarkText = (text: string, fontFamily: string): WatermarkTextMetrics => {
    const key = `${fontFamily}|${text}`;
    const cached = measuredText.get(key);

    if (cached != undefined) return cached;

    if (measureContext === undefined) {
        measureContext = document.createElement('canvas').getContext('2d');
    }

    let measured: WatermarkTextMetrics = {
        width: text.length * MEASURE_SIZE_PX * 0.78,
        lineHeight: MEASURE_SIZE_PX * FALLBACK_LINE_RATIO,
    };

    if (measureContext) {
        measureContext.font = `700 ${MEASURE_SIZE_PX}px ${fontFamily}`;
        const metrics = measureContext.measureText(text);
        const lineHeight = metrics.fontBoundingBoxAscent + metrics.fontBoundingBoxDescent;

        measured = {
            width: metrics.width,
            lineHeight: lineHeight > 0 ? lineHeight : measured.lineHeight,
        };
    }

    measuredText.set(key, measured);
    return measured;
};

const AUTO_FIT = 0.94;

export const watermarkFontSizePx = (
    watermark: WatermarkSetting,
    metrics: Pick<PageMetrics, 'pageWidthPx' | 'pageHeightPx'>
): number => {
    if (watermark.fontSize > 0) return ptToPx(watermark.fontSize);

    const text = watermark.text.trim();
    if (!text) return 12;

    const { pageWidthPx: width, pageHeightPx: height } = metrics;
    const ratio = measureWatermarkText(text, watermark.fontFamily).width / MEASURE_SIZE_PX;

    const size =
        watermark.layout == 'diagonal'
            ? (Math.SQRT2 * Math.min(width, height) * AUTO_FIT) / (ratio + 1)
            : (width * AUTO_FIT) / ratio;

    return Math.max(12, Math.min(400, size));
};

/**
 * The box Word stretches a text watermark to fill: the text's advance width by
 * the font's line height, at the size the editor draws it.
 */
export const watermarkTextBoxPx = (
    watermark: WatermarkSetting,
    metrics: Pick<PageMetrics, 'pageWidthPx' | 'pageHeightPx'>
): { width: number; height: number } => {
    const scale = watermarkFontSizePx(watermark, metrics) / MEASURE_SIZE_PX;
    const measured = measureWatermarkText(watermark.text.trim(), watermark.fontFamily);

    return { width: measured.width * scale, height: measured.lineHeight * scale };
};

const clampPercent = (value: unknown, fallback: number): number =>
    typeof value == 'number' && Number.isFinite(value)
        ? Math.max(0, Math.min(100, value))
        : fallback;

/** A picture's width as a share of the page; Auto is Word's 60% centred, or a 25% tile. */
export const watermarkScalePercent = (watermark: Pick<WatermarkSetting, 'imageScale' | 'fit'>): number =>
    watermark.imageScale > 0 ? watermark.imageScale : watermark.fit == 'tile' ? 25 : 60;

export const watermarkImageWidthPx = (
    watermark: Pick<WatermarkSetting, 'imageScale' | 'fit'>,
    metrics: Pick<PageMetrics, 'pageWidthPx'>
): number => (metrics.pageWidthPx * watermarkScalePercent(watermark)) / 100;

/** The picture's own opacity; Washout's fade is applied on top by whoever draws it. */
export const watermarkPictureOpacity = (watermark: Pick<WatermarkSetting, 'transparency'>): number =>
    1 - clampPercent(watermark.transparency, 0) / 100;

/*
 * How a picture lays over the sheet, as background properties sized relative to the sheet, so a
 * preview at any scale draws exactly what the page and the PDF do.
 */
export const watermarkPictureLayout = (
    watermark: Pick<WatermarkSetting, 'imageScale' | 'fit'>
): Pick<CSSProperties, 'backgroundRepeat' | 'backgroundPosition' | 'backgroundSize'> => {
    const sized = `${watermarkScalePercent(watermark)}% auto`;
    const sizes: Record<WatermarkFit, string> = {
        center: sized,
        fill: 'cover',
        fit: 'contain',
        stretch: '100% 100%',
        tile: sized,
    };

    return {
        backgroundRepeat: watermark.fit == 'tile' ? 'repeat' : 'no-repeat',
        backgroundPosition: watermark.fit == 'tile' ? 'left top' : 'center center',
        backgroundSize: sizes[watermark.fit] ?? sized,
    };
};

export const cssImageUrl = (url: string): string => `url("${url.replace(/"/g, '%22')}")`;

export interface PageSpan {
    from: number;
    to: number | null;
}

export const LAST_PAGE_SPAN: PageSpan = { from: -1, to: -1 };

let ruleSeq = 0;

export const createRuleId = (prefix = 'rule'): string => `${prefix}${Date.now().toString(36)}${(ruleSeq += 1)}`;

/** Anything that prints on a set of pages. */
interface PageTargeted {
    id: string;
    spans: PageSpan[];
}

const absoluteSpan = (span: PageSpan, pageCount: number) => {
    const absolute = (value: number) => (value < 0 ? pageCount + 1 + value : value);

    return { from: absolute(span.from), to: span.to == null ? pageCount : absolute(span.to) };
};

const pageInSpan = (span: PageSpan, page: number, pageCount: number): boolean => {
    const { from, to } = absoluteSpan(span, pageCount);

    return page >= from && page <= to;
};

export const ruleCoversPage = (
    rule: Pick<PageTargeted, 'spans'>,
    page: number,
    pageCount: number
): boolean =>
    rule.spans.length == 0 || rule.spans.some((span) => pageInSpan(span, page, pageCount));

/** The last painted rule that covers the page: later rules paint over earlier ones. */
export const resolvePageRule = <T extends PageTargeted>(
    rules: readonly T[],
    painted: (rule: T) => boolean,
    pageIndex: number,
    pageCount: number
): T | null => {
    const total = Math.max(1, pageCount);

    for (let index = rules.length - 1; index >= 0; index -= 1) {
        const rule = rules[index];

        if (painted(rule) && ruleCoversPage(rule, pageIndex + 1, total)) return rule;
    }

    return null;
};

/** The selected rule's pages that a rule further down the list paints instead. */
export const overtakenPages = <T extends PageTargeted>(
    rules: readonly T[],
    selected: T | null,
    painted: (rule: T) => boolean,
    pageCount: number
): string => {
    if (!selected || !painted(selected)) return '';

    const total = Math.max(1, pageCount);
    const taken: PageSpan[] = [];

    for (let page = 1; page <= total; page += 1) {
        const winner = resolvePageRule(rules, painted, page - 1, total);

        if (ruleCoversPage(selected, page, total) && winner && winner.id != selected.id) {
            taken.push({ from: page, to: page });
        }
    }

    return taken.length ? describePageSpans(normalizeSpans(taken), total) : '';
};

const resolveEveryPage = <T extends PageTargeted>(
    rules: readonly T[],
    painted: (rule: T) => boolean,
    pageCount: number
): (T | null)[] => {
    const total = Math.max(1, pageCount);

    return Array.from({ length: total }, (_, index) => resolvePageRule(rules, painted, index, total));
};

export const createWatermarkRule = (patch: Partial<WatermarkRule> = {}): WatermarkRule => ({
    ...EMPTY_WATERMARK,
    kind: 'text',
    text: 'CONFIDENTIAL',
    fit: 'fill',
    id: createRuleId('wm'),
    spans: [],
    ...patch,
});

export const cloneWatermarks = (set: WatermarkSet): WatermarkSet => ({
    rules: set.rules.map((rule) => ({ ...rule, spans: rule.spans.map((span) => ({ ...span })) })),
});

export const hasWatermarks = (set: WatermarkSet): boolean => set.rules.some(hasWatermark);

export const resolvePageWatermark = (
    set: WatermarkSet,
    pageIndex: number,
    pageCount: number
): WatermarkRule | null => resolvePageRule(set.rules, hasWatermark, pageIndex, pageCount);

export const resolvePageWatermarks = (
    set: WatermarkSet,
    pageCount: number
): (WatermarkRule | null)[] => resolveEveryPage(set.rules, hasWatermark, pageCount);

export const firstCoveredPage = (
    rule: Pick<PageTargeted, 'spans'>,
    pageCount: number
): number | null => {
    const total = Math.max(1, pageCount);

    for (let page = 1; page <= total; page += 1) {
        if (ruleCoversPage(rule, page, total)) return page;
    }

    return null;
};

export const watermarkImageUrls = (set: WatermarkSet): string[] => [
    ...new Set(set.rules.map((rule) => (rule.kind == 'image' ? rule.imageUrl : '')).filter(Boolean)),
];

const isPlainSpan = (span: PageSpan): boolean =>
    span.from > 0 && span.to != null && span.to > 0;

export const normalizeSpans = (spans: PageSpan[]): PageSpan[] => {
    const clean = spans
        .filter((span) => Number.isFinite(span.from) && span.from != 0)
        .map((span) => ({
            from: Math.trunc(span.from),
            to: span.to == null || !Number.isFinite(span.to) ? null : Math.trunc(span.to),
        }))
        .map((span) =>
            isPlainSpan(span) && (span.to as number) < span.from
                ? { from: span.to as number, to: span.from }
                : span
        );

    const plain = clean.filter(isPlainSpan).sort((a, b) => a.from - b.from);
    const merged: PageSpan[] = [];

    for (const span of plain) {
        const last = merged[merged.length - 1];

        if (last && span.from <= (last.to as number) + 1) {
            last.to = Math.max(last.to as number, span.to as number);
        } else {
            merged.push({ ...span });
        }
    }

    const rest = clean.filter((span) => !isPlainSpan(span));
    const seen = new Set<string>();

    for (const span of rest) {
        const key = `${span.from}:${span.to}`;

        if (!seen.has(key)) {
            seen.add(key);
            merged.push(span);
        }
    }

    return merged;
};

export const parsePageSpans = (text: string): PageSpan[] | null => {
    const parts = text
        .split(',')
        .map((part) => part.trim())
        .filter(Boolean);

    if (!parts.length) return null;

    const spans: PageSpan[] = [];

    for (const part of parts) {
        const match = /^(\d+)\s*(?:[-–—]\s*(\d+)?)?$/.exec(part);
        if (!match) return null;

        const from = Number.parseInt(match[1], 10);
        if (!from) return null;

        const open = /[-–—]/.test(part);
        const to = match[2] ? Number.parseInt(match[2], 10) : open ? null : from;

        if (to != null && (!to || to < from)) return null;

        spans.push({ from, to });
    }

    return normalizeSpans(spans);
};

export const formatPageSpans = (spans: PageSpan[]): string =>
    spans
        .map((span) => {
            if (span.from < 0 || (span.to != null && span.to < 0)) return 'last';
            if (span.to == null) return `${span.from}-`;

            return span.from == span.to ? `${span.from}` : `${span.from}-${span.to}`;
        })
        .join(', ');

export const describePageSpans = (spans: PageSpan[], pageCount: number): string => {
    if (!spans.length) return 'Whole document';

    const total = Math.max(1, pageCount);

    if (spans.length == 1) {
        const [span] = spans;

        if (span.from == -1 && span.to == -1) return `Last page (${total})`;
        if (span.from < 0 && span.to == -1) return `Last ${-span.from} pages`;
        if (span.to == null) return `Pages ${span.from} to end`;
        if (span.from == span.to) return `Page ${span.from}`;
    }

    return `Pages ${spans
        .map((span) => {
            if (span.from < 0) return 'last';
            if (span.to == null) return `${span.from}–end`;

            return span.from == span.to ? `${span.from}` : `${span.from}–${span.to}`;
        })
        .join(', ')}`;
};

export type PageBorderSetting = 'none' | 'box' | 'shadow' | 'custom';

export interface PageBorderEdges {
    top: boolean;
    right: boolean;
    bottom: boolean;
    left: boolean;
}

type PageBorderScope = PageScope;
type PageBorderReference = 'page' | 'text';

export interface PageBorder {
    setting: PageBorderSetting;
    style: string;
    color: string;
    width: number;
    edges: PageBorderEdges;
    offset: number;
    measureFrom: PageBorderReference;
    applyTo: PageBorderScope;
}

export const ALL_EDGES: PageBorderEdges = { top: true, right: true, bottom: true, left: true };

export const NO_PAGE_BORDER: PageBorder = {
    setting: 'none',
    style: 'solid',
    color: '#000000',
    width: 0.5,
    edges: { ...ALL_EDGES },
    offset: 24,
    measureFrom: 'page',
    applyTo: 'document',
};

export const pageBorderEdges = (border: PageBorder): PageBorderEdges =>
    border.setting == 'custom' ? border.edges : { ...ALL_EDGES };

export const hasPageBorder = (border: PageBorder): boolean => {
    if (border.setting == 'none' || border.style == 'none' || border.width <= 0) return false;

    const edges = pageBorderEdges(border);

    return edges.top || edges.right || edges.bottom || edges.left;
};

export const pageBorderAppliesTo = (border: PageBorder, pageIndex: number): boolean =>
    pageScopeApplies(border.applyTo, pageIndex);

export const pageBorderInset = (border: PageBorder, metrics: PageMetrics) => {
    const offsetPx = ptToPx(border.offset);
    const limitX = metrics.pageWidthPx / 2 - 8;
    const limitY = metrics.pageHeightPx / 2 - 8;
    const clamp = (value: number, limit: number) => Math.max(0, Math.min(limit, value));

    return border.measureFrom == 'text'
        ? {
              top: clamp(metrics.marginTopPx - offsetPx, limitY),
              right: clamp(metrics.marginRightPx - offsetPx, limitX),
              bottom: clamp(metrics.marginBottomPx - offsetPx, limitY),
              left: clamp(metrics.marginLeftPx - offsetPx, limitX),
          }
        : {
              top: clamp(offsetPx, limitY),
              right: clamp(offsetPx, limitX),
              bottom: clamp(offsetPx, limitY),
              left: clamp(offsetPx, limitX),
          };
};

export interface PageDesign {
    background: string;
    watermarks: WatermarkSet;
    border: PageBorder;
}

export const DEFAULT_PAGE_DESIGN: PageDesign = {
    background: '',
    watermarks: { rules: [] },
    border: { ...NO_PAGE_BORDER, edges: { ...ALL_EDGES } },
};

export const clonePageDesign = (design: PageDesign): PageDesign => ({
    background: design.background,
    watermarks: cloneWatermarks(design.watermarks),
    border: { ...design.border, edges: { ...design.border.edges } },
});

const isPageDesignEmpty = (design: PageDesign): boolean =>
    !design.background && !hasWatermarks(design.watermarks) && !hasPageBorder(design.border);

const PAGE_DESIGN_ATTR = 'data-kvmb-page-design';

interface StoredWatermark extends Partial<WatermarkSetting> {
    id?: string;
    spans?: PageSpan[];
}

interface StoredPageDesign {
    background?: string;
    watermarks?: StoredWatermark[];
    border?: Partial<PageBorder>;
}

const readWatermark = (stored: StoredWatermark): WatermarkRule | null => {
    if (!stored || typeof stored != 'object') return null;

    const setting = watermarkSettingOf({
        ...EMPTY_WATERMARK,
        ...stored,
        fit: WATERMARK_FITS.find((fit) => fit == stored.fit) ?? EMPTY_WATERMARK.fit,
        transparency: clampPercent(stored.transparency, EMPTY_WATERMARK.transparency),
    });
    if (!hasWatermark(setting)) return null;

    const spans = Array.isArray(stored.spans)
        ? stored.spans.filter((span) => span && typeof span.from == 'number')
        : [];

    return {
        ...setting,
        id: typeof stored.id == 'string' && stored.id ? stored.id : createRuleId('wm'),
        spans: normalizeSpans(spans),
    };
};

export const serializePageDesign = (design: PageDesign): Record<string, string> => {
    if (isPageDesignEmpty(design)) return {};

    const stored: StoredPageDesign = {
        background: design.background,
        watermarks: design.watermarks.rules
            .filter(hasWatermark)
            .map((rule) => ({ ...watermarkSettingOf(rule), id: rule.id, spans: rule.spans })),
        border: design.border,
    };

    return { [PAGE_DESIGN_ATTR]: JSON.stringify(stored) };
};

export const parsePageDesign = (source: Element | null): PageDesign => {
    const raw = source?.getAttribute(PAGE_DESIGN_ATTR);
    if (!raw) return clonePageDesign(DEFAULT_PAGE_DESIGN);

    let stored: StoredPageDesign;

    try {
        stored = JSON.parse(raw) as StoredPageDesign;
    } catch {
        return clonePageDesign(DEFAULT_PAGE_DESIGN);
    }

    return {
        background: typeof stored.background == 'string' ? stored.background : '',
        watermarks: {
            rules: (Array.isArray(stored.watermarks) ? stored.watermarks : [])
                .map(readWatermark)
                .filter((rule): rule is WatermarkRule => rule != null),
        },
        border: {
            ...NO_PAGE_BORDER,
            ...stored.border,
            edges: { ...ALL_EDGES, ...stored.border?.edges },
        },
    };
};
