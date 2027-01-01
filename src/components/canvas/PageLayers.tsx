// Page chrome: the sheets, decoration and frame drawn behind and in front of the editable content.

import { useCallback, useLayoutEffect, useRef } from 'react';

import { getPageTop } from '../../features/pagination/pageGeometry';
import type { PageMetrics, RunningReserve } from '../../features/pagination/pageGeometry';
import type { Footnote } from '../../features/references/model';
import { RUNNING_SLOTS, hasRunningContent, runningOnPage } from '../../features/header-footer/headerFooter';
import { resolvePageFields } from '../../features/page-numbers/pageNumbering';
import { hasObjectsIn } from '../../features/floating/model';
import type { FloatingObject } from '../../features/floating/model';
import { renderFloatingLayer } from '../../features/floating/serialize';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import {
    cssImageUrl,
    hasPageBorder,
    hasWatermark,
    pageBorderAppliesTo,
    pageBorderEdges,
    pageBorderInset,
    watermarkFontSizePx,
    watermarkPictureLayout,
    watermarkPictureOpacity,
} from '../../features/page-design/pageDesign';
import type { PageBorder, PageDesign, WatermarkRule, WatermarkSetting } from '../../features/page-design/pageDesign';

const SEMITRANSPARENT_ALPHA = 0.45;
const SHADOW_OFFSET_PX = 4;

export const SheetWatermark = ({
    watermark,
    metrics,
    scale = 1,
}: {
    watermark: WatermarkSetting | null;
    metrics: PageMetrics;
    scale?: number;
}) => {
    if (!watermark || !hasWatermark(watermark)) return null;

    const picture = watermark.kind == 'image';
    const faded = picture ? watermark.washout : watermark.semitransparent;
    const opacity = (faded ? SEMITRANSPARENT_ALPHA : 1) * (picture ? watermarkPictureOpacity(watermark) : 1);

    return (
        <div className="kvmb-ae-watermark" style={{ opacity }}>
            {watermark.kind == 'text' ? (
                <span
                    className="kvmb-ae-watermark-text"
                    style={{
                        fontFamily: watermark.fontFamily,
                        fontSize: watermarkFontSizePx(watermark, metrics) * scale,
                        color: watermark.color,
                        transform:
                            watermark.layout == 'diagonal' ? 'rotate(-45deg)' : undefined,
                    }}
                >
                    {watermark.text}
                </span>
            ) : (
                <div
                    className={`kvmb-ae-watermark-picture${watermark.washout ? ' kvmb-ae-watermark-washout' : ''}`}
                    style={{ backgroundImage: cssImageUrl(watermark.imageUrl), ...watermarkPictureLayout(watermark) }}
                />
            )}
        </div>
    );
};

export const SheetBorder = ({
    border,
    metrics,
    pageIndex,
}: {
    border: PageBorder;
    metrics: PageMetrics;
    pageIndex: number;
}) => {
    if (!hasPageBorder(border) || !pageBorderAppliesTo(border, pageIndex)) return null;

    const edges = pageBorderEdges(border);
    const line = `${border.width}pt ${border.style} ${border.color}`;

    return (
        <div
            className="kvmb-ae-page-border"
            style={{
                ...pageBorderInset(border, metrics),
                borderTop: edges.top ? line : undefined,
                borderRight: edges.right ? line : undefined,
                borderBottom: edges.bottom ? line : undefined,
                borderLeft: edges.left ? line : undefined,
                boxShadow:
                    border.setting == 'shadow'
                        ? `${SHADOW_OFFSET_PX}px ${SHADOW_OFFSET_PX}px 0 ${border.color}`
                        : undefined,
            }}
        />
    );
};

interface PageChromeLayerProps {
    metrics: PageMetrics;
    pageCount: number;
    design: PageDesign;
    watermarks: (WatermarkRule | null)[];
}

/** One page's painted surface, at `top` within whatever encloses it. */
const SheetChrome = ({
    metrics,
    design,
    watermark,
    top,
}: {
    metrics: PageMetrics;
    design: PageDesign;
    watermark: WatermarkRule | null;
    top: number;
}) => (
    <div
        className="kvmb-ae-sheet"
        style={{
            top,
            height: metrics.pageHeightPx,
            background: design.background || undefined,
        }}
    >
        <SheetWatermark watermark={watermark} metrics={metrics} />
    </div>
);

export const PageChromeLayer = ({
    metrics,
    pageCount,
    design,
    watermarks,
}: PageChromeLayerProps) => {
    const pages = Array.from({ length: Math.max(1, pageCount) }, (_, index) => index);

    return (
        <div className="kvmb-ae-chrome" aria-hidden="true">
            {pages.map((index) => (
                <SheetChrome
                    key={index}
                    metrics={metrics}
                    design={design}
                    watermark={watermarks[index] ?? null}
                    top={getPageTop(index, metrics)}
                />
            ))}
        </div>
    );
};

// The editable stream is one element spanning every sheet, so a block straddling a page break
// paints its background through the margins and gutter; redrawing the page surface over that band
// is what keeps a page looking like a page.
const PageGapMask = ({
    metrics,
    pageCount,
    design,
    watermarks,
}: PageChromeLayerProps) => {
    const gaps = Array.from({ length: Math.max(0, pageCount - 1) }, (_, index) => index);
    const sheetTail = metrics.pageHeightPx - metrics.marginBottomPx;

    return (
        <>
            {gaps.map((index) => (
                <div
                    key={`mask-${index}`}
                    className="kvmb-ae-gap-mask"
                    style={{
                        top: getPageTop(index, metrics) + sheetTail,
                        height: metrics.marginBottomPx + metrics.gapPx + metrics.marginTopPx,
                    }}
                >
                    <SheetChrome
                        metrics={metrics}
                        design={design}
                        watermark={watermarks[index] ?? null}
                        top={-sheetTail}
                    />
                    <div
                        className="kvmb-ae-gutter"
                        style={{ top: metrics.marginBottomPx, height: metrics.gapPx }}
                    />
                    <SheetChrome
                        metrics={metrics}
                        design={design}
                        watermark={watermarks[index + 1] ?? null}
                        top={metrics.marginBottomPx + metrics.gapPx}
                    />
                </div>
            ))}
        </>
    );
};

interface PageFrameLayerProps {
    metrics: PageMetrics;
    pageCount: number;
    showGuides: boolean;
    headerFooter: HeaderFooterState;
    floatingObjects: readonly FloatingObject[];
    design: PageDesign;
    watermarks: (WatermarkRule | null)[];
    editingSlot: RunningSlot | null;
    editingPage: number;
    footnotesByPage: Footnote[][];
    onBandHeights(heights: Map<number, number>): void;
    onRunningHeights(reserve: Partial<RunningReserve>): void;
    onEditRunning(slot: RunningSlot, page: number): void;
}

const BAND_GAP_PX = 4;

export const PageFrameLayer = ({
    metrics,
    pageCount,
    showGuides,
    headerFooter,
    floatingObjects,
    design,
    watermarks,
    editingSlot,
    editingPage,
    footnotesByPage,
    onBandHeights,
    onRunningHeights,
    onEditRunning,
}: PageFrameLayerProps) => {
    const total = Math.max(1, pageCount);
    const pages = Array.from({ length: total }, (_, index) => index);
    const bandRefs = useRef<Map<number, HTMLElement>>(new Map());
    const runningRefs = useRef<Record<RunningSlot, Map<number, HTMLElement>>>({
        header: new Map(),
        footer: new Map(),
    });

    const registerBand = useCallback((page: number, el: HTMLElement | null) => {
        if (el) bandRefs.current.set(page, el);
        else bandRefs.current.delete(page);
    }, []);

    const registerRunning = useCallback((slot: RunningSlot, page: number, el: HTMLElement | null) => {
        if (el) runningRefs.current[slot].set(page, el);
        else runningRefs.current[slot].delete(page);
    }, []);

    const painted = useCallback(
        (slot: RunningSlot): HTMLElement[] =>
            [...runningRefs.current[slot]].filter(([page]) => page < total).map(([, el]) => el),
        [total]
    );

    // Every page's body sits the same, clear of the tallest header or footer any page prints.
    const measure = useCallback(() => {
        const heights = new Map<number, number>();

        for (const [page, el] of bandRefs.current) {
            if (page >= total) continue;
            const height = el.offsetHeight;
            if (height > 0) heights.set(page, height + BAND_GAP_PX);
        }

        onBandHeights(heights);

        const reserve: Partial<RunningReserve> = {};
        for (const slot of RUNNING_SLOTS) {
            reserve[slot] = Math.max(0, ...painted(slot).map((el) => el.offsetHeight));
        }

        onRunningHeights(reserve);
    }, [total, painted, onBandHeights, onRunningHeights]);

    useLayoutEffect(measure);

    useLayoutEffect(() => {
        if (typeof ResizeObserver == 'undefined') return;

        const observer = new ResizeObserver(measure);

        for (const slot of RUNNING_SLOTS) {
            for (const el of painted(slot)) observer.observe(el);
        }
        for (const el of bandRefs.current.values()) observer.observe(el);

        return () => observer.disconnect();
    }, [measure, painted, headerFooter, floatingObjects, total, editingSlot, editingPage]);

    const runningAt = (slot: RunningSlot, index: number) => {
        const { html, rule } = runningOnPage(headerFooter, slot, index, total);

        return {
            html,
            ruleId: rule,
            shown: hasRunningContent(html) || hasObjectsIn(floatingObjects, slot, rule),
        };
    };

    const sides = { left: metrics.marginLeftPx, right: metrics.marginRightPx };
    const headerStyle = { ...sides, top: metrics.headerDistancePx };
    const footerStackStyle = { ...sides, bottom: metrics.footerDistancePx };

    return (
        <div className="kvmb-ae-frame" aria-hidden="true">
            <PageGapMask
                metrics={metrics}
                pageCount={total}
                design={design}
                watermarks={watermarks}
            />

            {pages.map((index) => {
                const live = (slot: RunningSlot) => editingSlot == slot && editingPage == index;
                const header = runningAt('header', index);
                const footer = runningAt('footer', index);

                return (
                    <div
                        key={index}
                        className="kvmb-ae-frame-sheet"
                        style={{ top: getPageTop(index, metrics), height: metrics.pageHeightPx }}
                    >
                        {showGuides && (
                            <div
                                className="kvmb-ae-guides"
                                style={{
                                    top: metrics.marginTopPx,
                                    right: metrics.marginRightPx,
                                    bottom: metrics.marginBottomPx,
                                    left: metrics.marginLeftPx,
                                }}
                            />
                        )}

                        <SheetBorder border={design.border} metrics={metrics} pageIndex={index} />

                        {header.shown && !live('header') && (
                            <div
                                ref={(el) => registerRunning('header', index, el)}
                                className={`kvmb-ae-running kvmb-ae-running-header${
                                    editingSlot ? ' kvmb-ae-running-dim' : ' kvmb-ae-running-hit'
                                }`}
                                style={headerStyle}
                                onDoubleClick={() => onEditRunning('header', index)}
                                dangerouslySetInnerHTML={{
                                    __html:
                                        resolvePageFields(header.html, headerFooter.numbering, index, total) +
                                        renderFloatingLayer(floatingObjects, 'header', header.ruleId),
                                }}
                            />
                        )}

                        {((footnotesByPage[index]?.length ?? 0) > 0 || (footer.shown && !live('footer'))) && (
                            <div className="kvmb-ae-footer-stack" style={footerStackStyle}>
                                {footer.shown && !live('footer') && (
                                    <div
                                        ref={(el) => registerRunning('footer', index, el)}
                                        className={`kvmb-ae-running kvmb-ae-running-footer${
                                            editingSlot ? ' kvmb-ae-running-dim' : ' kvmb-ae-running-hit'
                                        }`}
                                        onDoubleClick={() => onEditRunning('footer', index)}
                                        dangerouslySetInnerHTML={{
                                            __html:
                                                resolvePageFields(footer.html, headerFooter.numbering, index, total) +
                                                renderFloatingLayer(
                                                    floatingObjects,
                                                    'footer',
                                                    footer.ruleId
                                                ),
                                        }}
                                    />
                                )}

                                {(footnotesByPage[index]?.length ?? 0) > 0 && (
                                    <div
                                        className="kvmb-ae-footnote-band"
                                        ref={(el) => registerBand(index, el)}
                                    >
                                        <div className="kvmb-ae-footnote-rule" />
                                        {footnotesByPage[index].map((footnote) => (
                                            <p
                                                key={footnote.id}
                                                className="kvmb-ae-footnote-item"
                                            >
                                                <sup className="kvmb-ae-footnote-number">
                                                    {footnote.sequence}
                                                </sup>
                                                {footnote.text}
                                            </p>
                                        ))}
                                    </div>
                                )}
                            </div>
                        )}
                    </div>
                );
            })}
        </div>
    );
};
