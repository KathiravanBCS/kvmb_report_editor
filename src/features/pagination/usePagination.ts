/*
 * Schedules layout work and decides how little of the document a pass may look
 * at. Two things live here and nowhere else: the dirty set, and the frame
 * budget.
 *
 * A keystroke is handled by RoosterJS and the browser; the layout pass only
 * moves spacers, and only on the next animation frame. The exception is the
 * guard in run(), which hands the caret back across a pass that wrote and the
 * scroll position back across the write-back before it — see
 * PaginationSelectionPlugin. Focus is never touched.
 */
import { useCallback, useEffect, useRef, useState } from 'react';

import { createGeometryCache } from './measure';
import { getSelectionGuard } from './plugins';
import { protectModelCache } from '../content-model/modelCache';
import { registerSyncLayout } from './syncLayout';
import { runLayout } from './layout';
import { samePageAssignments } from './pageModel';
import { SPACER_SELECTOR } from './spacers';
import type { LayoutResult } from './layout';
import type { PageMetrics } from './pageGeometry';

interface PaginationState {
    pageCount: number;
    overflowCount: number;
    footnotePages: Map<string, number>;
    pages: LayoutResult['pages'];
    /** Lays out on the next frame. For discrete actions. */
    invalidate(): void;
    /** Lays out on the next frame, or once typing pauses on a slow document. */
    invalidateDeferred(): void;
    /** Forgets every measured block and lays the whole document out again. */
    relayout(): void;
}

/*
 * A pass on a settled document measures nothing and costs arithmetic, so the
 * default is simply the next frame. The idle path exists for the first pass on a
 * freshly loaded document, where every block still has to be measured: if that
 * ran over budget, the next burst waits for a pause rather than competing with
 * the keystrokes.
 */
const FRAME_BUDGET_MS = 8;
const IDLE_MS = 150;
const MAX_DEFER_MS = 600;

/** How far up from a mutation to mark elements dirty. Blocks nest shallowly. */
const MAX_DIRTY_DEPTH = 32;

/*
 * Passes the edit path may run before it gives up and leaves the layout as it
 * stands.
 *
 * The edit path settles to convergence rather than stopping after a fixed
 * couple. The first pass restores the page gaps the model-to-DOM write deleted
 * — that is the one that has to happen before anything measures the caret — and
 * each pass after it re-measures the blocks the previous pass's gaps pushed. Up
 * to about seven are needed where a break lands near a keep-together group and
 * the decision propagates down the page.
 *
 * Stopping early is not cheaper, only less stable: the same work then happens a
 * pass per frame with every intermediate layout painted, which is the page count
 * flipping and the gaps oscillating. Measured on a 45-page Word document, total
 * blocking time per edit is the same either way; converging here spends it as
 * one update instead of several visible ones.
 *
 * The ceiling exists so a construct whose margins never converge degrades into a
 * stable layout rather than hanging the keystroke that provoked it. `unconverged`
 * in the stats counts the times it was hit.
 */
const MAX_SETTLE_PASSES = 8;

/** Recheck frames the frame loop chains before it takes the layout to be oscillating and leaves it. */
const MAX_CHAINED_FRAMES = 24;

/** What a pass left behind. See the comment where it is decided, in run(). */
type Unsettled = 'settled' | 'wrote' | 'recheck';

const EMPTY: Omit<PaginationState, 'invalidate' | 'invalidateDeferred' | 'relayout'> = {
    pageCount: 1,
    overflowCount: 0,
    footnotePages: new Map(),
    pages: [],
};

interface PassStats {
    passes: number;
    totalMs: number;
    maxMs: number;
    /** Passes that measured nothing: page layout came entirely from cache. */
    fromCache: number;
    /** Passes that stopped before the end of the document. */
    stopped: number;
    measured: number;
    written: number;
    lastPageCount: number;
    /** Settles run, and the worst pass count any of them needed. */
    settles: number;
    settleMaxPasses: number;
    /** Settles that hit the ceiling with the layout still moving. */
    unconverged: number;
    /** Frame-loop recheck chains cut at MAX_CHAINED_FRAMES: an oscillating layout. */
    chainCut: number;
}

/*
 * Development instrumentation. Typing should leave `measured` in single digits
 * per keystroke and `maxMs` inside a frame however long the document is; a
 * `measured` that scales with page count means the dirty set is not being
 * honoured somewhere. Read it from the console with kvmbPaginationStats().
 */
const stats: PassStats = {
    passes: 0,
    totalMs: 0,
    maxMs: 0,
    fromCache: 0,
    stopped: 0,
    measured: 0,
    written: 0,
    lastPageCount: 0,
    settles: 0,
    settleMaxPasses: 0,
    unconverged: 0,
    chainCut: 0,
};

const recordSettle = (passes: number, converged: boolean) => {
    stats.settles += 1;
    stats.settleMaxPasses = Math.max(stats.settleMaxPasses, passes);
    if (!converged) stats.unconverged += 1;
};

const recordPass = (result: LayoutResult, ms: number) => {
    stats.passes += 1;
    stats.totalMs += ms;
    stats.maxMs = Math.max(stats.maxMs, ms);
    stats.measured += result.measured;
    stats.written += result.written;
    stats.lastPageCount = result.pageCount;
    if (result.measured == 0) stats.fromCache += 1;
    if (result.stoppedAt >= 0) stats.stopped += 1;

    const globals = window as typeof window & {
        kvmbPaginationStats?: (reset?: boolean) => PassStats;
    };

    globals.kvmbPaginationStats ??= (reset) => {
        const snapshot = { ...stats, totalMs: Math.round(stats.totalMs * 100) / 100 };

        if (reset) {
            Object.assign(stats, {
                passes: 0,
                totalMs: 0,
                maxMs: 0,
                fromCache: 0,
                stopped: 0,
                measured: 0,
                written: 0,
                settles: 0,
                settleMaxPasses: 0,
                unconverged: 0,
                chainCut: 0,
            });
        }

        return snapshot;
    };
};

const sameFootnotePages = (a: Map<string, number>, b: Map<string, number>) => {
    if (a.size != b.size) return false;
    for (const [id, page] of a) {
        if (b.get(id) != page) return false;
    }
    return true;
};

export const usePagination = (
    rootRef: React.RefObject<HTMLElement | null>,
    metrics: PageMetrics,
    enabled: boolean,
    measureFootnotes?: (footnotePages: Map<string, number>) => number[]
): PaginationState => {
    const [result, setResult] = useState(EMPTY);

    const metricsRef = useRef(metrics);
    const enabledRef = useRef(enabled);
    const measureRef = useRef(measureFootnotes);

    const cacheRef = useRef(createGeometryCache());
    const dirtyRef = useRef(new Set<HTMLElement>());
    /** Set when cached geometry cannot be trusted at all: width or page setup changed. */
    const fullRef = useRef(true);
    const observerRef = useRef<MutationObserver | null>(null);

    const frameRef = useRef(0);
    const timerRef = useRef(0);
    const deferStartRef = useRef(0);
    const slowRef = useRef(false);
    const suspendedRef = useRef(false);
    /** Guards settle() against an edit made from inside the edit it is settling. */
    const settlingRef = useRef(false);
    /** Frames chained by rechecks since the document last changed. */
    const chainRef = useRef(0);
    /** Breaks the cycle between a frame's pass and the scheduler that re-runs it. */
    const scheduleRef = useRef<() => void>(() => {});

    useEffect(() => {
        metricsRef.current = metrics;
        enabledRef.current = enabled;
        measureRef.current = measureFootnotes;
    }, [metrics, enabled, measureFootnotes]);

    /** Marks an element and its block ancestors dirty. Cheap; no geometry. */
    const soil = useCallback((node: Node | null) => {
        const root = rootRef.current;
        if (!root) return;

        let element: HTMLElement | null =
            node?.nodeType == Node.ELEMENT_NODE
                ? (node as HTMLElement)
                : (node?.parentElement ?? null);

        for (let depth = 0; element && depth < MAX_DIRTY_DEPTH; depth++) {
            if (!root.contains(element)) return;

            dirtyRef.current.add(element);
            if (element == root) return;

            element = element.parentElement;
        }
    }, [rootRef]);

    /** Marks what changed dirty. False when nothing in the batch was content. */
    const absorb = useCallback(
        (records: MutationRecord[]): boolean => {
            const root = rootRef.current;
            let real = false;

            for (const record of records) {
                /*
                 * An attribute on the content div itself is never content: it is the
                 * height React gives the element once a pass has changed the page count.
                 * Treating it as an edit closes a loop — pass sets the count, React
                 * writes the height, the write schedules a pass — that shows up as a
                 * page of height appearing and vanishing. A spacer's attributes are its
                 * size, this module's own output; soiling its block would re-zero a line
                 * band the pass had just written, and loop the same way.
                 */
                if (record.type == 'attributes' && record.target == root) continue;
                if (record.type == 'attributes' && (record.target as Element).matches(SPACER_SELECTOR)) {
                    continue;
                }

                real = true;
                soil(record.target);

                for (const added of Array.from(record.addedNodes)) soil(added);
            }

            return real;
        },
        [rootRef, soil]
    );

    /**
     * One pass. Returns true when the layout it produced needs another over the
     * blocks beside a break it just added or dropped.
     */
    const run = useCallback((): Unsettled => {
        const root = rootRef.current;
        if (!root || !enabledRef.current) return 'settled';

        // Held across the pass only: runLayout inserts, removes and re-parents
        // nodes, and a re-parented node resets every live Range inside it onto
        // the parent it left. Costs one selection read on a document of any size.
        const guard = getSelectionGuard(root);
        const caret = guard?.capture() ?? null;

        const started = performance.now();

        // The pass inserts, removes and re-parents spacers. None of that means
        // anything to the content model, and letting RoosterJS's cache observer
        // see it costs a full re-parse and full DOM rewrite on the next
        // structural edit — see modelCache.ts.
        const next = protectModelCache(root, () =>
            runLayout({
                root,
                metrics: metricsRef.current,
                cache: cacheRef.current,
                dirty: dirtyRef.current,
                full: fullRef.current,
                measureFootnotes: measureRef.current,
            })
        );

        // Only a pass that wrote can have disturbed the caret; the viewport is
        // judged separately, against the write-back before it — see restore().
        guard?.restore(caret, next.written > 0);

        // The pass writes spacers into the editor. Consuming its own records
        // keeps them from scheduling another pass, but they still count as dirty
        // so the next pass re-measures the blocks a spacer moved into.
        const own = observerRef.current?.takeRecords() ?? [];

        dirtyRef.current = new Set();
        fullRef.current = false;
        absorb(own);

        // A break that just appeared or vanished changed the margins around it,
        // which the running total cannot predict; one more pass over those
        // blocks settles it, and that pass adds no breaks of its own.
        for (const element of next.recheck) soil(element);

        /*
         * How unfinished this pass left things.
         *
         * `recheck` is a genuine "the answer may be wrong": a break appeared or
         * vanished and changed a collapsed margin no running total predicted.
         *
         * A pass that merely wrote offsets is a weaker signal. The offsets it
         * wrote are the settled ones, but the blocks they pushed were marked
         * dirty above, and measuring those can still move the page count. That
         * matters only where the count would otherwise be painted twice — on
         * the edit path, which must not paint a count the next pass contradicts.
         * Off the edit path it is a keystroke's worth of extra work for a result
         * nobody sees, so the frame loop stops here instead.
         */
        const unsettled: Unsettled =
            next.recheck.length > 0 ? 'recheck' : next.written > 0 ? 'wrote' : 'settled';

        const elapsed = performance.now() - started;
        slowRef.current = elapsed > FRAME_BUDGET_MS;

        if (import.meta.env?.DEV) {
            recordPass(next, elapsed);

            if (next.orphans.length > 0) {
                console.warn(
                    `[pagination] ${next.orphans.length} block(s) taller than the page body`,
                    next.orphans
                );
            }
        }

        setResult((prev) =>
            prev.pageCount == next.pageCount &&
            prev.overflowCount == next.overflowCount &&
            sameFootnotePages(prev.footnotePages, next.footnotePages) &&
            samePageAssignments(prev.pages, next.pages)
                ? prev
                : {
                      pageCount: next.pageCount,
                      overflowCount: next.overflowCount,
                      footnotePages: next.footnotePages,
                      pages: next.pages,
                  }
        );

        return unsettled;
    }, [rootRef, absorb, soil]);

    /**
     * Lays out to a settled state before returning, rechecks included.
     *
     * This is the path a model-to-DOM write takes. That write has just deleted
     * every spacer, and the caller — RoosterJS — is about to measure the caret
     * against the document it left behind, so the gaps have to be back before
     * we return, and the whole settle has to land in one painted frame rather
     * than one per pass.
     */
    const settle = useCallback((budget: number): Unsettled => {
        // A plugin answering contentChanged can edit again, and that edit
        // broadcasts its own rewrite straight back here. The loop already
        // running will re-run against whatever that edit leaves behind.
        if (settlingRef.current) return 'settled';
        settlingRef.current = true;

        try {
            cancelAnimationFrame(frameRef.current);
            window.clearTimeout(timerRef.current);
            frameRef.current = 0;
            timerRef.current = 0;
            deferStartRef.current = 0;

            // The write's own mutations are still sitting undelivered in the
            // observer's queue; without them this pass would treat every block
            // it rebuilt as clean and lay out against stale cached geometry.
            const changed = absorb(observerRef.current?.takeRecords() ?? []);

            // Nothing has touched the document since the last settle, so the
            // layout it left is still the answer. This is the common case for
            // the second settle of an edit, and skipping it there saves a full
            // convergence — several passes over the whole document — inside the
            // keystroke.
            if (!changed && dirtyRef.current.size == 0 && !fullRef.current) return 'settled';

            let state: Unsettled = 'settled';
            for (let pass = 0; pass < budget; pass++) {
                state = run();
                if (state == 'settled') {
                    if (import.meta.env?.DEV) recordSettle(pass + 1, true);
                    return state;
                }
            }

            if (import.meta.env?.DEV) recordSettle(budget, false);
            return state;
        } finally {
            settlingRef.current = false;
        }
    }, [absorb, run]);

    const scheduleFrame = useCallback(() => {
        if (frameRef.current) return;

        window.clearTimeout(timerRef.current);
        timerRef.current = 0;
        deferStartRef.current = 0;

        frameRef.current = requestAnimationFrame(() => {
            frameRef.current = 0;

            // One pass per frame off the edit path. Passes chained inside a
            // single task each force a synchronous reflow of the whole document
            // to read what the one before it wrote; given a frame between them
            // the browser has laid out already and the reads are free. Measured
            // at ten times the cost when they are chained.
            // Only a recheck earns another frame here. A pass that merely wrote
            // offsets has already applied them; chasing that was costing an extra
            // full pass per keystroke for a layout nobody would have seen differ.
            if (settle(1) == 'recheck' && chainRef.current++ < MAX_CHAINED_FRAMES) {
                scheduleRef.current();
                return;
            }

            if (import.meta.env?.DEV && chainRef.current > MAX_CHAINED_FRAMES) stats.chainCut += 1;
            chainRef.current = 0;
        });
    }, [settle]);

    useEffect(() => {
        scheduleRef.current = scheduleFrame;
    }, [scheduleFrame]);

    const invalidate = useCallback(() => {
        if (suspendedRef.current) return;

        chainRef.current = 0;
        scheduleFrame();
    }, [scheduleFrame]);

    const invalidateDeferred = useCallback(() => {
        if (suspendedRef.current || frameRef.current) return;

        if (!slowRef.current) {
            scheduleFrame();
            return;
        }

        const now = performance.now();
        if (!deferStartRef.current) deferStartRef.current = now;

        // Held off long enough; lay out now rather than let the pages drift
        // further from the text while the user keeps typing.
        if (now - deferStartRef.current >= MAX_DEFER_MS) {
            scheduleFrame();
            return;
        }

        window.clearTimeout(timerRef.current);
        timerRef.current = window.setTimeout(scheduleFrame, IDLE_MS);
    }, [scheduleFrame]);

    /** Every cached top is stale: page setup changed, or a host restyled the document under it. */
    const relayout = useCallback(() => {
        cacheRef.current = createGeometryCache();
        fullRef.current = true;
        invalidate();
    }, [invalidate]);

    useEffect(() => {
        relayout();
    }, [relayout, metrics, enabled]);

    /*
     * Installed for as long as the editor is attached, so the plugin that sees
     * a model-to-DOM write can put the page gaps back inside that same write's
     * task — before the caret is measured against a document that has lost them.
     */
    useEffect(() => {
        const root = rootRef.current;
        if (!root || !enabled) return;

        return registerSyncLayout(root, () => {
            chainRef.current = 0;
            // Still moving after the chained passes: hand the rest to the frame
            // loop rather than pay another reflow here.
            if (settle(MAX_SETTLE_PASSES) != 'settled') scheduleRef.current();
        });
    }, [rootRef, enabled, settle]);

    useEffect(() => {
        const root = rootRef.current;
        if (!root || !enabled) return;

        const observer = new MutationObserver((records) => {
            if (!absorb(records)) return;

                chainRef.current = 0;
                invalidateDeferred();
        });
        observer.observe(root, {
            subtree: true,
            childList: true,
            characterData: true,
            attributes: true,
        });
        observerRef.current = observer;

        // Only width matters: a height change is this pass's own output, and
        // re-running for it is the self-triggering loop.
        let width = root.clientWidth;
        const resize = new ResizeObserver((entries) => {
            const next = entries[0]?.contentRect.width ?? width;
            if (Math.abs(next - width) < 0.5) return;

            width = next;
            cacheRef.current = createGeometryCache();
            fullRef.current = true;
            invalidate();
        });
        resize.observe(root);

        const onLoad = (event: Event) => {
            const target = event.target as HTMLElement | null;
            if (target?.tagName != 'IMG') return;

            soil(target);
            invalidate();
        };
        const onCompositionStart = () => {
            suspendedRef.current = true;
        };
        const onCompositionEnd = () => {
            suspendedRef.current = false;
            invalidate();
        };

        root.addEventListener('load', onLoad, true);
        root.addEventListener('compositionstart', onCompositionStart);
        root.addEventListener('compositionend', onCompositionEnd);

        let cancelled = false;
        void root.ownerDocument.fonts?.ready.then(() => {
            if (cancelled) return;

            cacheRef.current = createGeometryCache();
            fullRef.current = true;
            invalidate();
        });

        return () => {
            cancelled = true;
            observer.disconnect();
            observerRef.current = null;
            resize.disconnect();
            root.removeEventListener('load', onLoad, true);
            root.removeEventListener('compositionstart', onCompositionStart);
            root.removeEventListener('compositionend', onCompositionEnd);
        };
    }, [rootRef, enabled, invalidate, invalidateDeferred, absorb, soil]);

    useEffect(
        () => () => {
            cancelAnimationFrame(frameRef.current);
            window.clearTimeout(timerRef.current);
            // Zero the handles too: a non-zero handle reads as "a pass is already
            // scheduled", so a stale one after a remount (StrictMode's included)
            // would make every later invalidate() a no-op.
            frameRef.current = 0;
            timerRef.current = 0;
            deferStartRef.current = 0;
        },
        []
    );

    return { ...result, invalidate, invalidateDeferred, relayout };
};
