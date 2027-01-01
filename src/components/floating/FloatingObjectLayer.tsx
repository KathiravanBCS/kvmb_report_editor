// The floating layer: objects drawn over a region, not inside it.
import { useCallback, useEffect, useLayoutEffect, useRef } from 'react';
import type { CSSProperties, PointerEvent as ReactPointerEvent } from 'react';
import type { ContentModelSegmentFormat, IEditor } from 'roosterjs-content-model-types';

import type { EditorBundle } from '../../core/editor.types';
import { FloatingTextEditor } from './FloatingTextEditor';
import { floatingBoxStyle } from '../../features/floating/serialize';
import { HANDLE_CURSORS, HANDLE_ORIGIN, RESIZE_HANDLES, applyGrab } from '../../features/floating/interaction';
import type { GrabMode } from '../../features/floating/interaction';
import { fromRectPx, isFloatingPicture, pictureHtml, pictureSource, toRectPx } from '../../features/floating/model';
import type { FloatingContainer, FloatingObject, FloatingRectPx } from '../../features/floating/model';
import { emuToPx } from '../../features/floating/units';

/** The strips along a box's four edges that take it as an object. */
const GRIPS = ['n', 'e', 's', 'w'] as const;

/** Whether a press landed on a box's text, which belongs to the caret. */
const onText = (target: EventTarget | null): boolean =>
    target instanceof Element && !!target.closest('.kvmb-ae-floating-surface');

// One box of the layer, matched by attribute rather than by selector: an id revived from a stored
// document is whatever that document held, and a quote in one would break a selector string (or
// need CSS.escape, which is not everywhere).
const findBox = (layer: HTMLElement | null, id: string): HTMLElement | null => {
    for (const child of layer?.children ?? []) {
        if (child instanceof HTMLElement && child.dataset.kvmbFloatingId == id) return child;
    }

    return null;
};

/** A collapsed range just after the last character of a box's text. */
const endOfText = (surface: Element): Range => {
    const range = document.createRange();
    const walker = document.createTreeWalker(surface, NodeFilter.SHOW_TEXT);
    let last: Text | null = null;

    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node instanceof Text && node.data.length) last = node;
    }

    if (last) {
        range.setStart(last, last.data.length);
    } else {
        const blocks = surface.querySelectorAll('p, div, li, td');
        range.setStart(blocks[blocks.length - 1] ?? surface, 0);
    }

    range.collapse(true);
    return range;
};

/** A rect onto an element's inline style, in the px the canvas lays out in. */
const writeRect = (box: HTMLElement, rect: FloatingRectPx): void => {
    box.style.left = `${Math.round(rect.left)}px`;
    box.style.top = `${Math.round(rect.top)}px`;
    box.style.width = `${Math.round(rect.width)}px`;
    box.style.height = `${Math.round(rect.height)}px`;
};

/** Equal as drawn: a gesture that moved less than a pixel moved nothing. */
const sameRect = (a: FloatingRectPx, b: FloatingRectPx): boolean =>
    Math.round(a.left) == Math.round(b.left) &&
    Math.round(a.top) == Math.round(b.top) &&
    Math.round(a.width) == Math.round(b.width) &&
    Math.round(a.height) == Math.round(b.height);

/**
 * Where a box may be dragged, in the layer's own px: the page's whole top or bottom margin band,
 * which the running zone around the layer marks — the band the PDF prints a header or footer into,
 * so a box prints where it was dropped.
 */
const dragArea = (layer: HTMLElement, scale: number): FloatingRectPx => {
    const zone = layer.closest<HTMLElement>('[data-kvmb-floating-area]');
    if (!zone)
        return {
            left: 0,
            top: 0,
            width: layer.offsetWidth,
            height: layer.offsetHeight,
        };

    const band = zone.getBoundingClientRect();
    const origin = layer.getBoundingClientRect();

    return {
        left: (band.left - origin.left) / scale,
        top: (band.top - origin.top) / scale,
        width: band.width / scale,
        height: band.height / scale,
    };
};

/** Rendered size over layout size. */
const scaleOf = (element: HTMLElement | null): number => {
    const layoutWidth = element?.offsetWidth ?? 0;
    if (!element || !layoutWidth) return 1;

    const scale = element.getBoundingClientRect().width / layoutWidth;

    return scale > 0 ? scale : 1;
};

interface FloatingObjectLayerProps {
    objects: readonly FloatingObject[];
    container: FloatingContainer;
    format: ContentModelSegmentFormat;
    selectedId: string | null;
    editingId: string | null;
    onSelect(id: string | null): void;
    onEdit(id: string | null): void;
    onChange(id: string, patch: Partial<FloatingObject>): void;
    onDelete(id: string): void;
    onBundle?(bundle: EditorBundle | null): void;
    onSyncState?(editor: IEditor): void;
}

export const FloatingObjectLayer = ({
    objects,
    container,
    format,
    selectedId,
    editingId,
    onSelect,
    onEdit,
    onChange,
    onDelete,
    onBundle,
    onSyncState,
}: FloatingObjectLayerProps) => {
    const layerRef = useRef<HTMLDivElement | null>(null);
    const gestureRef = useRef<{ id: string; rect: FloatingRectPx } | null>(null);
    const bundlesRef = useRef(new Map<string, EditorBundle>());

    useLayoutEffect(() => {
        const gesture = gestureRef.current;
        if (!gesture) return;

        const box = findBox(layerRef.current, gesture.id);
        if (box) writeRect(box, gesture.rect);
    });

    useEffect(() => {
        const bundle = editingId ? (bundlesRef.current.get(editingId) ?? null) : null;
        onBundle?.(bundle);

        const editor = bundle?.editor;
        if (!editingId || !editor || editor.isDisposed() || editor.hasFocus()) return;

        editor.focus();

        const surface = findBox(layerRef.current, editingId)?.querySelector(
            '.kvmb-ae-floating-surface'
        );
        if (surface) {
            editor.setDOMSelection({
                type: 'range',
                range: endOfText(surface),
                isReverted: false,
            });
        }
    }, [editingId, onBundle]);

    const registerBundle = (id: string, bundle: EditorBundle | null) => {
        if (bundle) bundlesRef.current.set(id, bundle);
        else bundlesRef.current.delete(id);

        if (id == editingId) onBundle?.(bundle);
    };

    const startGrab = useCallback(
        (event: ReactPointerEvent<HTMLElement>, object: FloatingObject, mode: GrabMode) => {
            if (event.button != 0 || object.locked) return;

            event.preventDefault();
            event.stopPropagation();

            const box = event.currentTarget.closest<HTMLElement>('[data-kvmb-floating-id]');
            const layer = layerRef.current;
            if (!box || !layer) return;

            const scale = scaleOf(layer);
            const limit = dragArea(layer, scale);
            const start = toRectPx(object);
            const originX = event.clientX;
            const originY = event.clientY;
            const pointerId = event.pointerId;
            const target = event.currentTarget;

            let latest = start;

            box.setAttribute('data-kvmb-floating-active', mode);
            target.setPointerCapture(pointerId);
            gestureRef.current = { id: object.id, rect: start };

            const onMove = (move: PointerEvent) => {
                latest = applyGrab(
                    start,
                    mode,
                    (move.clientX - originX) / scale,
                    (move.clientY - originY) / scale,
                    limit,
                    isFloatingPicture(object)
                );

                gestureRef.current = { id: object.id, rect: latest };

                writeRect(box, latest);
            };

            const onEnd = () => {
                target.releasePointerCapture(pointerId);
                target.removeEventListener('pointermove', onMove);
                target.removeEventListener('pointerup', onEnd);
                target.removeEventListener('pointercancel', onEnd);
                box.removeAttribute('data-kvmb-floating-active');
                gestureRef.current = null;

                if (sameRect(latest, start)) return;

                const patch: Partial<FloatingObject> = fromRectPx(latest, limit);

                if (isFloatingPicture(object) && patch.width && patch.height) {
                    const source = pictureSource(object);
                    if (source) {
                        patch.textHtml = pictureHtml(
                            source.src,
                            source.alt,
                            emuToPx(patch.width),
                            emuToPx(patch.height)
                        );
                    }
                }

                onChange(object.id, patch);
            };

            target.addEventListener('pointermove', onMove);
            target.addEventListener('pointerup', onEnd);
            target.addEventListener('pointercancel', onEnd);
        },
        [onChange]
    );

    const pressBox = (event: ReactPointerEvent<HTMLElement>, object: FloatingObject) => {
        if (event.button != 0 || onText(event.target)) return;

        onSelect(object.id);
        onEdit(null);
        event.currentTarget.focus({ preventScroll: true });
        startGrab(event, object, 'move');
    };

    const leaveText = (id: string) => {
        onSelect(id);
        onEdit(null);
        findBox(layerRef.current, id)?.focus({ preventScroll: true });
    };

    if (!objects.length) return null;

    return (
        <div
            ref={layerRef}
            className="kvmb-ae-floating-layer"
            data-kvmb-floating-container={container}
            style={{ pointerEvents: 'none' }}
        >
            {objects.map((object) => {
                const selected = selectedId == object.id;
                const editing = editingId == object.id;
                const picture = isFloatingPicture(object);

                return (
                    <div
                        key={object.id}
                        data-kvmb-floating-id={object.id}
                        className={
                            'kvmb-ae-floating-box' +
                            (picture ? ' kvmb-ae-floating-picture-box' : '') +
                            (selected ? ' kvmb-ae-floating-selected' : '') +
                            (editing ? ' kvmb-ae-floating-editing' : '')
                        }
                        style={{
                            pointerEvents: 'auto',
                            touchAction: 'none',
                            ...styleObject(object, toRectPx(object)),
                        }}
                        onPointerDown={(event) => pressBox(event, object)}
                        onDoubleClick={(event) => {
                            if (onText(event.target) || picture) return;
                            event.preventDefault();
                            onEdit(object.id);
                        }}
                        onFocus={(event) => {
                            if (event.target != event.currentTarget) return;
                            onSelect(object.id);
                            onEdit(null);
                            document.getSelection()?.removeAllRanges();
                        }}
                        onKeyDown={(event) => {
                            if (event.target != event.currentTarget) return;

                            if (event.key == 'Delete' || event.key == 'Backspace') {
                                event.preventDefault();
                                onDelete(object.id);
                            } else if ((event.key == 'Enter' || event.key == 'F2') && !picture) {
                                event.preventDefault();
                                onEdit(object.id);
                            }
                        }}
                        tabIndex={0}
                        role="group"
                        aria-label={picture ? 'Floating picture' : 'Floating text box'}
                    >
                        {picture ? (
                            <div
                                className="kvmb-ae-floating-picture"
                                dangerouslySetInnerHTML={{ __html: object.textHtml }}
                            />
                        ) : (
                            <FloatingTextEditor
                                initialHtml={object.textHtml}
                                format={format}
                                onBundle={(bundle) => registerBundle(object.id, bundle)}
                                onFocus={() => {
                                    onSelect(object.id);
                                    onEdit(object.id);
                                }}
                                onSyncState={(editor) => onSyncState?.(editor)}
                                onChange={(html) => onChange(object.id, { textHtml: html })}
                                onExit={() => leaveText(object.id)}
                            />
                        )}

                        {!object.locked
                            ? GRIPS.map((edge) => (
                                  <span
                                      key={edge}
                                      className="kvmb-ae-floating-grip"
                                      data-kvmb-floating-grip={edge}
                                      aria-hidden="true"
                                  />
                              ))
                            : null}

                        {selected && !object.locked
                            ? RESIZE_HANDLES.map((handle) => (
                                  <span
                                      key={handle}
                                      className="kvmb-ae-floating-handle"
                                      data-kvmb-floating-handle={handle}
                                      style={{
                                          left: `${HANDLE_ORIGIN[handle].x * 100}%`,
                                          top: `${HANDLE_ORIGIN[handle].y * 100}%`,
                                          cursor: HANDLE_CURSORS[handle],
                                          touchAction: 'none',
                                      }}
                                      onPointerDown={(event) => startGrab(event, object, handle)}
                                  />
                              ))
                            : null}
                    </div>
                );
            })}
        </div>
    );
};

/** The model's CSS as a React style object, laid out at `rect`. */
const styleObject = (object: FloatingObject, rect: FloatingRectPx): CSSProperties => {
    const style: Record<string, string> = {};

    for (const declaration of floatingBoxStyle(object).split(';')) {
        const split = declaration.indexOf(':');
        if (split < 0) continue;

        const property = declaration.slice(0, split).trim();
        const value = declaration.slice(split + 1).trim();

        if (property == 'overflow') continue;

        style[property.replace(/-([a-z])/g, (_, letter: string) => letter.toUpperCase())] = value;
    }

    style.left = `${Math.round(rect.left)}px`;
    style.top = `${Math.round(rect.top)}px`;
    style.width = `${Math.round(rect.width)}px`;
    style.height = `${Math.round(rect.height)}px`;

    return style as CSSProperties;
};
