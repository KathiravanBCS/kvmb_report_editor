// What a pointer drag does to a floating box's rect.
import { MIN_SIZE_PX } from './model';
import type { FloatingRectPx } from './model';

/** The eight corners and edges, as Word draws them, plus the move grab. */
export type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

export type GrabMode = 'move' | ResizeHandle;

export const RESIZE_HANDLES: ResizeHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

export const HANDLE_CURSORS: Record<ResizeHandle, string> = {
    nw: 'nwse-resize',
    n: 'ns-resize',
    ne: 'nesw-resize',
    e: 'ew-resize',
    se: 'nwse-resize',
    s: 'ns-resize',
    sw: 'nesw-resize',
    w: 'ew-resize',
};

/** Where each handle sits, as a fraction of the box. */
export const HANDLE_ORIGIN: Record<ResizeHandle, { x: number; y: number }> = {
    nw: { x: 0, y: 0 },
    n: { x: 0.5, y: 0 },
    ne: { x: 1, y: 0 },
    e: { x: 1, y: 0.5 },
    se: { x: 1, y: 1 },
    s: { x: 0.5, y: 1 },
    sw: { x: 0, y: 1 },
    w: { x: 0, y: 0.5 },
};

/** A rect after `dx`/`dy` of drag on `handle`. */
export const applyGrab = (
    start: FloatingRectPx,
    handle: GrabMode,
    dx: number,
    dy: number,
    area?: FloatingRectPx,
    keepAspect = false
): FloatingRectPx => {
    if (handle == 'move') {
        return { ...start, left: start.left + dx, top: start.top + dy };
    }

    const west = handle == 'nw' || handle == 'w' || handle == 'sw';
    const east = handle == 'ne' || handle == 'e' || handle == 'se';
    const north = handle == 'nw' || handle == 'n' || handle == 'ne';
    const south = handle == 'sw' || handle == 's' || handle == 'se';

    let { left, top, width, height } = start;

    if (east) width = Math.max(MIN_SIZE_PX.width, start.width + dx);

    if (west) {
        width = Math.max(MIN_SIZE_PX.width, start.width - dx);
        left = start.left + start.width - width;
    }

    if (south) height = Math.max(MIN_SIZE_PX.height, start.height + dy);

    if (north) {
        height = Math.max(MIN_SIZE_PX.height, start.height - dy);
        top = start.top + start.height - height;
    }

    if (keepAspect && (east || west) && (north || south) && start.width > 0 && start.height > 0) {
        const scale = Math.max(
            width / start.width,
            height / start.height,
            MIN_SIZE_PX.width / start.width,
            MIN_SIZE_PX.height / start.height
        );

        width = start.width * scale;
        height = start.height * scale;
        if (west) left = start.left + start.width - width;
        if (north) top = start.top + start.height - height;
    }

    const minLeft = area?.left ?? 0;
    const minTop = area?.top ?? 0;

    if (left < minLeft) {
        width = Math.max(MIN_SIZE_PX.width, width - (minLeft - left));
        left = minLeft;
    }

    if (top < minTop) {
        height = Math.max(MIN_SIZE_PX.height, height - (minTop - top));
        top = minTop;
    }

    return { left, top, width, height };
};
