// A body picture set "In front of text": still an <img> in its paragraph, out of the line, with its
// margins as the offset from where it is anchored. Header and footer pictures are floating objects.
import type { EditorPlugin, IEditor, PluginEvent } from 'roosterjs-content-model-types';
import type {
    ReadonlyContentModelBlockGroup,
    ReadonlyContentModelImage,
    ReadonlyContentModelParagraph,
} from 'roosterjs-content-model-types';
import { getSelectedSegmentsAndParagraphs, mutateSegment } from 'roosterjs-content-model-dom';

export const BODY_WRAP_ATTR = 'data-kvmb-wrap';

/** The same key as `BODY_WRAP_ATTR`, as the content model's dataset spells it (camelCase, written through element.dataset). */
const WRAP_KEY = 'kvmbWrap';
const IN_FRONT = 'front';

export type BodyPictureWrap = 'front' | 'inline';

export const selectedPicture = (editor: IEditor): HTMLImageElement | null => {
    const selection = editor.getDOMSelection();
    return selection?.type == 'image' ? selection.image : null;
};

export const pictureWrapOf = (image: HTMLImageElement | null): BodyPictureWrap | null =>
    image ? (image.getAttribute(BODY_WRAP_ATTR) == IN_FRONT ? 'front' : 'inline') : null;

const pixels = (value: string | undefined): number => {
    const parsed = Number.parseFloat(value ?? '0');
    return Number.isFinite(parsed) ? parsed : 0;
};

/** Sets how the selected body picture sits against the text; false when none is selected. */
export const setBodyPictureWrap = (editor: IEditor, wrap: BodyPictureWrap): boolean => {
    let changed = false;

    editor.formatContentModel(
        (model) => {
            const [hit] = getSelectedSegmentsAndParagraphs(model, false, false, true).filter(
                ([segment]) => segment.segmentType == 'Image'
            );
            if (!hit) return false;

            const [image] = hit;
            if (image.segmentType != 'Image') return false;

            const isFront = image.dataset[WRAP_KEY] == IN_FRONT;
            if (isFront == (wrap == 'front')) return false;

            if (wrap == 'front') image.dataset[WRAP_KEY] = IN_FRONT;
            else delete image.dataset[WRAP_KEY];

            image.format.marginLeft = undefined;
            image.format.marginTop = undefined;
            image.format.marginRight = undefined;
            image.format.marginBottom = undefined;
            changed = true;
            return true;
        },
        { apiName: wrap == 'front' ? 'pictureInFront' : 'pictureInline' }
    );

    return changed;
};

const findImage = (
    group: ReadonlyContentModelBlockGroup,
    id: string
): [ReadonlyContentModelParagraph, ReadonlyContentModelImage] | null => {
    for (const block of group.blocks) {
        if (block.blockType == 'Paragraph') {
            const image = block.segments.find(
                (segment): segment is ReadonlyContentModelImage =>
                    segment.segmentType == 'Image' && segment.format.id == id
            );
            if (image) return [block, image];
        } else if (block.blockType == 'BlockGroup') {
            const found = findImage(block, id);
            if (found) return found;
        } else if (block.blockType == 'Table') {
            for (const row of block.rows) {
                for (const cell of row.cells) {
                    const found = findImage(cell, id);
                    if (found) return found;
                }
            }
        }
    }

    return null;
};

/** Moves an in-front picture, found by its id, by whole pixels from where it sits. */
export const nudgeBodyPicture = (editor: IEditor, id: string, dx: number, dy: number): void => {
    editor.formatContentModel(
        (model) => {
            const found = id ? findImage(model, id) : null;
            if (!found || found[1].dataset[WRAP_KEY] != IN_FRONT) return false;

            mutateSegment(found[0], found[1], (image) => {
                image.format.marginLeft = `${Math.round(pixels(image.format.marginLeft) + dx)}px`;
                image.format.marginTop = `${Math.round(pixels(image.format.marginTop) + dy)}px`;
            });
            return true;
        },
        { apiName: 'pictureMove' }
    );
};

const DRAG_THRESHOLD_PX = 4;
const HANDLE_INSET_PX = 12;

interface Drag {
    image: HTMLImageElement;
    startX: number;
    startY: number;
    scale: number;
    ghost: HTMLElement | null;
    dx: number;
    dy: number;
}

/** Drags an in-front body picture: a dashed outline follows the pointer, the move lands on release. */
/** What the eye sees of a picture: the image editor draws a selected one inside a shadow root. */
const drawnImage = (image: HTMLImageElement): HTMLElement =>
    image.parentElement?.shadowRoot?.querySelector('img') ?? image;

// The image editor's wrapper carries no margins, so a selected picture would jump to its anchor.
const syncSelectedHosts = (root: HTMLElement) => {
    for (const image of Array.from(
        root.querySelectorAll<HTMLImageElement>(`img[${BODY_WRAP_ATTR}="${IN_FRONT}"]`)
    )) {
        const host = image.parentElement;
        if (!host?.shadowRoot) continue;

        // Not margins: the model reads those off a span as a block of its own.
        host.style.translate = `${image.style.marginLeft || '0px'} ${image.style.marginTop || '0px'}`;
    }
};

export class BodyPictureDragPlugin implements EditorPlugin {
    private editor: IEditor | null = null;
    private drag: Drag | null = null;
    private replaying = false;
    private readonly observer: MutationObserver;

    constructor(private readonly root: HTMLElement) {
        this.observer = new MutationObserver(() => syncSelectedHosts(this.root));
    }

    getName() {
        return 'KvmbBodyPictureDrag';
    }

    initialize(editor: IEditor) {
        this.editor = editor;
        this.observer.observe(this.root, { childList: true, subtree: true });
    }

    dispose() {
        this.observer.disconnect();
        this.end(false);
        this.editor = null;
    }

    onPluginEvent(event: PluginEvent) {
        const editor = this.editor;
        if (!editor || event.eventType != 'mouseDown' || this.replaying) return;

        const raw = event.rawEvent;
        if (raw.button != 0 || raw.detail > 1 || raw.shiftKey || raw.ctrlKey || raw.altKey) return;

        const target = raw.target as Element | null;
        const image = target?.closest<HTMLImageElement>(`img[${BODY_WRAP_ATTR}="${IN_FRONT}"]`);
        const picture = image ?? this.pictureUnder(raw);
        if (!picture || pictureWrapOf(picture) != 'front') return;

        const rect = drawnImage(picture).getBoundingClientRect();
        const layoutWidth = picture.offsetWidth || pixels(picture.style.width);
        const scale = layoutWidth ? rect.width / layoutWidth : 1;

        // Without this the browser starts its own image drag and drops the picture into the text.
        raw.preventDefault();
        if (selectedPicture(editor) != picture) {
            editor.focus();
            editor.setDOMSelection({ type: 'image', image: picture });
        }

        this.drag = {
            image: picture,
            startX: raw.clientX,
            startY: raw.clientY,
            scale: scale || 1,
            ghost: null,
            dx: 0,
            dy: 0,
        };

        const doc = editor.getDocument();
        doc.addEventListener('mousemove', this.onMove, true);
        doc.addEventListener('mouseup', this.onUp, true);
    }

    // A selected picture is drawn by the image editor's wrapper, so the press lands there.
    private pictureUnder(raw: MouseEvent): HTMLImageElement | null {
        const editor = this.editor;
        const selected = editor ? selectedPicture(editor) : null;
        if (!selected || pictureWrapOf(selected) != 'front') return null;

        // The resize handles straddle the border, so only the inside of the picture drags it.
        const box = drawnImage(selected).getBoundingClientRect();
        const inset = Math.min(HANDLE_INSET_PX, box.width / 4, box.height / 4);
        const inside =
            raw.clientX >= box.left + inset &&
            raw.clientX <= box.right - inset &&
            raw.clientY >= box.top + inset &&
            raw.clientY <= box.bottom - inset;
        const target = raw.target as Element | null;

        return inside && !!target && selected.parentElement?.contains(target) ? selected : null;
    }

    private onMove = (event: MouseEvent) => {
        const drag = this.drag;
        if (!drag) return;

        const dx = event.clientX - drag.startX;
        const dy = event.clientY - drag.startY;

        if (!drag.ghost) {
            if (Math.hypot(dx, dy) < DRAG_THRESHOLD_PX) return;

            const rect = drawnImage(drag.image).getBoundingClientRect();
            const ghost = drag.image.ownerDocument.createElement('div');
            ghost.setAttribute('data-kvmb-drag-ghost', '');
            Object.assign(ghost.style, {
                position: 'fixed',
                left: `${rect.left}px`,
                top: `${rect.top}px`,
                width: `${rect.width}px`,
                height: `${rect.height}px`,
                border: '1.5px dashed #228be6',
                background: 'rgba(34,139,230,.12)',
                pointerEvents: 'none',
                zIndex: '10000',
            });
            drag.image.ownerDocument.body.appendChild(ghost);
            drag.ghost = ghost;
        }

        drag.dx = dx;
        drag.dy = dy;
        drag.ghost.style.transform = `translate(${dx}px, ${dy}px)`;
        event.preventDefault();
    };

    private onUp = () => {
        if (!this.drag) return;

        // The release goes on to the editor: the image editor draws its handles when it sees it.
        this.end(true);
    };

    private end(commit: boolean) {
        const drag = this.drag;
        const editor = this.editor;
        this.drag = null;
        if (!drag) return;

        const doc = drag.image.ownerDocument;
        doc.removeEventListener('mousemove', this.onMove, true);
        doc.removeEventListener('mouseup', this.onUp, true);
        drag.ghost?.remove();

        if (!commit || !editor || !drag.ghost) return;

        const id = drag.image.id;
        nudgeBodyPicture(editor, id, drag.dx / drag.scale, drag.dy / drag.scale);

        // The rewrite redraws the picture bare; the image editor only draws its handles for a
        // release on a selected image.
        window.setTimeout(() => {
            const moved = id && !editor.isDisposed() ? doc.getElementById(id) : null;
            if (!(moved instanceof HTMLImageElement)) return;

            const at = moved.getBoundingClientRect();
            const press = { bubbles: true, button: 0, clientX: at.left + at.width / 2, clientY: at.top + at.height / 2 };

            this.replaying = true;
            moved.dispatchEvent(new MouseEvent('mousedown', press));
            this.replaying = false;
            moved.dispatchEvent(new MouseEvent('mouseup', press));
        }, 0);
    }
}
