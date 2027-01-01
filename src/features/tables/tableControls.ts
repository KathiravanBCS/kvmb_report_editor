// Style and clip table handles (move, resize, cell resize, row/col insert, select) that RoosterJS creates unstyled
import type {
    OnTableEditorCreatedCallback,
    TableEditFeatureName,
} from 'roosterjs-content-model-plugins';

// Container for all handles with fixed z-index to layer above fullscreen shell; empty/zero-sized to avoid blocking clicks
const ANCHOR_ID = 'kvmb-ae-table-controls';

export const TABLE_CONTROL_ANCHOR_SELECTOR = `#${ANCHOR_ID}`;

const ANCHOR_Z_INDEX = '150'; // Between fullscreen shell (100) and Mantine modals (200)

export const ensureTableControlAnchor = () => {
    const existing = document.getElementById(ANCHOR_ID);
    if (existing) return;

    const anchor = document.createElement('div');

    anchor.id = ANCHOR_ID;
    anchor.style.cssText = `position: fixed; top: 0; left: 0; width: 0; height: 0; z-index: ${ANCHOR_Z_INDEX}`;
    document.body.appendChild(anchor);
};

/** Slack allowed before a handle counts as hanging out of the canvas. */
const CLIP_SLACK_PX = 2;

// TableSelector reuses mover's element (RoosterJS handles select+drag on one box), so two keys map to same class
const CONTROL_CLASS: Record<TableEditFeatureName, string> = {
    TableMover: 'kvmb-ae-tc-mover',
    TableSelector: 'kvmb-ae-tc-mover',
    TableResizer: 'kvmb-ae-tc-resizer',
    CellResizer: 'kvmb-ae-tc-cell-resizer',
    HorizontalTableInserter: 'kvmb-ae-tc-inserter',
    VerticalTableInserter: 'kvmb-ae-tc-inserter',
    TableRowSelector: 'kvmb-ae-tc-row-selector',
    TableColumnSelector: 'kvmb-ae-tc-col-selector',
};

// Read geometry from inline styles (works for detached elements); fall back to getBoundingClientRect if missing
const controlRect = (element: HTMLElement) => {
    const top = parseFloat(element.style.top);
    const left = parseFloat(element.style.left);
    const width = parseFloat(element.style.width);
    const height = parseFloat(element.style.height);

    if ([top, left, width, height].some(Number.isNaN)) {
        return element.getBoundingClientRect();
    }

    return { top, left, bottom: top + height, right: left + width };
};

// Prevent blur when handle clicked, and restore focus with preventScroll to avoid jumping to page 1
const holdFocus = (getEditable: () => HTMLElement | null) => (event: MouseEvent) => {
    event.preventDefault();

    const editable = getEditable();

    if (editable && !editable.contains(editable.ownerDocument.activeElement)) {
        editable.focus({ preventScroll: true });
    }
};

interface TableControlOptions {
    /** The editable element the handles are being drawn around. */
    getEditable(): HTMLElement | null;
    /** Scrolling container; checked once per handle to keep them off ribbon/status bar. */
    getViewport(): HTMLElement | null;
}

/** Builds the `onTableEditorCreated` callback for a `TableEditPlugin`. */
export const createTableControlDecorator =
    ({ getEditable, getViewport }: TableControlOptions): OnTableEditorCreatedCallback =>
    (feature, element) => {
        // Both cell resizers use same class (already cursor/shape-coded per axis by RoosterJS)
        element.classList.add('kvmb-ae-tc', CONTROL_CLASS[feature]);

        const onMouseDown = holdFocus(getEditable);

        element.addEventListener('mousedown', onMouseDown);

        const viewport = getViewport();

        if (viewport) {
            const bounds = viewport.getBoundingClientRect();
            const rect = controlRect(element);

            // Hide handles extending past viewport (would cover ribbon/status bar); RoosterJS guards most, we guard selectors
            if (
                rect.top < bounds.top - CLIP_SLACK_PX ||
                rect.bottom > bounds.bottom + CLIP_SLACK_PX ||
                rect.left < bounds.left - CLIP_SLACK_PX ||
                rect.right > bounds.right + CLIP_SLACK_PX
            ) {
                element.style.visibility = 'hidden';
            }
        }

        // Rooster removes the element itself on dispose, so only the listener
        // has to be given back.
        return () => element.removeEventListener('mousedown', onMouseDown);
    };
