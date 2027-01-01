// A header or footer opened for editing, laid out the way Word lays it out.
import { useCallback, useEffect, useRef } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import { Editor, createModelFromHtml, exportContent } from 'roosterjs-content-model-core';
import {
    AutoFormatPlugin,
    EditPlugin,
    HyperlinkPlugin,
    ImageEditPlugin,
    PastePlugin,
    ShortcutPlugin,
    TableEditPlugin,
    createFindReplaceContext,
} from 'roosterjs-content-model-plugins';
import type { ContentModelSegmentFormat, IEditor } from 'roosterjs-content-model-types';

import { caretRangeAt } from '../../features/selection/caretFromPoint';
import { FitPastePlugin } from '../../features/clipboard/fitPastedContent';
import { EditorStateNotifier, OpenLinkPlugin } from '../../core/editor.plugins';
import { UndoHistoryPlugin } from '../../features/history/undoHistory';
import { wordSelectionStyle } from '../../features/selection/selectionPreview';
import {
    COLUMN_DOM_TO_MODEL_OPTIONS,
    ColumnPlaceholderPlugin,
    COLUMN_MODEL_TO_DOM_OPTIONS,
    selectColumnPlaceholder,
} from '../../features/page-layout/columnFormat';
import { PaginationPastePlugin } from '../../features/pagination/plugins';
import {
    TABLE_CONTROL_ANCHOR_SELECTOR,
    createTableControlDecorator,
    ensureTableControlAnchor,
} from '../../features/tables/tableControls';
import type { EditorBundle } from '../../core/editor.types';
import { RUNNING_LABELS } from '../../features/header-footer/headerFooter';
import type { RunningSlot } from '../../features/header-footer/headerFooter';

interface RunningEditorProps {
    slot: RunningSlot;
    label?: string;
    initialHtml: string;
    zoneStyle: CSSProperties;
    columnStyle: CSSProperties;
    format: ContentModelSegmentFormat;
    onBundle(bundle: EditorBundle | null): void;
    onSyncState(editor: IEditor): void;
    onChange(html: string, slot: RunningSlot): void;
    onExit(): void;
    onHeight?(slot: RunningSlot, height: number): void;
    overlay?: ReactNode;
    onBackgroundPointerDown?(): void;
}

export const RunningEditor = ({
    slot,
    label,
    initialHtml,
    zoneStyle,
    columnStyle,
    format,
    onBundle,
    onSyncState,
    onChange,
    onExit,
    onHeight,
    overlay,
    onBackgroundPointerDown,
}: RunningEditorProps) => {
    const initialHtmlRef = useRef(initialHtml);
    const slotRef = useRef(slot);
    const formatRef = useRef(format);
    const onBundleRef = useRef(onBundle);
    const onSyncStateRef = useRef(onSyncState);
    const onChangeRef = useRef(onChange);
    const onHeightRef = useRef(onHeight);
    const editorRef = useRef<IEditor | null>(null);
    const surfaceRef = useRef<HTMLDivElement | null>(null);

    useEffect(() => {
        onBundleRef.current = onBundle;
        onSyncStateRef.current = onSyncState;
        onChangeRef.current = onChange;
        onHeightRef.current = onHeight;
    }, [onBundle, onSyncState, onChange, onHeight]);

    const attach = useCallback((contentDiv: HTMLDivElement | null) => {
        if (!contentDiv) return;

        let syncHandle = 0;
        let changeHandle = 0;
        let instance: IEditor | null = null;
        let reported = '';

        const imageEditor = new ImageEditPlugin();
        const findContext = createFindReplaceContext();

        ensureTableControlAnchor();

        const scheduleSync = () => {
            if (syncHandle) return;
            syncHandle = requestAnimationFrame(() => {
                syncHandle = 0;
                if (instance && !instance.isDisposed()) onSyncStateRef.current(instance);
            });
        };

        const flush = () => {
            window.clearTimeout(changeHandle);
            changeHandle = 0;
            if (!instance || instance.isDisposed()) return;

            const html = exportContent(instance, 'HTML', COLUMN_MODEL_TO_DOM_OPTIONS);
            if (html == reported) return;

            reported = html;
            onChangeRef.current(html, slotRef.current);
        };

        const scheduleChange = () => {
            window.clearTimeout(changeHandle);
            changeHandle = window.setTimeout(flush, 200);
        };

        const editor = new Editor(contentDiv, {
            coreApiOverride: { setEditorStyle: wordSelectionStyle },
            defaultSegmentFormat: formatRef.current,
            defaultDomToModelOptions: COLUMN_DOM_TO_MODEL_OPTIONS,
            defaultModelToDomOptions: COLUMN_MODEL_TO_DOM_OPTIONS,
            initialModel: createModelFromHtml(
                initialHtmlRef.current,
                COLUMN_DOM_TO_MODEL_OPTIONS,
                undefined,
                formatRef.current
            ),
            plugins: [
                new ColumnPlaceholderPlugin(),
                new EditPlugin({ handleTabKey: true }),
                new UndoHistoryPlugin(),
                new AutoFormatPlugin({ autoLink: true }),
                new PaginationPastePlugin(),
                new FitPastePlugin(),
                new PastePlugin(),
                new ShortcutPlugin(),
                new TableEditPlugin(
                    TABLE_CONTROL_ANCHOR_SELECTOR,
                    createTableControlDecorator({
                        getEditable: () => contentDiv,
                        getViewport: () => contentDiv.closest<HTMLElement>('.kvmb-ae-canvas'),
                    })
                ),
                new HyperlinkPlugin(),
                new OpenLinkPlugin(),
                imageEditor,
                new EditorStateNotifier(scheduleSync, scheduleChange),
            ],
        });

        instance = editor;
        editorRef.current = editor;
        surfaceRef.current = contentDiv;
        reported = exportContent(editor, 'HTML', COLUMN_MODEL_TO_DOM_OPTIONS);
        onBundleRef.current({ editor, imageEditor, findContext });
        onSyncStateRef.current(editor);
        editor.focus();

        // After the click settles: a click inside an already selected placeholder collapses it last.
        const onPlaceholderClick = (event: MouseEvent) => {
            const part = (event.target as Element | null)?.closest('[data-kvmb-col]');
            window.setTimeout(() => !editor.isDisposed() && selectColumnPlaceholder(editor, part), 0);
        };
        contentDiv.addEventListener('click', onPlaceholderClick);
        selectColumnPlaceholder(editor, contentDiv.querySelector('[data-kvmb-col]'));

        const report = () => onHeightRef.current?.(slotRef.current, contentDiv.offsetHeight);
        const resize = typeof ResizeObserver == 'undefined' ? null : new ResizeObserver(report);

        resize?.observe(contentDiv);
        report();

        return () => {
            contentDiv.removeEventListener('click', onPlaceholderClick);
            resize?.disconnect();
            cancelAnimationFrame(syncHandle);
            if (changeHandle) flush();
            instance = null;
            editorRef.current = null;
            surfaceRef.current = null;
            editor.dispose();
            onBundleRef.current(null);
        };
    }, []);

    const placeCaretNear = (clientX: number, clientY: number) => {
        const editor = editorRef.current;
        const surface = surfaceRef.current;
        if (!editor || editor.isDisposed() || !surface) return;

        const rect = surface.getBoundingClientRect();
        const x = Math.min(Math.max(clientX, rect.left + 1), rect.right - 1);
        const y = Math.min(Math.max(clientY, rect.top + 1), rect.bottom - 1);
        const range = caretRangeAt(x, y);

        editor.focus();
        if (range && surface.contains(range.startContainer)) {
            editor.setDOMSelection({ type: 'range', range, isReverted: false });
        }
    };

    return (
        <div
            className={`kvmb-ae-running-zone kvmb-ae-running-zone-${slot}`}
            style={zoneStyle}
            data-kvmb-floating-area={slot}
            onPointerDown={(event) => {
                if (event.button != 0 || event.target != event.currentTarget) return;

                event.preventDefault();
                onBackgroundPointerDown?.();
                placeCaretNear(event.clientX, event.clientY);
            }}
            onKeyDown={(event) => {
                if (event.key == 'Escape') {
                    event.preventDefault();
                    onExit();
                }
            }}
        >
            <div
                className={`kvmb-ae-running-live kvmb-ae-running-live-${slot}`}
                style={columnStyle}
                onPointerDownCapture={(event) => {
                    const target = event.target as HTMLElement | null;
                    if (!target?.closest('[data-kvmb-floating-id]')) onBackgroundPointerDown?.();
                }}
            >
                <div
                    ref={attach}
                    className="kvmb-ae-running-surface"
                    role="textbox"
                    aria-multiline
                    aria-label={`${RUNNING_LABELS[slot]} content`}
                />
                {overlay}
            </div>
            <span className="kvmb-ae-running-tag">{label ?? RUNNING_LABELS[slot]}</span>
        </div>
    );
};
