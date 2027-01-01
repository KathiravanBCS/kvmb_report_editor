// The rich text inside one floating box.
import { useCallback, useEffect, useRef } from 'react';
import { Editor, createModelFromHtml, exportContent } from 'roosterjs-content-model-core';
import {
    AutoFormatPlugin,
    EditPlugin,
    HyperlinkPlugin,
    ImageEditPlugin,
    PastePlugin,
    ShortcutPlugin,
    createFindReplaceContext,
} from 'roosterjs-content-model-plugins';
import type { ContentModelSegmentFormat, IEditor } from 'roosterjs-content-model-types';

import { EditorStateNotifier, OpenLinkPlugin } from '../../core/editor.plugins';
import { UndoHistoryPlugin } from '../../features/history/undoHistory';
import { wordSelectionStyle } from '../../features/selection/selectionPreview';
import type { EditorBundle } from '../../core/editor.types';

interface FloatingTextEditorProps {
    initialHtml: string;
    format: ContentModelSegmentFormat;
    onBundle(bundle: EditorBundle | null): void;
    onFocus(): void;
    onSyncState(editor: IEditor): void;
    onChange(html: string): void;
    onExit(): void;
}

export const FloatingTextEditor = ({
    initialHtml,
    format,
    onBundle,
    onFocus,
    onSyncState,
    onChange,
    onExit,
}: FloatingTextEditorProps) => {
    const initialHtmlRef = useRef(initialHtml);
    const formatRef = useRef(format);
    const onBundleRef = useRef(onBundle);
    const onSyncStateRef = useRef(onSyncState);
    const onChangeRef = useRef(onChange);

    useEffect(() => {
        onBundleRef.current = onBundle;
        onSyncStateRef.current = onSyncState;
        onChangeRef.current = onChange;
    }, [onBundle, onSyncState, onChange]);

    const attach = useCallback((contentDiv: HTMLDivElement | null) => {
        if (!contentDiv) return;

        let syncHandle = 0;
        let changeHandle = 0;
        let instance: IEditor | null = null;
        let reported = '';

        const imageEditor = new ImageEditPlugin();
        const findContext = createFindReplaceContext();

        const scheduleSync = () => {
            if (syncHandle) return;
            syncHandle = requestAnimationFrame(() => {
                syncHandle = 0;
                if (instance && !instance.isDisposed() && instance.hasFocus()) {
                    onSyncStateRef.current(instance);
                }
            });
        };

        const flush = () => {
            window.clearTimeout(changeHandle);
            changeHandle = 0;
            if (!instance || instance.isDisposed()) return;

            const html = exportContent(instance, 'HTML');
            if (html == reported) return;

            reported = html;
            onChangeRef.current(html);
        };

        const scheduleChange = () => {
            window.clearTimeout(changeHandle);
            changeHandle = window.setTimeout(flush, 200);
        };

        const editor = new Editor(contentDiv, {
            coreApiOverride: { setEditorStyle: wordSelectionStyle },
            defaultSegmentFormat: formatRef.current,
            initialModel: createModelFromHtml(
                initialHtmlRef.current,
                undefined,
                undefined,
                formatRef.current
            ),
            plugins: [
                new EditPlugin({ handleTabKey: true }),
                new UndoHistoryPlugin(),
                new AutoFormatPlugin({ autoLink: true }),
                new PastePlugin(),
                new ShortcutPlugin(),
                new HyperlinkPlugin(),
                new OpenLinkPlugin(),
                imageEditor,
                new EditorStateNotifier(scheduleSync, scheduleChange),
            ],
        });

        instance = editor;
        reported = exportContent(editor, 'HTML');
        onBundleRef.current({ editor, imageEditor, findContext });

        return () => {
            cancelAnimationFrame(syncHandle);
            if (changeHandle) flush();
            instance = null;
            editor.dispose();
            onBundleRef.current(null);
        };
    }, []);

    return (
        <div
            ref={attach}
            className="kvmb-ae-floating-surface"
            role="textbox"
            aria-multiline
            aria-label="Text box content"
            onFocus={onFocus}
            onKeyDown={(event) => {
                if (event.key == 'Escape') {
                    event.preventDefault();
                    event.stopPropagation();
                    onExit();
                }
            }}
        />
    );
};
