/** The editor with its file features wired in: Word both ways, PDF, and Excel tables both ways. */
import { useCallback, useImperativeHandle, useMemo, useRef, useState } from 'react';
import type { Ref } from 'react';
import { saveAs } from 'file-saver';
import { notifications } from '@mantine/notifications';
import { IconFileTypePdf, IconTableExport, IconTableImport } from '@tabler/icons-react';
import { mergeModel } from 'roosterjs-content-model-dom';
import { createModelFromHtml } from 'roosterjs-content-model-core';

import AdvancedEditor from './AdvancedEditor';
import type { AdvancedEditorHandle, AdvancedEditorProps, ExportedWord } from './AdvancedEditor';
import type { RibbonItem } from './editor.types';
import { exportFileName } from '../export/document/exportFileName';
import type { ReportDocument } from './document';
import type { ExcelImportOptions } from '../export/excel/importExcel';
import type { TablesToExcelOptions } from '../export/excel/exportExcel';
import { printDocument } from '../export/pdf/print';
import type { RenderPdf } from '../export/pdf/types';

export interface ExportedFile {
    blob: Blob;
    fileName: string;
}

export interface ExportFileOptions {
    /** False resolves with the file without saving it to the user's machine. Defaults to true. */
    download?: boolean;
}

export interface ReportEditorHandle extends AdvancedEditorHandle {
    /** The whole document, ready to save as JSON. */
    getDocument(): ReportDocument;
    /** The .docx file; null when it could not be built (the user has been told why). */
    exportWord(options?: { silent?: boolean }): Promise<ExportedWord | null>;
    /** The PDF file; null when it went to the print dialog (no `renderPdf`) or failed. */
    exportPdf(options?: ExportFileOptions): Promise<ExportedFile | null>;
    /** The document's tables as .xlsx; null when there are none. */
    exportExcel(options?: ExportFileOptions & TablesToExcelOptions): Promise<ExportedFile | null>;
    /** Inserts a workbook's sheets at the caret as tables. */
    importExcel(file: File, options?: ExcelImportOptions): Promise<void>;
}

export type ReportEditorFeature = 'importWord' | 'exportWord' | 'exportPdf' | 'importExcel' | 'exportExcel';

export interface ReportEditorProps
    extends Omit<
        AdvancedEditorProps,
        | 'initialContent'
        | 'initialPageSetup'
        | 'initialHeaderFooter'
        | 'initialFloatingObjects'
        | 'initialPageDesign'
        | 'onChange'
    > {
    /** The document to open. Read once; use the handle, or a new `key`, to load another. */
    initialDocument?: ReportDocument;
    /** Called, debounced, with the body's HTML after an edit. Read the rest with `getDocument()`. */
    onChange?(html: string): void;
    /** Renders the PDF, e.g. `createServerRenderer('/api/export/pdf')`. Without it, PDF opens the print dialog. */
    renderPdf?: RenderPdf;
    /** File features to leave out of the ribbon. */
    hiddenFeatures?: readonly ReportEditorFeature[];
    /** Called with every file the user exports. */
    onExported?(file: ExportedFile): void;
    ref?: Ref<ReportEditorHandle>;
}

const ICON = 18;
const NONE: readonly never[] = [];
const VARIABLE_CONTROLS = ['variablesPanel', 'highlightVariable', 'mapVariable'];

const message = (error: unknown) => (error instanceof Error ? error.message : 'Something went wrong.');

export const ReportEditor = ({
    ref,
    initialDocument,
    renderPdf,
    hiddenFeatures = NONE,
    onExported,
    onWordExported,
    extraTrailingItems = NONE as readonly RibbonItem[] as RibbonItem[],
    hiddenRibbonKeys = NONE,
    documentName,
    readOnly = false,
    ...rest
}: ReportEditorProps) => {
    const editorRef = useRef<AdvancedEditorHandle>(null);
    const excelInputRef = useRef<HTMLInputElement>(null);
    const [busy, setBusy] = useState<'pdf' | 'excelIn' | 'excelOut' | null>(null);

    const exportPdf = useCallback(
        async ({ download = true }: ExportFileOptions = {}): Promise<ExportedFile | null> => {
            setBusy('pdf');
            try {
                const rendered = await editorRef.current?.getPdfDocument({ title: documentName });
                if (!rendered) throw new Error('The document is still being laid out. Try again in a moment.');

                if (rendered.blockers.length) {
                    notifications.show({ title: 'Some pages may differ', message: rendered.blockers.join(' '), color: 'yellow' });
                }

                const fileName = exportFileName(documentName, 'pdf', 'document');
                const request = { html: rendered.html, page: rendered.page, fileName };

                if (!renderPdf) {
                    await printDocument(request);
                    return null;
                }

                const file = { blob: await renderPdf(request), fileName };
                if (download) saveAs(file.blob, fileName);
                onExported?.(file);

                return file;
            } catch (error) {
                notifications.show({ title: 'PDF export failed', message: message(error), color: 'red' });
                return null;
            } finally {
                setBusy(null);
            }
        },
        [documentName, renderPdf, onExported]
    );

    const exportExcel = useCallback(
        async ({ download = true, ...options }: ExportFileOptions & TablesToExcelOptions = {}): Promise<ExportedFile | null> => {
            setBusy('excelOut');
            try {
                const { exportTablesToExcel } = await import('../export/excel/exportExcel');
                const blob = await exportTablesToExcel(editorRef.current?.getHtml() ?? '', options);

                if (!blob) {
                    notifications.show({ title: 'Nothing to export', message: 'This document has no tables.', color: 'yellow' });
                    return null;
                }

                const file = { blob, fileName: exportFileName(documentName, 'xlsx', 'tables') };
                if (download) saveAs(blob, file.fileName);
                onExported?.(file);

                return file;
            } catch (error) {
                notifications.show({ title: 'Excel export failed', message: message(error), color: 'red' });
                return null;
            } finally {
                setBusy(null);
            }
        },
        [documentName, onExported]
    );

    const importExcel = useCallback(async (file: File, options?: ExcelImportOptions) => {
        setBusy('excelIn');
        try {
            const { importExcel: readExcel } = await import('../export/excel/importExcel');
            const sheets = await readExcel(file, options);
            if (!sheets.length) throw new Error('This workbook has no cells with content.');

            const editor = editorRef.current?.getEditor();
            if (!editor) throw new Error('The editor is not ready yet.');

            // A paragraph after each table, so there is somewhere to type below it.
            const model = createModelFromHtml(sheets.map((sheet) => `${sheet.html}<div><br></div>`).join(''));

            editor.focus();
            editor.formatContentModel((target, context) => !!mergeModel(target, model, context, { mergeFormat: 'none' }), {
                apiName: 'importExcel',
            });

            const cut = sheets.filter((sheet) => sheet.truncated).map((sheet) => sheet.name);
            notifications.show(
                cut.length
                    ? { title: 'Imported in part', message: `Too large to bring in whole: ${cut.join(', ')}.`, color: 'yellow' }
                    : { title: 'Spreadsheet imported', message: `${sheets.length} sheet${sheets.length == 1 ? '' : 's'} added as tables.`, color: 'green' }
            );
        } catch (error) {
            notifications.show({ title: 'Excel import failed', message: message(error), color: 'red' });
        } finally {
            setBusy(null);
        }
    }, []);

    useImperativeHandle(ref, () => {
        const editor = () => {
            if (!editorRef.current) throw new Error('The editor is not mounted.');
            return editorRef.current;
        };

        return {
            getHtml: () => editor().getHtml(),
            hasPendingChange: () => editor().hasPendingChange(),
            setHtml: (html) => editor().setHtml(html),
            focus: () => editor().focus(),
            getEditor: () => editorRef.current?.getEditor() ?? null,
            getPageSetup: () => editor().getPageSetup(),
            getPageDesign: () => editor().getPageDesign(),
            setPageDesign: (patch) => editor().setPageDesign(patch),
            getHeaderFooter: () => editor().getHeaderFooter(),
            setHeaderFooter: (next) => editor().setHeaderFooter(next),
            getFloatingObjects: () => editor().getFloatingObjects(),
            setFloatingObjects: (next) => editor().setFloatingObjects(next),
            getPageLayout: () => editor().getPageLayout(),
            getCaretPage: () => editor().getCaretPage(),
            waitForLayout: () => editor().waitForLayout(),
            relayout: () => editor().relayout(),
            getPdfDocument: (options) => editor().getPdfDocument(options),
            getExportArtifact: (options) => editor().getExportArtifact(options),
            exportWord: (options) => editor().exportWord(options),
            importWord: (file, mode) => editor().importWord(file, mode),
            getDocument: () => ({
                html: editor().getHtml(),
                pageSetup: editor().getPageSetup(),
                headerFooter: editor().getHeaderFooter(),
                pageDesign: editor().getPageDesign(),
                floatingObjects: editor().getFloatingObjects(),
            }),
            exportPdf,
            exportExcel,
            importExcel,
        };
    }, [exportPdf, exportExcel, importExcel]);

    const items = useMemo<RibbonItem[]>(() => {
        const all: (RibbonItem & { feature: ReportEditorFeature })[] = [
            {
                feature: 'exportPdf',
                type: 'button',
                key: 'exportPdf',
                label: 'Export PDF',
                icon: <IconFileTypePdf size={ICON} />,
                showLabel: true,
                joinPrevious: true,
                isBusy: () => busy == 'pdf',
                busyLabel: 'PDF is being generated, please wait…',
                onClick: () => void exportPdf(),
            },
            {
                feature: 'importExcel',
                type: 'button',
                key: 'importExcel',
                label: 'Import Excel',
                icon: <IconTableImport size={ICON} />,
                showLabel: true,
                joinPrevious: true,
                lockedWhenReadOnly: true,
                isBusy: () => busy == 'excelIn',
                busyLabel: 'The spreadsheet is being read, please wait…',
                onClick: () => excelInputRef.current?.click(),
            },
            {
                feature: 'exportExcel',
                type: 'button',
                key: 'exportExcel',
                label: 'Export Excel',
                icon: <IconTableExport size={ICON} />,
                showLabel: true,
                joinPrevious: true,
                isBusy: () => busy == 'excelOut',
                busyLabel: 'The workbook is being built, please wait…',
                onClick: () => void exportExcel(),
            },
        ];

        return [...all.filter((item) => !hiddenFeatures.includes(item.feature)), ...extraTrailingItems];
    }, [busy, exportPdf, exportExcel, hiddenFeatures, extraTrailingItems]);

    const { variablesSource } = rest;
    const hiddenKeys = useMemo(
        () => [
            ...hiddenRibbonKeys,
            ...hiddenFeatures.filter((feature) => feature == 'importWord' || feature == 'exportWord'),
            // Without variables their controls would open on nothing.
            ...(variablesSource ? [] : VARIABLE_CONTROLS),
        ],
        [hiddenRibbonKeys, hiddenFeatures, variablesSource]
    );

    return (
        <>
            <input
                ref={excelInputRef}
                type="file"
                accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                hidden
                onChange={(event) => {
                    const file = event.target.files?.[0];
                    event.target.value = '';
                    if (file) void importExcel(file);
                }}
            />
            <AdvancedEditor
                {...rest}
                ref={editorRef}
                readOnly={readOnly}
                documentName={documentName}
                initialContent={initialDocument?.html}
                initialPageSetup={initialDocument?.pageSetup}
                initialHeaderFooter={initialDocument?.headerFooter}
                initialPageDesign={initialDocument?.pageDesign}
                initialFloatingObjects={initialDocument?.floatingObjects}
                extraTrailingItems={items}
                hiddenRibbonKeys={hiddenKeys}
                onWordExported={(blob, fileName) => {
                    onWordExported?.(blob, fileName);
                    onExported?.({ blob, fileName });
                }}
            />
        </>
    );
};
