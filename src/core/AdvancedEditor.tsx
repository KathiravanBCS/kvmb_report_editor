import {
    forwardRef,
    useCallback,
    useEffect,
    useImperativeHandle,
    useMemo,
    useRef,
    useState,
} from 'react';
import type { ReactNode } from 'react';
import { Editor, createModelFromHtml, exportContent } from 'roosterjs-content-model-core';
import {
    applySegmentFormat,
    getFormatState,
    insertImage,
    insertLink,
    insertTable,
    setAlignment,
    setImageAltText,
} from 'roosterjs-content-model-api';
import {
    createContentModelDocument,
    createImage,
    createParagraph,
    deleteSelection,
    mergeModel,
} from 'roosterjs-content-model-dom';
import {
    AnnouncePlugin,
    AutoFormatPlugin,
    EditPlugin,
    FindReplacePlugin,
    HiddenPropertyPlugin,
    HyperlinkPlugin,
    ImageEditPlugin,
    MarkdownPlugin,
    PastePlugin,
    ShortcutBold,
    ShortcutBullet,
    ShortcutClearFormat,
    ShortcutDecreaseFont,
    ShortcutIncreaseFont,
    ShortcutIndentList,
    ShortcutItalic,
    ShortcutNumbering,
    ShortcutOutdentList,
    ShortcutPlugin,
    ShortcutRedo,
    ShortcutRedoAlt,
    ShortcutRedoMacOS,
    ShortcutUndo,
    ShortcutUndo2,
    TableEditPlugin,
    TouchPlugin,
    WatermarkPlugin,
    createFindReplaceContext,
    find,
    moveHighlight,
    replace,
} from 'roosterjs-content-model-plugins';
import type {
    BorderOperations,
    ContentModelDocument,
    ContentModelFormatState,
    ContentModelSegmentFormat,
    DomToModelOption,
    EditorPlugin,
    IEditor,
    ModelToDomOption,
} from 'roosterjs-content-model-types';
import type { ShortcutCommand } from 'roosterjs-content-model-plugins';

import { Modal, Radio, Group, Button, Text, Stack, FileInput, ActionIcon } from '@mantine/core';
import { IconX } from '@tabler/icons-react';
import { modals } from '@mantine/modals';
import { notifications } from '@mantine/notifications';

import type { Variable } from '../features/variables/variables';

import { exportWord as buildWordFile } from '../export/document/exportWord';
import type { GenerateDocx } from '../export/word/types';
import { prepareExport } from '../features/materialize/exportPages';
import { buildCompleteHtml } from '../export/document/exportCompleteHtml';
import { buildPagedPdfDocument } from '../export/document/exportPdf';
import type { PdfDocument } from '../export/document/exportPdf';

import '../styles/report-editor.css';
import { Ribbon } from '../components/ribbon/Ribbon';
import { ContextMenu } from '../components/context-menu/ContextMenu';
import type { ContextMenuState } from '../components/context-menu/ContextMenu';
import { MapVariableDialog } from '../components/variables/MapVariableDialog';
import type { MapVariableMatch, MapVariableStep } from '../components/variables/MapVariableDialog';
import { VariablesPanelView } from '../components/variables/VariablesPanel';
import { ARRAY_IN_TABLE_ONLY, variableBlockReason } from '../features/variables/variablePlacement';
import type { VariablesSource } from '../components/variables/VariablesPanel';
import { PageChromeLayer, PageFrameLayer } from '../components/canvas/PageLayers';
import { RunningEditor } from '../components/canvas/RunningEditor';
import {
    BLANK_RUNNING,
    EMPTY_HEADER_FOOTER,
    PAGE_NUMBER_FORMATS,
    THREE_COLUMN_RUNNING,
    hasRunningContent,
    mapRunning,
    runningEditLabel,
    runningHtmlAt,
    runningRuleAt,
    setRunningAt,
} from '../features/header-footer/headerFooter';
import type {
    HeaderFooterState,
    PageNumberFormat,
    RunningRule,
    RunningSlot,
} from '../features/header-footer/headerFooter';
import {
    DEFAULT_PAGE_DESIGN,
    clonePageDesign,
    resolvePageWatermarks,
    watermarkImageUrls,
} from '../features/page-design/pageDesign';
import type { PageDesign } from '../features/page-design/pageDesign';
import { detectPlacement, placePageNumber } from '../features/page-numbers/pageNumberPlacement';
import type { NumberPlacement } from '../features/page-numbers/pageNumberPlacement';
import { isDefaultNumbering, withoutPageFields } from '../features/page-numbers/pageNumbering';
import type { PageNumbering } from '../features/page-numbers/pageNumbering';
import { StatusBar } from '../components/footer/StatusBar';
import {
    KEEP_DOM_TO_MODEL_OPTIONS,
    KEEP_MODEL_TO_DOM_OPTIONS,
} from '../features/pagination/keepFormat';
import { hardBreakHtml, stripPaginationArtifacts } from '../features/pagination/PaginationEngine';
import type { Page } from '../features/pagination/pageModel';
import { serializeDocument } from '../export/document';
import { addVariableWrapHints, stripVariableWrapHints } from '../features/variables/variableWrap';
import type { DocumentExportArtifact, DocumentExportOptions } from '../export/document';
import { COLUMN_DOM_TO_MODEL_OPTIONS, COLUMN_MODEL_TO_DOM_OPTIONS } from '../features/page-layout/columnFormat';
import { CAPS_DOM_TO_MODEL_OPTIONS, CAPS_MODEL_TO_DOM_OPTIONS } from '../features/formatting/capsFormat';
import { FAKE_ENTITY_MODEL_TO_DOM_OPTIONS } from '../features/content-model/fakeEntity';
import { TABLE_REUSE_MODEL_TO_DOM_OPTIONS } from '../features/tables/tableReuse';
import { PAGINATION_DOM_TO_MODEL_OPTIONS } from '../features/pagination/spacers';
import {
    UNDERLINE_DOM_TO_MODEL_OPTIONS,
    UNDERLINE_MODEL_TO_DOM_OPTIONS,
    applyUnderlineColor as setUnderlineColor,
    applyUnderlineStyle as setUnderlineStyle,
    readUnderlineAtSelection,
    removeUnderline as removeUnderlineFormat,
    toggleUnderlineLastStyle,
} from '../features/formatting/underlineFormat';
import type { UnderlineStyleKey } from '../features/formatting/underlineFormat';
import { PaginationPastePlugin, PaginationSelectionPlugin } from '../features/pagination/plugins';
import { PageBreakKeyPlugin } from '../features/pagination/breakKeys';
import {
    DEFAULT_PAGE_SETUP,
    getDocumentHeightPx,
    getPageAt,
    getPageMetrics,
    getPageTop,
} from '../features/pagination/pageGeometry';
import type { MeasurementUnit, PageSetup, RunningReserve } from '../features/pagination/pageGeometry';
import { usePagination } from '../features/pagination/usePagination';
import { SPACER_ATTR } from '../features/pagination/spacers';
import { describePages } from '../features/pagination/pageModel';
import {
    getContextMenuItems,
    getMiniToolbarItems,
    getRibbonItems,
    getRibbonQuickItems,
    getRibbonTrailingItems,
    withoutRibbonKeys,
} from '../components/ribbon/controls';
import {
    FindReplacePanel,
    HtmlSourceDialog,
    InsertLinkDialog,
    InsertTableDialog,
    ListStartNumberDialog,
    NotePromptDialog,
    PageBordersDialog,
    TableBordersDialog,
    PageSetupDialog,
    ShortcutsDialog,
    TableOfContentsDialog,
    TextPromptDialog,
    WatermarkDialog,
} from '../components/dialogs/dialogs';
import {
    DEFAULT_TOC_TITLE,
    assignTargetIds,
    buildTocPlaceholderHtml,
    discoverHeadings,
    fillToc,
    findToc,
    readTocStyle,
    readTocTitle,
    refreshTocPages,
    removeTocFromModel,
    tocPageBreakHtml,
} from '../features/toc/model';
import type { TocPlacement } from '../features/toc/model';
import { FloatingObjectLayer } from '../components/floating/FloatingObjectLayer';
import { PageNumberDialog } from '../components/dialogs/PageNumberDialog';
import { RunningPagesDialog } from '../components/dialogs/RunningPagesDialog';
import type { RunningCopy } from '../components/dialogs/RunningPagesDialog';
import {
    createFloatingPicture,
    createFloatingTextBox,
    isFloatingPicture,
    newFloatingId,
    nextZIndex,
    objectsIn,
    patchObject,
    pictureSource,
    removeObject,
    toRectPx,
    withFloatingReach,
} from '../features/floating/model';
import type { FloatingObject } from '../features/floating/model';
import { CommentMargin } from '../components/references/CommentMargin';
import { useReferences } from '../features/references/useReferences';
import type { Footnote } from '../features/references/model';
import {
    MULTILEVEL_DOM_TO_MODEL_OPTIONS,
    MULTILEVEL_MODEL_TO_DOM_OPTIONS,
    OutlineHeadingPlugin,
} from '../features/numbering/multilevelNumbering';
import {
    TABLE_TITLE_DOM_TO_MODEL_OPTIONS,
    TABLE_TITLE_MODEL_TO_DOM_OPTIONS,
    readTableTitle,
    setTableTitle,
} from '../features/tables/tableTitleFormat';
import { applyTableBorders } from '../features/tables/tableBorders';
import { ListMarkerClickPlugin } from '../features/numbering/markerClick';
import {
    BodyPictureDragPlugin,
    pictureWrapOf,
    selectedPicture,
    setBodyPictureWrap,
} from '../features/floating/bodyPicture';
import { readListStart, setListStart, toggleNumberedList } from '../features/numbering/listContinuation';
import type { ListStartInfo } from '../features/numbering/listContinuation';
import {
    countListsAtLevel,
    getListLevelScheme,
    getListLevelStyle,
    getListLevelTextStyle,
    getSelectedListLevel,
    resetListLevelStyle,
    setListLevelStyle,
} from '../features/numbering/listLevelStyle';
import type { ListLevelStyle } from '../features/numbering/listLevelStyle';
import type { OutlineScheme } from '../features/numbering/multilevelNumbering';
import { wordSelectionStyle } from '../features/selection/selectionPreview';
import { ListMarkerStylist } from '../components/numbering/ListMarkerStylist';
import {
    adoptSelectionFormat,
    alsoFormatVariables,
    keepSpaceAfterVariable,
    steppedFontSize,
    toggleWithVariables,
} from '../features/variables/variableFormat';
import {
    NO_VARIABLE_COUNTS,
    addCounts,
    countVariablesInBody,
    countVariablesInParts,
} from '../features/variables/variableCounts';
import { exportFileName } from '../export/document/exportFileName';
import { FitPastePlugin } from '../features/clipboard/fitPastedContent';
import { WordPastePlugin } from '../features/clipboard/wordPaste';
import { PasteOptionsPlugin } from '../features/clipboard/pasteOptions';
import type { PasteOptionsState } from '../features/clipboard/pasteOptions';
import { PasteOptionsButton } from '../components/clipboard/PasteOptionsButton';
import { WordGeometryPlugin } from '../features/clipboard/wordBlockGeometry';
import type { WordPageSetup } from '../features/clipboard/wordPageSetup';
import { EditorStateNotifier, OpenLinkPlugin, readSegmentFormat } from './editor.plugins';
import { UndoHistoryPlugin, asUndoStep, redoStep, undoStep } from '../features/history/undoHistory';
import { dialogShortcutCommands, findDialogShortcut, runDialogShortcut } from '../features/keyboard/dialogShortcuts';
import type { DialogShortcut } from '../features/keyboard/dialogShortcuts';
import { WordShortcutPlugin, findWordShortcut, isChromeOnlyKey } from '../features/keyboard/wordShortcuts';
import type { WordShortcutAction } from '../features/keyboard/wordShortcuts';
import { runWordShortcut } from '../features/keyboard/wordShortcutActions';
import {
    TABLE_CONTROL_ANCHOR_SELECTOR,
    createTableControlDecorator,
    ensureTableControlAnchor,
} from '../features/tables/tableControls';
import type {
    EditorBundle,
    RibbonContext,
    RibbonItem,
    HtmlExportKind,
    RibbonTabId,
    TableBorderState,
} from './editor.types';
import { RIBBON_TABS } from './editor.types';

export interface PdfDocumentOptions {
    css?: string[];
    title?: string;
}

export interface ExportWordOptions {
    silent?: boolean;
}

export interface ExportedWord {
    blob: Blob;
    fileName: string;
}

export interface AdvancedEditorHandle {
    getHtml(): string;
    /** True from an edit until onChange has reported it: onChange is debounced, so a host asking "is there anything unsaved?" must ask this too. */
    hasPendingChange(): boolean;
    setHtml(html: string): void;
    focus(): void;
    getEditor(): IEditor | null;
    getPageSetup(): PageSetup;
    getPageDesign(): PageDesign;
    setPageDesign(patch: Partial<PageDesign>): void;
    getHeaderFooter(): HeaderFooterState;
    setHeaderFooter(next: HeaderFooterState): void;
    getFloatingObjects(): FloatingObject[];
    setFloatingObjects(next: FloatingObject[]): void;
    getPageLayout(): { pageCount: number; pages: string[] };
    /** The page the caret is on, counting from 1; 0 with no caret in the document. */
    getCaretPage(): number;
    /** Resolves once pagination has stopped changing the page count. */
    waitForLayout(): Promise<void>;
    /** Paginates afresh, for a host that changed how the content looks (e.g. hid part of it). */
    relayout(): void;
    getPdfDocument(options?: PdfDocumentOptions): Promise<PdfDocument | null>;
    /**
     * Generates and downloads the .docx, exactly as the ribbon's Export Word does. With
     * `{ silent: true }` it skips the prompt, the download and the ribbon's busy spinner, and resolves
     * with the file instead (null if it could not be built). It also skips `onBeforeExportWord`, so a
     * silent caller must have run whatever checks that callback holds before it asks.
     */
    exportWord(options?: ExportWordOptions): Promise<ExportedWord | null>;
    /** Imports a .docx: replaces the whole document, or inserts its content at the caret. */
    importWord(file: File, mode?: 'replace' | 'insert'): Promise<void>;
    getExportArtifact(options?: Partial<DocumentExportOptions>): DocumentExportArtifact;
}

export interface AdvancedEditorProps {
    initialContent?: string;
    onChange?(html: string): void;
    orientation?: 'portrait' | 'landscape';
    initialPageSetup?: PageSetup;
    onPageSetupChange?(setup: PageSetup): void;
    initialHeaderFooter?: HeaderFooterState;
    onHeaderFooterChange?(next: HeaderFooterState): void;
    initialFloatingObjects?: FloatingObject[];
    onFloatingObjectsChange?(next: FloatingObject[]): void;
    initialPageDesign?: PageDesign;
    onPageDesignChange?(next: PageDesign): void;
    onFullscreenChange?(isFullscreen: boolean): void;
    onBeforeExportWord?(): boolean | Promise<boolean>;
    /** Builds the .docx somewhere else, such as on a server. Defaults to the built-in in-browser converter. */
    generateDocx?: GenerateDocx;
    /** Called with the generated .docx once it has been exported. */
    onWordExported?(file: Blob, fileName: string): void;
    documentName?: string;
    author?: { email: string; name: string };
    placeholder?: string;
    /** False hides "Replace the whole content" from Import Word, leaving insert at the cursor. */
    allowImportReplace?: boolean;
    /** False leaves the Word file's headers and footers out of Import Word, and says so. */
    importHeaderFooter?: boolean;
    /** False leaves the Word file's comments out of Import Word, and says so. */
    importComments?: boolean;
    extraTrailingItems?: RibbonItem[];
    headerStatus?: ReactNode;
    hiddenRibbonKeys?: readonly string[];
    hiddenRibbonTabs?: readonly RibbonTabId[];
    sidePanel?: ReactNode;
    /**
     * True opens the Variables panel on arrival; false keeps it closed and ignores (and never
     * writes) the open state remembered for the session. Unset follows the remembered state.
     */
    defaultVariablesPanelOpen?: boolean;
    /** Scopes the Variables panel to the host's own list (and an action beside its close button). */
    variablesSource?: VariablesSource;
    initialZoom?: number;
    extensions?: EditorExtensions;
    /**
     * True closes a header or footer open for editing and keeps one from opening or changing. The
     * body's contenteditable stays the host's to set (e.g. with a plugin); closing never turns it on.
     */
    readOnly?: boolean;
}

export interface EditorExtensions {
    plugins?: EditorPlugin[];
    domToModel?: DomToModelOption;
    modelToDom?: ModelToDomOption;
}

const NO_EXTRA_TRAILING_ITEMS: RibbonItem[] = [];
const NO_VARIABLES: Variable[] = [];

// Stable identity, so a host that hides nothing does not rebuild the ribbon's filter on every
// render.
const NO_HIDDEN_RIBBON_KEYS: readonly string[] = [];
const NO_HIDDEN_RIBBON_TABS: readonly RibbonTabId[] = [];

// Breathing room around a find match before the canvas is scrolled to it, in px.
const MATCH_SCROLL_MARGIN = 40;

const NO_RUNNING_RESERVE: RunningReserve = { header: 0, footer: 0 };

// A second editor on the page (the preview) also listens on window; the first to claim a key press runs it.
const handledKeyEvents = new WeakSet<KeyboardEvent>();

const DEFAULT_SEGMENT_FORMAT: ContentModelSegmentFormat = {
    fontFamily: 'Calibri, Arial, Helvetica, sans-serif',
    fontSize: '11pt',
    textColor: '#000000',
};

// RoosterJS's own Ctrl+U only ever toggled the boolean underline.
const withVariables = (command: ShortcutCommand, wrap: (editor: IEditor, run: () => void) => void): ShortcutCommand => ({
    ...command,
    onClick: (editor) => wrap(editor, () => command.onClick(editor)),
});

const EDITOR_SHORTCUTS: ShortcutCommand[] = [
    withVariables(ShortcutBold, (editor, run) =>
        toggleWithVariables(editor, 'boldVariable', run, 'fontWeight', (state) => !!state.isBold)
    ),
    withVariables(ShortcutItalic, (editor, run) =>
        toggleWithVariables(editor, 'italicVariable', run, 'italic', (state) => !!state.isItalic)
    ),
    { shortcutKey: { modifierKey: 'ctrl', shiftKey: false, which: 85 }, onClick: toggleUnderlineLastStyle },
    ShortcutClearFormat,
    { ...ShortcutUndo, onClick: undoStep },
    { ...ShortcutUndo2, onClick: undoStep },
    { ...ShortcutRedo, onClick: redoStep },
    { ...ShortcutRedoAlt, onClick: redoStep },
    { ...ShortcutRedoMacOS, onClick: redoStep },
    ShortcutBullet,
    { ...ShortcutNumbering, onClick: toggleNumberedList },
    withVariables(ShortcutIncreaseFont, (editor, run) =>
        alsoFormatVariables(editor, 'increaseFontSizeVariable', run, (current) => {
            const next = steppedFontSize(current.fontSize, 'increase');
            return next ? { fontSize: next } : null;
        })
    ),
    withVariables(ShortcutDecreaseFont, (editor, run) =>
        alsoFormatVariables(editor, 'decreaseFontSizeVariable', run, (current) => {
            const next = steppedFontSize(current.fontSize, 'decrease');
            return next ? { fontSize: next } : null;
        })
    ),
    ShortcutIndentList,
    ShortcutOutdentList,
];

// Categories hold arrays, so handlers are concatenated rather than replaced — an extension touching
// `block` would otherwise drop the Word keep-rules parser.
const mergeHandlers = <T extends object>(base: T, extra?: object): T => {
    if (!extra) return base;

    const merged: Record<string, unknown> = { ...(base as Record<string, unknown>) };

    for (const [key, value] of Object.entries(extra as Record<string, unknown>)) {
        const existing = merged[key];

        merged[key] =
            isHandlerMap(existing) && isHandlerMap(value)
                ? mergeHandlerMap(existing, value)
                : value;
    }

    return merged as T;
};

const isHandlerMap = (value: unknown): value is Record<string, unknown> =>
    !!value && typeof value == 'object' && !Array.isArray(value);

const mergeHandlerMap = (base: Record<string, unknown>, extra: Record<string, unknown>) => {
    const merged: Record<string, unknown> = { ...base };

    for (const [category, handlers] of Object.entries(extra)) {
        const existing = merged[category];

        merged[category] =
            Array.isArray(existing) && Array.isArray(handlers)
                ? [...existing, ...handlers]
                : handlers;
    }

    return merged;
};

// Must use these options on every model parse to preserve Word formatting (keep rules, page
// breaks), keep pagination spacers out of the content model — a parse that misses the spacer
// override lands layout artifacts in the document as real blocks.
const DOM_TO_MODEL_OPTIONS = mergeHandlers(
    { ...KEEP_DOM_TO_MODEL_OPTIONS, ...PAGINATION_DOM_TO_MODEL_OPTIONS },
    mergeHandlers(
        mergeHandlers(UNDERLINE_DOM_TO_MODEL_OPTIONS, TABLE_TITLE_DOM_TO_MODEL_OPTIONS),
        mergeHandlers(
            mergeHandlers(COLUMN_DOM_TO_MODEL_OPTIONS, CAPS_DOM_TO_MODEL_OPTIONS),
            MULTILEVEL_DOM_TO_MODEL_OPTIONS
        )
    )
);

// Merged rather than spread: both the multilevel options and the keep rules hold
// `additionalFormatAppliers`, and a spread would drop the numbering's markers wholesale rather than
// concatenating the two category maps.
const MODEL_TO_DOM_OPTIONS = mergeHandlers(
    mergeHandlers(
        mergeHandlers(MULTILEVEL_MODEL_TO_DOM_OPTIONS, KEEP_MODEL_TO_DOM_OPTIONS),
        mergeHandlers(
            mergeHandlers(UNDERLINE_MODEL_TO_DOM_OPTIONS, TABLE_TITLE_MODEL_TO_DOM_OPTIONS),
            mergeHandlers(COLUMN_MODEL_TO_DOM_OPTIONS, CAPS_MODEL_TO_DOM_OPTIONS)
        )
    ),
    mergeHandlers(FAKE_ENTITY_MODEL_TO_DOM_OPTIONS, TABLE_REUSE_MODEL_TO_DOM_OPTIONS)
);

// Switching straight from one running region to another remounts the editor on a new key: the old
// one is disposed and the new one published in the same batch, so a bundle in hand can already name
// a disposed editor.
const liveEditor = (target: EditorBundle | null | undefined): IEditor | null =>
    target && !target.editor.isDisposed() ? target.editor : null;

/** The measured value once it has not changed for a short while, after the page count settles. */
const settledSectionRanges = async <T,>(waitForCount: () => Promise<void>, measure: () => T): Promise<T> => {
    await waitForCount();

    let last = JSON.stringify(measure());
    let since = performance.now();

    for (let frame = 0; frame < 240; frame++) {
        await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));

        const now = JSON.stringify(measure());

        if (now != last) {
            last = now;
            since = performance.now();
        } else if (performance.now() - since >= 400) {
            break;
        }
    }

    return measure();
};

const modelFromHtml = (html: string) =>
    createModelFromHtml(addVariableWrapHints(html), DOM_TO_MODEL_OPTIONS, undefined, DEFAULT_SEGMENT_FORMAT);

// The document's HTML as the host stores it: no pagination spacers, no view-only wrap hints.
const exportBodyHtml = (editor: IEditor, modelToDom: ModelToDomOption | undefined) =>
    stripVariableWrapHints(stripPaginationArtifacts(exportContent(editor, 'HTML', modelToDom)));

const DEFAULT_TABLE_BORDER: TableBorderState = {
    color: '#ABABAB',
    width: '1pt',
    style: 'solid',
};

const VARIABLES_PANEL_KEY = 'kvmb.advancedEditor.variablesPanel';
const UNIT_KEY = 'kvmb.advancedEditor.unit';
const PRINT_LAYOUT_KEY = 'kvmb.advancedEditor.printLayout';

// Estimate before band is measured; corrected in pagination pass loop.
const ESTIMATED_FOOTNOTE_PX = 18;

const readVariablesPanelState = (defaultOpen: boolean | undefined) => {
    if (defaultOpen !== undefined) return defaultOpen;

    try {
        return sessionStorage.getItem(VARIABLES_PANEL_KEY) == 'open';
    } catch {
        return false;
    }
};

// The unit is the user's preference, so it lives in localStorage: every editor (Template Master,
// Sections, Reports, previews) and every later visit shows the one they last chose.
const readUnit = (): MeasurementUnit => {
    try {
        return localStorage.getItem(UNIT_KEY) == 'in' ? 'in' : 'cm';
    } catch {
        return 'cm';
    }
};

/** Tells the other editors in this tab the unit changed; other tabs hear localStorage's own `storage` event. */
const UNIT_CHANGE_EVENT = 'kvmb:advanced-editor-unit';

const readPrintLayout = () => {
    try {
        return sessionStorage.getItem(PRINT_LAYOUT_KEY) != 'off';
    } catch {
        return true;
    }
};

const CANVAS_PADDING = 24;
const COMMENTS_MARGIN_PX = 274;

const escapeHtml = (value: string) =>
    value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// The tag the report pipeline recognises and fills in. No remove icon: a variable is deleted like text.
// Nothing follows the span: a padding space would sit in the paragraph as a real gap after the value.
const variableTagHtml = (variable: Variable) =>
    `<span class="variable-tag" contenteditable="false" data-variable="${variable.variable_id}">` +
    `{{${escapeHtml(variable.variable_name)}}}` +
    `</span>`;

const VARIABLE_TAG_CLASS = 'variable-tag';

// Whole words, either case: a cover page shouts ACME TRADING LLC where the
// body writes Acme Trading LLC, and they are the same company — mapping one
// should offer the other.
const MATCH_CASE = false;
const WHOLE_WORD = true;

// RoosterJS's own whole-word test only knows ASCII punctuation, so a word set against a curly quote
// or a dash — (‘KVMB/Firm’) — is never found. The edges are judged here, on any letter or digit.
const WORD_CHARACTER = /[\p{L}\p{N}_]/u;

const touchesWord = (editor: IEditor, range: Range): boolean => {
    const block = editor.getDOMHelper().findClosestBlockElement(range.startContainer);
    if (!block) return false;

    const before = range.cloneRange();
    before.selectNodeContents(block);
    before.setEnd(range.startContainer, range.startOffset);

    const after = range.cloneRange();
    after.selectNodeContents(block);
    after.setStart(range.endContainer, range.endOffset);

    return (
        WORD_CHARACTER.test(before.toString().slice(-1)) || WORD_CHARACTER.test(after.toString().charAt(0))
    );
};

// A variable already placed shows its {{name}} as text; that is not a place to map again.
const findWordRanges = (editor: IEditor, text: string) =>
    text.trim()
        ? editor
              .getDOMHelper()
              .getRangesByText(text, MATCH_CASE, !WHOLE_WORD)
              .filter((range) => !WHOLE_WORD || !touchesWord(editor, range))
              .filter(
                  (range) =>
                      !editor
                          .getDOMHelper()
                          .findClosestElementAncestor(range.commonAncestorContainer, `.${VARIABLE_TAG_CLASS}`)
              )
        : [];

// Stepping to a match marks it in the document behind the dialog.
const MATCH_HIGHLIGHT_NAME = 'kvmb-ae-mapmatch';

type HighlightRegistry = {
    set(name: string, highlight: object): void;
    delete(name: string): void;
};

const highlightRegistry = () =>
    (CSS as unknown as { highlights?: HighlightRegistry }).highlights ?? null;

const paintMatchHighlight = (range: Range | null) => {
    const registry = highlightRegistry();
    const HighlightCtor = (globalThis as unknown as { Highlight?: new (...ranges: Range[]) => object })
        .Highlight;

    if (!registry || !HighlightCtor) return;

    if (range) registry.set(MATCH_HIGHLIGHT_NAME, new HighlightCtor(range));
    else registry.delete(MATCH_HIGHLIGHT_NAME);
};

/** Every place the text was found, with the page it sits on. */
const describeMatches = (
    editor: IEditor,
    text: string,
    pageOf: (element: HTMLElement | null) => number
): MapVariableMatch[] => {
    const helper = editor.getDOMHelper();

    return findWordRanges(editor, text).map((range) => ({
        page: pageOf(helper.findClosestBlockElement(range.startContainer)),
    }));
};

/**
 * Replaces the current selection with the variable's tag. `grouped` leaves the undo step to the
 * caller, for a run of replacements that should undo together.
 */
const insertVariableAt = (editor: IEditor, variable: Variable, grouped = false) => {
    editor.focus();
    editor.formatContentModel(
        (model, context) => {
            if (grouped) context.skipUndoSnapshot = true;

            const source = modelFromHtml(variableTagHtml(variable));

            adoptSelectionFormat(model as ContentModelDocument, source);

            const restoreSpace = keepSpaceAfterVariable(model);
            const merged = !!mergeModel(model, source, context, { mergeFormat: 'none' });

            restoreSpace();

            return merged;
        },
        { apiName: 'insertVariable' }
    );
};

type DialogName =
    | 'link'
    | 'table'
    | 'imageUrl'
    | 'altText'
    | 'startNumber'
    | 'listMarkerStyle'
    | 'tableTitle'
    | 'footnote'
    | 'comment'
    | 'find'
    | 'html'
    | 'shortcuts'
    | 'pageSetup'
    | 'watermark'
    | 'runningPages'
    | 'pageNumbers'
    | 'pageBorders'
    | 'tableBorders'
    | 'tableOfContents'
    | 'mapVariable';

// Dialogs that change the page; a read-only editor closes them.
const LAYOUT_DIALOGS: DialogName[] = ['pageSetup', 'watermark', 'runningPages', 'pageNumbers', 'pageBorders'];

const AdvancedEditor = forwardRef<AdvancedEditorHandle, AdvancedEditorProps>(function AdvancedEditor(
    {
        initialContent = '',
        onChange,
        orientation = 'portrait',
        initialPageSetup,
        onPageSetupChange,
        initialHeaderFooter,
        onHeaderFooterChange,
        initialFloatingObjects,
        onFloatingObjectsChange,
        initialPageDesign,
        onPageDesignChange,
        onFullscreenChange,
        onBeforeExportWord,
        generateDocx,
        onWordExported,
        documentName,
        author,
        placeholder = 'Type content here …',
        extraTrailingItems = NO_EXTRA_TRAILING_ITEMS,
        allowImportReplace = true,
        importHeaderFooter = true,
        importComments = true,
        headerStatus,
        hiddenRibbonKeys = NO_HIDDEN_RIBBON_KEYS,
        hiddenRibbonTabs = NO_HIDDEN_RIBBON_TABS,
        sidePanel,
        defaultVariablesPanelOpen,
        variablesSource,
        initialZoom = 1,
        extensions,
        readOnly = false,
    },
    ref
) {
    const initialContentRef = useRef(initialContent);
    const extensionsRef = useRef(extensions);
    const readOnlyRef = useRef(readOnly);
    const dialogShortcutRef = useRef<(action: DialogShortcut) => void>(() => {});
    const wordShortcutRef = useRef<(action: WordShortcutAction | 'pageBreak') => void>(() => {});
    const domToModelRef = useRef(DOM_TO_MODEL_OPTIONS);
    const modelToDomRef = useRef(MODEL_TO_DOM_OPTIONS);
    const changePendingRef = useRef(false);
    const placeholderRef = useRef(placeholder);
    const onChangeRef = useRef(onChange);
    const onPageSetupChangeRef = useRef(onPageSetupChange);
    const onHeaderFooterChangeRef = useRef(onHeaderFooterChange);
    const onFloatingObjectsChangeRef = useRef(onFloatingObjectsChange);
    const onPageDesignChangeRef = useRef(onPageDesignChange);
    const onFullscreenChangeRef = useRef(onFullscreenChange);
    const onBeforeExportWordRef = useRef(onBeforeExportWord);
    const generateDocxRef = useRef(generateDocx);
    const exportWordInFlightRef = useRef(false);
    const onWordExportedRef = useRef(onWordExported);
    const documentNameRef = useRef(documentName);

    const contentDivRef = useRef<HTMLDivElement | null>(null);
    const importFileRef = useRef<HTMLInputElement | null>(null);
    const canvasRef = useRef<HTMLDivElement | null>(null);
    const docRef = useRef<HTMLDivElement | null>(null);
    const invalidateLayoutRef = useRef<() => void>(() => {});
    const invalidateSoonRef = useRef<() => void>(() => {});
    const pdfDocumentRef = useRef<(options?: PdfDocumentOptions) => Promise<PdfDocument | null>>(
        () => Promise.resolve(null)
    );
    const footnotesByPageRef = useRef<Footnote[][]>([]);

    const [bundle, setBundle] = useState<EditorBundle | null>(null);
    const [formatState, setFormatState] = useState<ContentModelFormatState>({});
    const [underlineState, setUnderlineState] = useState<{
        style: UnderlineStyleKey;
        color: string;
        active: boolean;
    }>({ style: 'single', color: '', active: false });
    const [findState, setFindState] = useState({ matchCount: 0, currentMatch: 0 });
    const [mappingText, setMappingText] = useState('');
    const [mappingMatches, setMappingMatches] = useState<MapVariableMatch[]>([]);
    const [hasTextSelection, setHasTextSelection] = useState(false);
    const [contextMenuState, setContextMenuState] = useState<ContextMenuState | null>(null);
    const [pasteOptions, setPasteOptions] = useState<PasteOptionsState | null>(null);
    const pasteOptionsPluginRef = useRef<PasteOptionsPlugin | null>(null);
    const getPasteOptionsAnchor = useCallback(
        () => pasteOptionsPluginRef.current?.getAnchor() ?? null,
        []
    );
    const [activeTab, setActiveTab] = useState<RibbonTabId>('main');
    const visibleTabs = useMemo(
        () =>
            hiddenRibbonTabs.length == 0
                ? RIBBON_TABS
                : RIBBON_TABS.filter((tab) => !hiddenRibbonTabs.includes(tab.id)),
        [hiddenRibbonTabs]
    );
    const [openDialog, setOpenDialog] = useState<DialogName | null>(null);
    const [listStart, setListStartInfo] = useState<ListStartInfo>({
        numbers: [1],
        preview: () => undefined,
        limit: () => 9999,
        format: (_, value) => String(value),
        parse: (_, text) => Number(text) || undefined,
    });
    const [tableBorder, setTableBorderState] = useState<TableBorderState>(DEFAULT_TABLE_BORDER);
    const [zoom, setZoomState] = useState(() => Math.min(3, Math.max(0.25, initialZoom)));
    const [isDarkMode, setIsDarkMode] = useState(false);
    const [isFullscreen, setIsFullscreen] = useState(false);
    const [isVariablesPanelOpen, setIsVariablesPanelOpen] = useState(() =>
        readVariablesPanelState(defaultVariablesPanelOpen)
    );
    const hasVariablesPanel = !hiddenRibbonKeys.includes('variablesPanel');
    const hiddenKeys = useMemo(() => new Set(hiddenRibbonKeys ?? []), [hiddenRibbonKeys]);
    const [copiedFormat, setCopiedFormat] = useState<ContentModelSegmentFormat | null>(null);
    const [isCommentsPanelOpen, setIsCommentsPanelOpen] = useState(true);
    const [activeCommentId, setActiveCommentId] = useState<string | null>(null);
    const [isFindReplacePanelOpen, setIsFindReplacePanelOpen] = useState(false);
    const [hasToc, setHasToc] = useState(false);
    const [htmlSource, setHtmlSource] = useState('');
    const [selectedText, setSelectedText] = useState('');
    const [isExportingWord, setIsExportingWord] = useState(false);
    const [isImportingWord, setIsImportingWord] = useState(false);
    const [importDialogOpen, setImportDialogOpen] = useState(false);
    const [importFile, setImportFile] = useState<File | null>(null);
    const [pickedImportMode, setImportMode] = useState<'insert' | 'replace'>('replace');
    const importMode = allowImportReplace ? pickedImportMode : 'insert';
    const [pageSetup, setPageSetup] = useState<PageSetup>(
        () =>
            initialPageSetup ?? {
                ...DEFAULT_PAGE_SETUP,
                orientation,
                margins: { ...DEFAULT_PAGE_SETUP.margins },
            }
    );
    const [unit, setUnitState] = useState<MeasurementUnit>(readUnit);
    const [showMarginGuides, setShowMarginGuides] = useState(false);
    const [currentPage, setCurrentPage] = useState(1);
    const [isPrintLayout, setIsPrintLayoutState] = useState(readPrintLayout);
    const [showPageBreaks, setShowPageBreaks] = useState(false); // hidden on every open; Paragraph > Show page breaks turns them on
    const [headerFooter, setHeaderFooter] = useState<HeaderFooterState>(
        () => initialHeaderFooter ?? EMPTY_HEADER_FOOTER
    );
    const [showVariableHighlight, setShowVariableHighlight] = useState(false);
    const [pageDesign, setPageDesign] = useState<PageDesign>(() =>
        clonePageDesign(initialPageDesign ?? DEFAULT_PAGE_DESIGN)
    );
    const [editingRunning, setEditingRunning] = useState<RunningSlot | null>(null);
    const [editingPage, setEditingPage] = useState(0);
    const [runningBundle, setRunningBundle] = useState<EditorBundle | null>(null);
    const [floatingObjects, setFloatingObjects] = useState<FloatingObject[]>(
        () => initialFloatingObjects ?? []
    );
    const [selectedFloatingId, setSelectedFloatingId] = useState<string | null>(null);
    const [editingFloatingId, setEditingFloatingId] = useState<string | null>(null);
    const [floatingBundle, setFloatingBundle] = useState<EditorBundle | null>(null);

    const activeBundle =
        editingFloatingId && floatingBundle
            ? floatingBundle
            : editingRunning && runningBundle
              ? runningBundle
              : bundle;

    useEffect(() => {
        onChangeRef.current = onChange;
        onPageSetupChangeRef.current = onPageSetupChange;
        onHeaderFooterChangeRef.current = onHeaderFooterChange;
        onFloatingObjectsChangeRef.current = onFloatingObjectsChange;
        onPageDesignChangeRef.current = onPageDesignChange;
        onFullscreenChangeRef.current = onFullscreenChange;
        onBeforeExportWordRef.current = onBeforeExportWord;
        generateDocxRef.current = generateDocx;
        onWordExportedRef.current = onWordExported;
        documentNameRef.current = documentName;
    }, [
        onChange,
        onPageSetupChange,
        onHeaderFooterChange,
        onFloatingObjectsChange,
        onPageDesignChange,
        onFullscreenChange,
        onBeforeExportWord,
        generateDocx,
        onWordExported,
        documentName,
    ]);

    const [runningReserve, setRunningReserve] = useState<RunningReserve>(NO_RUNNING_RESERVE);
    // The tallest header and footer painted on the sheets, and the one open for editing.
    const paintedRunningRef = useRef<RunningReserve>(NO_RUNNING_RESERVE);
    const liveRunningRef = useRef<{ slot: RunningSlot; height: number } | null>(null);

    const settleRunningReserve = useCallback(() => {
        const live = liveRunningRef.current;
        const tallest = (slot: RunningSlot) =>
            Math.max(paintedRunningRef.current[slot], live?.slot == slot ? live.height : 0);
        const header = tallest('header');
        const footer = tallest('footer');

        setRunningReserve((prev) =>
            Math.abs(prev.header - header) < 1 && Math.abs(prev.footer - footer) < 1
                ? prev
                : { header, footer }
        );
    }, []);

    const applyRunningHeights = useCallback(
        (next: Partial<RunningReserve>) => {
            paintedRunningRef.current = { ...paintedRunningRef.current, ...next };
            settleRunningReserve();
        },
        [settleRunningReserve]
    );

    const applyLiveRunningHeight = useCallback(
        (slot: RunningSlot, height: number) => {
            liveRunningRef.current = { slot, height };
            settleRunningReserve();
        },
        [settleRunningReserve]
    );

    useEffect(() => {
        if (editingRunning) return;

        liveRunningRef.current = null;
        settleRunningReserve();
    }, [editingRunning, settleRunningReserve]);

    const metrics = useMemo(() => {
        const text = getPageMetrics(pageSetup, runningReserve);
        const reach = withFloatingReach(floatingObjects, runningReserve, {
            pageHeight: text.pageHeightPx,
            headerDistance: text.headerDistancePx,
            footerDistance: text.footerDistancePx,
            marginTop: text.marginTopPx,
            marginBottom: text.marginBottomPx,
        });

        return reach == runningReserve ? text : getPageMetrics(pageSetup, reach);
    }, [floatingObjects, pageSetup, runningReserve]);

    const footnoteBandRef = useRef<Map<number, number>>(new Map());

    const measureFootnotes = useCallback(
        (assignment: Map<string, number>) => {
            const counts = new Map<number, number>();
            for (const page of assignment.values()) {
                counts.set(page, (counts.get(page) ?? 0) + 1);
            }

            const heights: number[] = [];
            for (const [page, count] of counts) {
                const measured = footnoteBandRef.current.get(page);
                heights[page] =
                    measured && measured > 0 ? measured : count * ESTIMATED_FOOTNOTE_PX;
            }

            for (let index = 0; index < heights.length; index++) {
                if (!heights[index]) heights[index] = 0;
            }

            return heights;
        },
        []
    );

    const pagination = usePagination(contentDivRef, metrics, !!bundle, measureFootnotes);
    const { pageCount, overflowCount, footnotePages, pages, invalidate, invalidateDeferred, relayout } =
        pagination;

    // The page rule whose own header or footer is open for editing; null for the document's.
    const editingRule = editingRunning
        ? runningRuleAt(headerFooter, editingRunning, editingPage, pageCount)
        : null;

    const pageCountRef = useRef(pageCount);
    useEffect(() => {
        pageCountRef.current = pageCount;
    }, [pageCount]);

    const pagesRef = useRef<readonly Page[]>(pages);
    useEffect(() => {
        pagesRef.current = pages;
    }, [pages]);

    const applyBandHeights = useCallback(
        (heights: Map<number, number>) => {
            const current = footnoteBandRef.current;
            let changed = current.size != heights.size;

            if (!changed) {
                for (const [page, height] of heights) {
                    if (Math.abs((current.get(page) ?? 0) - height) >= 1) {
                        changed = true;
                        break;
                    }
                }
            }

            if (!changed) return;

            footnoteBandRef.current = heights;
            invalidateSoonRef.current?.();
        },
        []
    );

    useEffect(() => {
        invalidateLayoutRef.current = invalidate;
        invalidateSoonRef.current = invalidateDeferred;
    }, [invalidate, invalidateDeferred]);

    const documentHeightPx = getDocumentHeightPx(metrics, pageCount);
    const canvasHeightPx = documentHeightPx;

    useEffect(() => {
        document.body.classList.toggle('kvmb-ae-fullscreen-open', isFullscreen);
        return () => document.body.classList.remove('kvmb-ae-fullscreen-open');
    }, [isFullscreen]);

    useEffect(() => {
        const onBrowserZoomKeyDown = (event: KeyboardEvent) => {
            if (!(event.ctrlKey || event.metaKey) || event.altKey) return;

            if (event.key == '+' || event.key == '=' || event.key == '-' || event.key == '_' || event.key == '0') {
                event.preventDefault();
            }
        };
        const onBrowserZoomWheel = (event: WheelEvent) => {
            if (event.ctrlKey || event.metaKey) event.preventDefault();
        };

        window.addEventListener('keydown', onBrowserZoomKeyDown, true);
        window.addEventListener('wheel', onBrowserZoomWheel, { capture: true, passive: false });

        return () => {
            window.removeEventListener('keydown', onBrowserZoomKeyDown, true);
            window.removeEventListener('wheel', onBrowserZoomWheel, true);
        };
    }, []);

    // The editor's shortcut plugins only hear the keys while the caret is in the text. From the ribbon, a
    // panel or the grey canvas Chrome would act instead (reload, history, bookmark, print), so every
    // Word and dialog shortcut is also caught here, whichever part of the editor holds the focus.
    useEffect(() => {
        const isMac = /Mac|iPhone|iPad/.test(navigator.platform);

        const onShortcutKeyDown = (event: KeyboardEvent) => {
            if (event.defaultPrevented || handledKeyEvents.has(event)) return;

            const target = event.target as HTMLElement | null;
            const loose = !target || target == document.body || target == document.documentElement;
            const shell = target?.closest?.('.kvmb-ae-shell');

            if (!loose && (!shell || shell != canvasRef.current?.closest('.kvmb-ae-shell'))) return;
            if (target?.closest?.('[role="dialog"]')) return;

            const typing = !!target?.closest?.('input, textarea, select');
            const primary = isMac ? event.metaKey : event.ctrlKey;
            const printKey = primary && event.shiftKey && !event.altKey && event.code == 'KeyP';
            const dialog = printKey ? { action: 'pageSetup' as const } : findDialogShortcut(event);
            const word = findWordShortcut(event, isMac);
            const wordAction = word && (!typing || word.action == 'findReplace') ? word.action : undefined;
            const swallowed = !dialog && !wordAction && !typing && isChromeOnlyKey(event, isMac);

            if (!dialog && !wordAction && !swallowed) return;

            handledKeyEvents.add(event);
            event.preventDefault();
            event.stopPropagation();

            if (dialog) dialogShortcutRef.current(dialog.action);
            else if (wordAction) wordShortcutRef.current(wordAction);

            if (wordAction == 'findReplace') {
                requestAnimationFrame(() =>
                    document.querySelector<HTMLInputElement>('.kvmb-ae-find-replace input')?.focus()
                );
            }
        };

        window.addEventListener('keydown', onShortcutKeyDown, true);

        return () => window.removeEventListener('keydown', onShortcutKeyDown, true);
    }, []);

    useEffect(() => {
        document.body.classList.toggle('kvmb-ae-dark', isDarkMode);
        return () => document.body.classList.remove('kvmb-ae-dark');
    }, [isDarkMode]);

    const attachEditor = useCallback((contentDiv: HTMLDivElement | null) => {
        if (!contentDiv) return;

        let syncHandle = 0;
        let changeHandle = 0;

        const imageEditor = new ImageEditPlugin();
        const findContext = createFindReplaceContext();

        const extension = extensionsRef.current;
        const domToModelOptions = mergeHandlers(DOM_TO_MODEL_OPTIONS, extension?.domToModel);
        const modelToDomOptions = mergeHandlers(MODEL_TO_DOM_OPTIONS, extension?.modelToDom);

        domToModelRef.current = domToModelOptions;
        modelToDomRef.current = modelToDomOptions;

        ensureTableControlAnchor();

        const syncState = () => {
            if (editor.isDisposed()) return;

            setFormatState(getFormatState(editor));
            setUnderlineState(readUnderlineAtSelection(editor));

            const range = editor.getDOMHelper().getSelectionRange();
            setHasTextSelection(!!range && !range.collapsed && !!range.toString().trim());

            setFindState({
                matchCount: findContext.ranges.length,
                currentMatch: findContext.ranges.length ? findContext.markedIndex + 1 : 0,
            });
            setHasToc(!!findToc(contentDiv));
        };

        const scheduleSync = () => {
            if (syncHandle) return;
            syncHandle = requestAnimationFrame(() => {
                syncHandle = 0;
                syncState();
            });
        };

        const scheduleChange = () => {
            changePendingRef.current = true;
            window.clearTimeout(changeHandle);
            changeHandle = window.setTimeout(() => {
                if (editor.isDisposed()) return;

                syncReferencesRef.current();

                if (!onChangeRef.current) {
                    changePendingRef.current = false;
                    return;
                }

                onChangeRef.current(exportBodyHtml(editor, modelToDomRef.current));
                changePendingRef.current = false;
            }, 250);
        };

        const scroller = contentDiv.closest<HTMLElement>('.kvmb-ae-canvas');

        const pasteOptionsPlugin = new PasteOptionsPlugin(setPasteOptions);
        pasteOptionsPluginRef.current = pasteOptionsPlugin;

        const editor = new Editor(contentDiv, {
            coreApiOverride: { setEditorStyle: wordSelectionStyle },
            defaultSegmentFormat: DEFAULT_SEGMENT_FORMAT,
            scrollContainer: scroller ?? undefined,
            defaultModelToDomOptions: modelToDomOptions,
            defaultDomToModelOptions: domToModelOptions,
            initialModel: initialContentRef.current
                ? createModelFromHtml(
                      addVariableWrapHints(initialContentRef.current),
                      domToModelOptions,
                      undefined,
                      DEFAULT_SEGMENT_FORMAT
                  )
                : undefined,
            plugins: [
                ...(extension?.plugins ?? []),
                new PaginationSelectionPlugin(contentDiv),
                new PageBreakKeyPlugin(contentDiv),
                new EditPlugin({ handleTabKey: true }),
                new UndoHistoryPlugin(),
                new OutlineHeadingPlugin(),
                new ListMarkerClickPlugin(),
                new BodyPictureDragPlugin(contentDiv),
                new AutoFormatPlugin({
                    autoBullet: true,
                    autoNumbering: true,
                    autoLink: true,
                    autoHyphen: true,
                    autoFraction: true,
                    autoOrdinals: true,
                    autoHorizontalLine: true,
                }),
                new FitPastePlugin(),
                new WordPastePlugin({
                    onWordPageSetup: (setup) => applyWordPageSetupRef.current(setup),
                }),
                new PaginationPastePlugin(),
                new PastePlugin(),
                new WordGeometryPlugin(),
                // After the other paste plugins: the parsers it adds must run after theirs.
                pasteOptionsPlugin,
                new ShortcutPlugin([
                    ...EDITOR_SHORTCUTS,
                    ...dialogShortcutCommands((action) => dialogShortcutRef.current(action)),
                ]),
                new TableEditPlugin(
                    TABLE_CONTROL_ANCHOR_SELECTOR,
                    createTableControlDecorator({
                        getEditable: () => contentDiv,
                        getViewport: () => canvasRef.current,
                    })
                ),
                new HyperlinkPlugin(),
                new OpenLinkPlugin(() => wordShortcutRef.current('pageBreak')),
                new WordShortcutPlugin((action) => wordShortcutRef.current(action)),
                new MarkdownPlugin({
                    bold: true,
                    italic: true,
                    strikethrough: true,
                    codeFormat: {},
                }),
                new WatermarkPlugin(placeholderRef.current),
                new FindReplacePlugin(findContext),
                new AnnouncePlugin(),
                new HiddenPropertyPlugin({}),
                new TouchPlugin(),
                imageEditor,
                new EditorStateNotifier(scheduleSync, scheduleChange, () =>
                    invalidateSoonRef.current()
                ),
            ],
        });

        contentDivRef.current = contentDiv;
        setBundle({ editor, imageEditor, findContext });
        setFormatState(getFormatState(editor));
        setUnderlineState(readUnderlineAtSelection(editor));

        return () => {
            cancelAnimationFrame(syncHandle);
            window.clearTimeout(changeHandle);
            editor.dispose();
            pasteOptionsPluginRef.current = null;
            contentDivRef.current = null;
            setBundle(null);
        };
    }, []);

    const setHtml = useCallback(
        (html: string) => {
            const editor = bundle?.editor;
            if (!editor || editor.isDisposed()) return;

            const model = createModelFromHtml(
                addVariableWrapHints(html),
                domToModelRef.current,
                undefined,
                DEFAULT_SEGMENT_FORMAT
            );

            editor.formatContentModel(
                (target) => {
                    target.blocks = model.blocks;
                    return true;
                },
                { apiName: 'setAdvancedEditorContent' }
            );

            setHasToc(!!contentDivRef.current && !!findToc(contentDivRef.current));
        },
        [bundle]
    );

    const closeDialog = useCallback(() => setOpenDialog(null), []);

    const [markerStylistTarget, setMarkerStylistTarget] = useState<{
        level: number;
        initial: ListLevelStyle;
        scheme: OutlineScheme | null;
        listCount: number;
        paragraphStyle?: ListLevelStyle;
    }>({ level: 0, initial: {}, scheme: null, listCount: 1 });

    const applyZoom = useCallback(
        (scale: number) => {
            const next = Math.min(3, Math.max(0.25, scale));

            setZoomState(next);
            bundle?.editor.triggerEvent('zoomChanged', { newZoomScale: next });
        },
        [bundle]
    );

    const fitZoom = useCallback(
        (mode: 'page' | 'width') => {
            const canvas = canvasRef.current;
            if (!canvas) return;

            const available = canvas.clientWidth - CANVAS_PADDING * 2;
            const byWidth = available / metrics.pageWidthPx;
            const byHeight = (canvas.clientHeight - CANVAS_PADDING * 2) / metrics.pageHeightPx;

            applyZoom(mode == 'width' ? byWidth : Math.min(byWidth, byHeight));
        },
        [applyZoom, metrics.pageHeightPx, metrics.pageWidthPx]
    );

    const applyPageSetup = useCallback((patch: Partial<PageSetup>) => {
        setPageSetup((prev) => {
            const next: PageSetup = {
                ...prev,
                ...patch,
                margins: { ...(patch.margins ?? prev.margins) },
            };

            onPageSetupChangeRef.current?.(next);
            return next;
        });
    }, []);

    const applyWordPageSetup = useCallback(
        ({ pageSetup: word, multipleSections }: WordPageSetup) => {
            applyPageSetup(word);

            if (multipleSections) {
                notifications.show({
                    color: 'blue',
                    title: 'Page setup taken from Word',
                    message:
                        'That content came from a document with more than one page setup. ' +
                        'The editor uses one for the whole document, so the main one was applied.',
                });
            }
        },
        [applyPageSetup]
    );

    const applyWordPageSetupRef = useRef(applyWordPageSetup);
    applyWordPageSetupRef.current = applyWordPageSetup;

    const applyPageDesign = useCallback((patch: Partial<PageDesign>) => {
        setPageDesign((prev) => {
            const next = clonePageDesign({ ...prev, ...patch });

            onPageDesignChangeRef.current?.(next);
            return next;
        });
    }, []);

    const setUnit = useCallback((next: MeasurementUnit) => {
        setUnitState(next);

        try {
            localStorage.setItem(UNIT_KEY, next);
        } catch {
            // Storage can be blocked in private mode; the choice still holds for this editor.
        }

        window.dispatchEvent(new CustomEvent(UNIT_CHANGE_EVENT, { detail: next }));
    }, []);

    // Another editor (in this tab or another) changed the unit: show the same one.
    useEffect(() => {
        const follow = (next: string | null | undefined) => {
            if (next == 'cm' || next == 'in') setUnitState(next);
        };
        const onLocal = (event: Event) => follow((event as CustomEvent<MeasurementUnit>).detail);
        const onStorage = (event: StorageEvent) => {
            if (event.key == UNIT_KEY) follow(event.newValue);
        };

        window.addEventListener(UNIT_CHANGE_EVENT, onLocal);
        window.addEventListener('storage', onStorage);

        return () => {
            window.removeEventListener(UNIT_CHANGE_EVENT, onLocal);
            window.removeEventListener('storage', onStorage);
        };
    }, []);

    const applyHeaderFooter = useCallback(
        (patch: (prev: HeaderFooterState) => HeaderFooterState) => {
            setHeaderFooter((prev) => {
                const next = patch(prev);
                onHeaderFooterChangeRef.current?.(next);
                return next;
            });
        },
        []
    );


    const closeRunning = useCallback(() => {
        setEditingRunning(null);
        setSelectedFloatingId(null);
        setEditingFloatingId(null);

        const content = contentDivRef.current;
        if (content && !readOnlyRef.current) content.contentEditable = 'true';

        liveEditor(bundle)?.focus();
    }, [bundle]);

    const editRunning = useCallback((slot: RunningSlot, page: number) => {
        if (readOnlyRef.current) return;

        setEditingPage(page);
        setEditingRunning(slot);
    }, []);

    // Going read-only unmounts the open header or footer, and the text boxes drawn over it.
    useEffect(() => {
        readOnlyRef.current = readOnly;
        if (!readOnly) return;

        setEditingRunning(null);
        setSelectedFloatingId(null);
        setEditingFloatingId(null);
        setOpenDialog((open) => (open && LAYOUT_DIALOGS.includes(open) ? null : open));
    }, [readOnly]);

    const runningBandAt = useCallback(
        (clientX: number, clientY: number): { slot: RunningSlot; page: number } | null => {
            const doc = docRef.current;
            if (!doc) return null;

            const rect = doc.getBoundingClientRect();
            const x = (clientX - rect.left) / zoom;
            const y = (clientY - rect.top) / zoom;
            if (x < 0 || x > metrics.pageWidthPx) return null;

            const page = getPageAt(y, metrics);
            if (page >= Math.max(1, pageCount)) return null;

            const inPage = y - getPageTop(page, metrics);
            if (inPage < 0 || inPage > metrics.pageHeightPx) return null;
            if (inPage < metrics.marginTopPx) return { slot: 'header', page };
            if (inPage > metrics.pageHeightPx - metrics.marginBottomPx) return { slot: 'footer', page };

            return null;
        },
        [metrics, pageCount, zoom]
    );

    useEffect(() => {
        const content = contentDivRef.current;

        if (!editingRunning || !content) return;

        content.contentEditable = 'false';
        liveEditor(runningBundle)?.focus();

        return () => {
            if (!readOnlyRef.current) content.contentEditable = 'true';
        };
    }, [editingRunning, runningBundle]);

    // The ribbon acts on whichever header or footer prints on the page open for editing, or in view.
    const runningTargetPage = useCallback(
        (slot: RunningSlot) =>
            editingRunning == slot
                ? editingPage
                : Math.max(0, Math.min(currentPage - 1, Math.max(0, pageCount - 1))),
        [currentPage, editingPage, editingRunning, pageCount]
    );

    const applyRunningPreset = useCallback(
        (slot: RunningSlot, preset: string) => {
            if (readOnlyRef.current) return;

            const page = runningTargetPage(slot);
            const write = (html: string) =>
                applyHeaderFooter((prev) => setRunningAt(prev, slot, page, pageCount, html));

            if (preset == 'remove') {
                write('');
                if (editingRunning == slot) setEditingRunning(null);
                return;
            }

            if (preset == 'blank' || preset == 'threeColumns') {
                write(preset == 'blank' ? BLANK_RUNNING : THREE_COLUMN_RUNNING);
            } else if (!hasRunningContent(runningHtmlAt(headerFooter, slot, page, pageCount))) {
                write(BLANK_RUNNING);
            }

            editRunning(slot, page);
        },
        [applyHeaderFooter, editRunning, editingRunning, headerFooter, pageCount, runningTargetPage]
    );

    const applyPageNumber = useCallback(
        (key: string) => {
            if (readOnlyRef.current) return;

            if (key == 'remove') {
                applyHeaderFooter((prev) => ({
                    ...mapRunning(prev, withoutPageFields),
                    numbering: undefined,
                }));
                return;
            }

            const [slot, align, format] = key.split(':') as [
                RunningSlot,
                'left' | 'center' | 'right',
                PageNumberFormat,
            ];

            if (!slot || !align || !PAGE_NUMBER_FORMATS[format]) return;

            const field = PAGE_NUMBER_FORMATS[format];
            const running = runningBundle?.editor;

            if (editingRunning == slot && running && !running.isDisposed()) {
                running.focus();
                running.formatContentModel(
                    (model, context) =>
                        !!mergeModel(model, createModelFromHtml(field), context, {
                            mergeFormat: 'none',
                        }),
                    { apiName: 'insertPageNumber' }
                );
                setAlignment(running, align);
                return;
            }

            const page = runningTargetPage(slot);

            applyHeaderFooter((prev) =>
                setRunningAt(
                    prev,
                    slot,
                    page,
                    pageCount,
                    `${runningHtmlAt(prev, slot, page, pageCount)}<p style="text-align:${align}">${field}</p>`
                )
            );
            editRunning(slot, page);
        },
        [applyHeaderFooter, editRunning, editingRunning, pageCount, runningBundle, runningTargetPage]
    );

    const applyNumbering = useCallback(
        (numbering: PageNumbering, placement: NumberPlacement | null) => {
            if (readOnlyRef.current) return;

            const settled = isDefaultNumbering(numbering) ? undefined : numbering;

            setEditingRunning(null);
            applyHeaderFooter((prev) => {
                const next = { ...prev, numbering: settled };

                return placement ? placePageNumber(next, placement) : next;
            });
        },
        [applyHeaderFooter]
    );

    const setPrintLayout = useCallback((next: boolean) => {
        setIsPrintLayoutState(next);

        try {
            sessionStorage.setItem(PRINT_LAYOUT_KEY, next ? 'on' : 'off');
        } catch {
            // Storage can be blocked in private mode.
        }
    }, []);

    const toggleShowPageBreaks = useCallback(() => {
        setShowPageBreaks((prev) => !prev);
    }, []);

    const insertPageBreak = useCallback(() => {
        const editor = bundle?.editor;
        if (!editor || editor.isDisposed() || readOnlyRef.current) return;

        editor.focus();
        editor.formatContentModel(
            (model, context) => {
                const source = modelFromHtml(hardBreakHtml());
                return !!mergeModel(model, source, context, { mergeFormat: 'none' });
            },
            { apiName: 'insertPageBreak' }
        );

        invalidateLayoutRef.current();
    }, [bundle]);

    const applyFloatingObjects = useCallback(
        (patch: (prev: FloatingObject[]) => FloatingObject[]) => {
            setFloatingObjects((prev) => {
                const next = patch(prev);
                onFloatingObjectsChangeRef.current?.(next);
                return next;
            });
        },
        []
    );

    // A page rule's floating boxes live and die with its own header or footer; a slot newly its
    // own starts with a copy of the document's.
    const applyRunningRules = useCallback(
        (rules: RunningRule[], copied: RunningCopy[]) => {
            const owns = (object: FloatingObject) => {
                const rule = rules.find((entry) => entry.id == object.runningRule);
                const html = object.containerType == 'body' ? undefined : rule?.[object.containerType];

                return html !== undefined && html !== '';
            };

            setEditingRunning(null);
            applyHeaderFooter((prev) => ({ ...prev, rules: rules.length ? rules : undefined }));
            applyFloatingObjects((prev) => [
                ...prev.filter((object) => !object.runningRule || owns(object)),
                ...copied.flatMap(({ rule, slot }) =>
                    objectsIn(prev, slot).map((object) => ({
                        ...object,
                        id: newFloatingId(),
                        runningRule: rule,
                    }))
                ),
            ]);
        },
        [applyFloatingObjects, applyHeaderFooter]
    );

    const insertTextBox = useCallback(() => {
        if (!editingRunning || readOnlyRef.current) return;

        const box = createFloatingTextBox({
            containerType: editingRunning,
            zIndex: nextZIndex(floatingObjects),
            ...(editingRule ? { runningRule: editingRule.id } : {}),
        });

        applyFloatingObjects((prev) => [...prev, box]);
        setSelectedFloatingId(box.id);
        setEditingFloatingId(box.id);
    }, [applyFloatingObjects, editingRule, editingRunning, floatingObjects]);

    const floatSelectedImage = useCallback(() => {
        const editor = liveEditor(runningBundle);
        if (!editingRunning || !editor || editingFloatingId) return;

        const selection = editor.getDOMSelection();
        if (selection?.type != 'image') return;

        const image = selection.image;
        const src = image.getAttribute('src');
        const column = image.closest<HTMLElement>('.kvmb-ae-running-live');
        if (!src || !column) return;

        const drawn = image.parentElement?.shadowRoot?.querySelector('img') ?? image;
        const at = drawn.getBoundingClientRect();
        const origin = column.getBoundingClientRect();
        if (!at.width || !at.height) return;

        const picture = createFloatingPicture({
            containerType: editingRunning,
            src,
            alt: image.getAttribute('alt') ?? '',
            rect: {
                left: (at.left - origin.left) / zoom,
                top: (at.top - origin.top) / zoom,
                width: at.width / zoom,
                height: at.height / zoom,
            },
            zIndex: nextZIndex(floatingObjects),
            ...(editingRule ? { runningRule: editingRule.id } : {}),
        });

        editor.formatContentModel(
            (model, context) => {
                deleteSelection(model, [], context);
                return true;
            },
            { apiName: 'floatImage' }
        );

        applyFloatingObjects((prev) => [...prev, picture]);
        setSelectedFloatingId(picture.id);
        setEditingFloatingId(null);
    }, [
        applyFloatingObjects,
        editingFloatingId,
        editingRule,
        editingRunning,
        floatingObjects,
        runningBundle,
        zoom,
    ]);

    const inlineSelectedPicture = useCallback(() => {
        const editor = liveEditor(runningBundle);
        const picture = floatingObjects.find((object) => object.id == selectedFloatingId);
        const source = picture && isFloatingPicture(picture) ? pictureSource(picture) : null;
        if (!editingRunning || !editor || !picture || !source) return;

        editor.focus();

        if (!editor.getDOMSelection()) {
            const surface = docRef.current?.querySelector('.kvmb-ae-running-surface');
            if (surface) {
                const range = document.createRange();
                range.setStart(surface, 0);
                range.collapse(true);
                editor.setDOMSelection({ type: 'range', range, isReverted: false });
            }
        }

        const { width, height } = toRectPx(picture);
        let inserted = false;

        editor.formatContentModel(
            (model, context) => {
                const fragment = createContentModelDocument();
                const paragraph = createParagraph();

                paragraph.segments.push(
                    createImage(source.src, {
                        width: `${Math.round(width)}px`,
                        height: `${Math.round(height)}px`,
                    })
                );
                fragment.blocks.push(paragraph);

                inserted = !!mergeModel(model, fragment, context, { mergeFormat: 'none' });
                return inserted;
            },
            { apiName: 'inlineImage' }
        );

        if (!inserted) return;

        applyFloatingObjects((prev) => removeObject(prev, picture.id));
        setSelectedFloatingId(null);
        setEditingFloatingId(null);
    }, [applyFloatingObjects, editingRunning, floatingObjects, runningBundle, selectedFloatingId]);

    const selectedFloating = floatingObjects.find((object) => object.id == selectedFloatingId);

    const changeFloatingObject = useCallback(
        (id: string, patch: Partial<FloatingObject>) => {
            applyFloatingObjects((prev) => patchObject(prev, id, patch));
        },
        [applyFloatingObjects]
    );

    const deleteFloatingObject = useCallback(
        (id: string) => {
            applyFloatingObjects((prev) => removeObject(prev, id));
            setSelectedFloatingId((current) => (current == id ? null : current));
            setEditingFloatingId((current) => (current == id ? null : current));
            liveEditor(runningBundle)?.focus();
        },
        [applyFloatingObjects, runningBundle]
    );

    const pageAtClientTop = useCallback(
        (clientTop: number): number => {
            const root = contentDivRef.current;
            if (!root) return 0;

            return getPageAt((clientTop - root.getBoundingClientRect().top) / zoom, metrics) + 1;
        },
        [metrics, zoom]
    );

    const pageOfNode = useCallback(
        (target: HTMLElement | null): number =>
            target ? pageAtClientTop(target.getBoundingClientRect().top) : 0,
        [pageAtClientTop]
    );

    const caretPage = useCallback((): number => {
        const editor = liveEditor(bundle);
        const selection = editor?.getDOMSelection();
        if (!editor || selection?.type != 'range') return 0;

        const { range } = selection;
        const line = range.getClientRects()[0];
        if (line && line.height > 0) return pageAtClientTop(line.top);

        // A caret on an empty line has no rectangle of its own; its block's is the line.
        return pageOfNode(editor.getDOMHelper().findClosestBlockElement(range.startContainer));
    }, [bundle, pageAtClientTop, pageOfNode]);

    // An import changes the page setup it is measured against, so it reads the latest.
    const pageOfNodeRef = useRef(pageOfNode);
    pageOfNodeRef.current = pageOfNode;

    const pageOfElement = useCallback(
        (id: string): number =>
            pageOfNode(
                (id && contentDivRef.current?.querySelector<HTMLElement>(`[id="${CSS.escape(id)}"]`)) ||
                    null
            ),
        [pageOfNode]
    );

    const waitForLayoutSettle = useCallback(
        () =>
            new Promise<void>((resolve) => {
                let lastCount = -1;
                let stableFrames = 0;
                let totalFrames = 0;

                const step = () => {
                    totalFrames += 1;

                    if (pageCountRef.current == lastCount) {
                        stableFrames += 1;
                    } else {
                        stableFrames = 0;
                        lastCount = pageCountRef.current;
                    }

                    if (stableFrames >= 3 || totalFrames >= 60) {
                        resolve();
                        return;
                    }

                    requestAnimationFrame(step);
                };

                requestAnimationFrame(step);
            }),
        []
    );

    const removeToc = useCallback(() => {
        const editor = bundle?.editor;
        if (!editor || editor.isDisposed()) return;

        editor.formatContentModel((model) => removeTocFromModel(model), {
            apiName: 'removeTableOfContents',
        });

        setHasToc(false);
        invalidateLayoutRef.current();
    }, [bundle]);

    const caretAtImportedBlock = useCallback(
        (editor: IEditor, blockIndex: number) => {
            const root = contentDivRef.current;
            if (!root) return;

            const blocks = Array.from(root.querySelectorAll<HTMLElement>(':scope > *')).filter(
                (child) => !child.hasAttribute(SPACER_ATTR)
            );

            const anchor = blocks[blockIndex];
            const range = document.createRange();

            if (!anchor) {
                range.selectNodeContents(root);
                range.collapse(false);
            } else {
                if (/^(P|H[1-6]|BLOCKQUOTE)$/.test(anchor.tagName)) range.setStart(anchor, 0);
                else range.setStartBefore(anchor);

                range.collapse(true);
            }

            editor.focus();
            editor.setDOMSelection({ type: 'range', range, isReverted: false });
        },
        []
    );

    const isFirstImportedBlock = useCallback((blockIndex: number): boolean => {
        const root = contentDivRef.current;
        if (!root) return blockIndex == 0;

        const blocks = Array.from(root.querySelectorAll<HTMLElement>(':scope > *')).filter(
            (child) => !child.hasAttribute(SPACER_ATTR)
        );

        return blocks
            .slice(0, blockIndex)
            .every((block) => !(block.textContent ?? '').trim());
    }, []);

    const caretAtPageStart = useCallback(
        (editor: IEditor, page: number) => {
            const root = contentDivRef.current;
            if (!root) return;

            const anchor = Array.from(root.querySelectorAll<HTMLElement>(':scope > *')).find(
                (child) => !child.hasAttribute(SPACER_ATTR) && pageOfNode(child) >= page
            );

            const range = document.createRange();

            if (!anchor) {
                range.selectNodeContents(root);
                range.collapse(false);
            } else {
                if (/^(P|H[1-6]|BLOCKQUOTE)$/.test(anchor.tagName)) range.setStart(anchor, 0);
                else range.setStartBefore(anchor);

                range.collapse(true);
            }

            editor.focus();
            editor.setDOMSelection({ type: 'range', range, isReverted: false });
        },
        [pageOfNode]
    );

    const applyToc = useCallback(
        async (
            placement: TocPlacement,
            atBlock?: number
        ) => {
            const editor = bundle?.editor;
            if (!editor || editor.isDisposed() || !contentDivRef.current) return;

            const style = placement.style ?? readTocStyle(contentDivRef.current);

            if (findToc(contentDivRef.current)) {
                removeToc();
                await waitForLayoutSettle();
            }

            const opensDocument =
                atBlock == undefined ? placement.page <= 1 : isFirstImportedBlock(atBlock);

            if (atBlock == undefined) caretAtPageStart(editor, placement.page);
            else caretAtImportedBlock(editor, atBlock);

            editor.formatContentModel(
                (model, context) => {
                    const source = modelFromHtml(
                        (opensDocument ? '' : tocPageBreakHtml()) +
                            buildTocPlaceholderHtml(placement.title, style) +
                            tocPageBreakHtml()
                    );

                    return !!mergeModel(model, source, context, { mergeFormat: 'none' });
                },
                { apiName: 'applyTableOfContents' }
            );

            setHasToc(true);
            invalidateLayoutRef.current();
        },
        [
            bundle,
            caretAtPageStart,
            caretAtImportedBlock,
            isFirstImportedBlock,
            removeToc,
            waitForLayoutSettle,
        ]
    );

    const withFilledToc = useCallback(
        async <T,>(run: () => Promise<T>): Promise<T> => {
            const root = contentDivRef.current;
            if (!root || !findToc(root)) return run();

            const entries = discoverHeadings(root).map((candidate) => ({
                ...candidate,
                included: true,
            }));

            if (entries.length == 0) {
                notifications.show({
                    title: 'Contents page left empty',
                    message:
                        'This document has no headings yet. Apply a heading style or a numbered outline to the lines you want listed, then export again.',
                    color: 'yellow',
                });
                return run();
            }

            const restore = fillToc(root, entries, assignTargetIds(root, entries), pageOfElement);
            if (!restore) return run();

            invalidateLayoutRef.current();
            await waitForLayoutSettle();
            refreshTocPages(root, pageOfElement);

            try {
                return await run();
            } finally {
                restore();
                invalidateLayoutRef.current();
            }
        },
        [pageOfElement, waitForLayoutSettle]
    );

    useEffect(() => {
        const root = contentDivRef.current;
        if (!root || !bundle) return;

        refreshTocPages(root, pageOfElement);
    }, [bundle, pageCount, pages, pageOfElement]);

    const showVariablesPanel = useCallback(
        (open: boolean) => {
            setIsVariablesPanelOpen(open);

            if (defaultVariablesPanelOpen === false) return;

            try {
                sessionStorage.setItem(VARIABLES_PANEL_KEY, open ? 'open' : 'closed');
            } catch {
                // Storage can be blocked in private mode.
            }
        },
        [defaultVariablesPanelOpen]
    );

    const insertVariableEverywhere = useCallback(
        (variable: Variable, text: string) => {
            const editor = activeBundle?.editor;
            if (!editor || editor.isDisposed() || !text.trim()) return;

            const helper = editor.getDOMHelper();
            const limit = findWordRanges(editor, text).length;

            // One undo step for the whole run, not one per match.
            asUndoStep(editor, () => {
                for (let pass = 0; pass < limit; pass++) {
                    const next = findWordRanges(editor, text).find(
                        (range) =>
                            !helper.findClosestElementAncestor(
                                range.commonAncestorContainer,
                                `.${VARIABLE_TAG_CLASS}`
                            )
                    );

                    if (!next) break;

                    editor.setDOMSelection({ type: 'range', range: next, isReverted: false });
                    insertVariableAt(editor, variable, true);
                }
            });
        },
        [activeBundle]
    );

    const variableBlockReasonAtCaret = useMemo(
        () => variableBlockReason(!!formatState.isInTable),
        [formatState.isInTable]
    );

    const insertVariable = useCallback(
        (variable: Variable) => {
            const editor = activeBundle?.editor;
            if (!editor || editor.isDisposed()) return;

            insertVariableAt(editor, variable);
        },
        [activeBundle]
    );

    const goToMappingMatch = useCallback(
        (index: number) => {
            const editor = activeBundle?.editor;
            const canvas = canvasRef.current;
            if (!editor || editor.isDisposed()) return;

            const range = findWordRanges(editor, mappingText)[index];
            if (!range) return;

            paintMatchHighlight(range);

            if (!canvas) return;

            const match = range.getBoundingClientRect();
            const view = canvas.getBoundingClientRect();

            canvas.scrollTop += match.top - view.top - canvas.clientHeight / 3;
        },
        [activeBundle, mappingText]
    );

    // Replaces one occurrence (the one the dialog is on; the selection when none has been visited), then
    // moves on to the first one after it. Null when nothing was replaced.
    const replaceMappingMatch = useCallback(
        (variable: Variable, index: number | null): MapVariableStep | null => {
            const editor = activeBundle?.editor;
            if (!editor || editor.isDisposed()) return null;

            if (index != null) {
                const range = findWordRanges(editor, mappingText)[index];
                if (!range) return null;

                const start = range.startContainer;
                const inTable = !!(start instanceof Element ? start : start.parentElement)?.closest('td, th');

                if (variable.variable_type == 'Array' && !inTable) {
                    notifications.show({ message: ARRAY_IN_TABLE_ONLY, color: 'yellow' });
                    return null;
                }

                editor.setDOMSelection({ type: 'range', range, isReverted: false });
            }

            insertVariableAt(editor, variable);

            const remaining = findWordRanges(editor, mappingText);
            setMappingMatches(describeMatches(editor, mappingText, pageOfNode));

            if (remaining.length == 0) {
                paintMatchHighlight(null);
                return { remaining: 0, next: 0 };
            }

            const caret = editor.getDOMHelper().getSelectionRange()?.cloneRange();
            caret?.collapse(false);

            const after = caret
                ? remaining.findIndex((range) => caret.compareBoundaryPoints(Range.START_TO_START, range) <= 0)
                : -1;
            const next = after < 0 ? 0 : after;

            goToMappingMatch(next);

            return { remaining: remaining.length, next };
        },
        [activeBundle, mappingText, pageOfNode, goToMappingMatch]
    );

    const download = useCallback((html: string, name: string) => {
        const blob = new Blob([html], { type: 'text/html' });
        const link = document.createElement('a');

        link.href = URL.createObjectURL(blob);
        link.download = name;
        link.click();
        URL.revokeObjectURL(link.href);
    }, []);

    const exportHtml = useCallback(
        async (kind: HtmlExportKind) => {
        try {
            if (kind == 'canonical') {
                const editor = bundle?.editor;
                if (!editor || editor.isDisposed()) return;

                const artifact = await withFilledToc(async () =>
                    serializeDocument(
                        {
                            html: exportBodyHtml(editor, modelToDomRef.current),
                            headerFooter,
                            pageSetup,
                            pageDesign,
                            pageCount: pageCountRef.current,
                        },
                        { mode: 'canonical-html', title: 'Document' }
                    )
                );

                download(artifact.html, 'template-canonical.html');
                return;
            }

            if (kind == 'complete') {
                if (!bundle?.editor || bundle.editor.isDisposed()) return;

                const html = await withFilledToc(async () => {
                    await new Promise((resolve) => requestAnimationFrame(() => resolve(null)));
                    await new Promise((resolve) => requestAnimationFrame(() => resolve(null)));

                    const content = contentDivRef.current;
                    if (!content) return '';

                    return buildCompleteHtml({
                        content,
                        metrics,
                        pageCount: pageCountRef.current,
                        headerFooter,
                        floatingObjects,
                        footnotesByPage: footnotesByPageRef.current,
                        title: 'Document',
                    });
                });

                if (html) download(html, 'template-complete.html');
                return;
            }

            const rendered = await pdfDocumentRef.current();
            if (!rendered) return;

            download(rendered.html, `template-${kind}.html`);
        } catch (err) {
            notifications.show({
                title: 'HTML export failed',
                message: err instanceof Error ? err.message : 'Could not assemble the document.',
                color: 'red',
            });
        }
        },
        [
            bundle,
            download,
            withFilledToc,
            headerFooter,
            floatingObjects,
            metrics,
            pageDesign,
            pageSetup,
        ]
    );

    const exportWord = useCallback(async (options?: ExportWordOptions): Promise<ExportedWord | null> => {
        const editor = bundle?.editor;
        if (!editor || editor.isDisposed() || isExportingWord || exportWordInFlightRef.current) return null;

        // Silent: no prompt, no download, no onWordExported; the caller takes the file.
        const silent = options?.silent === true;

        exportWordInFlightRef.current = true;

        try {
            // The spinner starts once the export does; the ref already blocks re-entry while the host asks.
            const proceed = onBeforeExportWordRef.current;
            if (!silent && proceed && !(await proceed())) return null;

            // A silent export (the upload on Finalize) is not the user's action: no spinner, no "please wait" notice.
            // The in-flight ref still blocks a second export while it runs.
            if (!silent) setIsExportingWord(true);

            const { notes, fidelity, blob, fileName } = await withFilledToc(async () => {
                const content = contentDivRef.current;

                return buildWordFile({
                    generateDocx: generateDocxRef.current,
                    html: exportBodyHtml(editor, modelToDomRef.current),
                    headerFooter,
                    floatingObjects,
                    pageSetup,
                    pageDesign,
                    layout: content ? { content, pages: pagesRef.current } : null,
                    metrics,
                    footnotesByPage: footnotesByPageRef.current,
                    fileName: exportFileName(documentNameRef.current, 'docx', 'document'),
                    download: !silent,
                });
            });

            if (!silent) onWordExportedRef.current?.(blob, fileName);

            if (notes.length) {
                notifications.show({
                    title: 'Exported without some page decoration',
                    message: `Word has no equivalent for ${notes.join(' or ')}; everything else came across.`,
                    color: 'yellow',
                });
            }

            if (fidelity && !fidelity.faithful) {
                notifications.show({
                    title: 'Exported, but page breaks may differ',
                    message: fidelity.blockers.join(' '),
                    color: 'yellow',
                });
            }

            return { blob, fileName };
        } catch (err) {
            notifications.show({
                title: 'Word export failed',
                message: err instanceof Error ? err.message : 'Could not generate the document.',
                color: 'red',
            });

            return null;
        } finally {
            exportWordInFlightRef.current = false;
            if (!silent) setIsExportingWord(false);
        }
    }, [
        bundle,
        headerFooter,
        floatingObjects,
        pageSetup,
        pageDesign,
        isExportingWord,
        withFilledToc,
        metrics,
    ]);

    const runImport = useCallback(
        async (file: File, mode: 'replace' | 'insert' = 'replace') => {
            setIsImportingWord(true);
            try {
                const { importDocx } = await import('../features/import/importDocx');
                const { resolveSectionRunning, sectionPageRanges } = await import('../features/import/sectionRunning');
                const result = await importDocx(file, { comments: importComments });

                const hadRunning =
                    hasRunningContent(result.headerFooter.header) ||
                    hasRunningContent(result.headerFooter.footer) ||
                    result.floatingObjects.some(({ containerType }) => containerType != 'body') ||
                    !!result.sectionRunning?.rules.some(
                        ({ rule }) =>
                            hasRunningContent(rule.header ?? '') || hasRunningContent(rule.footer ?? '')
                    );
                const notes = [
                    ...(!importHeaderFooter && hadRunning
                        ? ['Header and footer were removed from the imported document.']
                        : []),
                    ...result.warnings,
                ];

                if (mode === 'replace') {
                    setHtml(result.html);
                    applyPageSetup(result.pageSetup);
                    if (importHeaderFooter) applyHeaderFooter(() => result.headerFooter);
                    applyFloatingObjects((prev) =>
                        importHeaderFooter
                            ? result.floatingObjects
                            : [
                                  ...prev.filter((object) => object.containerType != 'body'),
                                  ...result.floatingObjects.filter(
                                      (object) => object.containerType == 'body'
                                  ),
                              ]
                    );
                    setSelectedFloatingId(null);
                    setEditingFloatingId(null);
                    applyPageDesign({
                        background: result.background,
                        watermarks: result.watermarks,
                    });

                    if (result.toc) {
                        await waitForLayoutSettle();
                        await applyToc(
                            { title: result.toc.title, page: 0 },
                            result.toc.blockIndex
                        );
                    }

                    if (result.sectionRunning) {
                        // Word's sections print their own headers, footers and watermarks: now the pages are known, say which.
                        const { sectionRunning, sections } = result;
                        const measure = () => {
                            const content = contentDivRef.current;

                            return content
                                ? sectionPageRanges(
                                      content,
                                      (element) => pageOfNodeRef.current(element),
                                      pageCountRef.current,
                                      sections.length
                                  )
                                : [];
                        };
                        const place = (ranges: ReturnType<typeof measure>) => {
                            const placed = resolveSectionRunning(sectionRunning, ranges);

                            if (importHeaderFooter) {
                                applyHeaderFooter((prev) => ({ ...prev, rules: placed.rules }));
                            }

                            if (placed.watermarks.length) {
                                applyPageDesign({
                                    background: result.background,
                                    watermarks: { rules: placed.watermarks },
                                });
                            }
                        };

                        // The page count can hold still while content keeps moving between pages, and a
                        // header or footer changes the room a page has; so place, wait, and place again.
                        let placedRanges = await settledSectionRanges(waitForLayoutSettle, measure);
                        place(placedRanges);

                        for (let pass = 0; pass < 3; pass++) {
                            const latest = await settledSectionRanges(waitForLayoutSettle, measure);
                            if (JSON.stringify(latest) == JSON.stringify(placedRanges)) break;

                            placedRanges = latest;
                            place(placedRanges);
                        }
                    }
                } else {
                    const editor = bundle?.editor;
                    if (editor && !editor.isDisposed()) {
                        editor.focus();
                        editor.formatContentModel(
                            (model, context) =>
                                !!mergeModel(model, modelFromHtml(result.html), context, {
                                    mergeFormat: 'preferSource',
                                }),
                            { apiName: 'insertImportedDocument' }
                        );

                        setHasToc(!!contentDivRef.current && !!findToc(contentDivRef.current));
                    }
                }

                invalidateLayoutRef.current?.();

                syncReferencesRef.current();

                if (notes.length) {
                    modals.open({
                        title: `Imported with ${notes.length} note${notes.length == 1 ? '' : 's'}`,
                        size: 'lg',
                        children: (
                            <Stack gap="sm">
                                <Text size="sm" c="dimmed">
                                    ”{file.name}” came across. These are the parts Word held
                                    differently.
                                </Text>

                                <ul style={{ margin: 0, paddingLeft: 18 }}>
                                    {notes.map((warning) => (
                                        <li key={warning} style={{ marginBottom: 6 }}>
                                            <Text size="sm">{warning}</Text>
                                        </li>
                                    ))}
                                </ul>

                                <Group justify="flex-end">
                                    <Button onClick={() => modals.closeAll()}>Got it</Button>
                                </Group>
                            </Stack>
                        ),
                    });
                } else {
                    notifications.show({
                        title: 'Document imported',
                        message: `”${file.name}” came across with no changes to report.`,
                        color: 'green',
                    });
                }
            } catch (err) {
                notifications.show({
                    title: 'Import failed',
                    message:
                        err instanceof Error ? err.message : 'Could not read the Word document.',
                    color: 'red',
                });
            } finally {
                setIsImportingWord(false);
                setImportDialogOpen(false);
                setImportFile(null);
            }
        },
        [
            bundle,
            setHtml,
            applyPageSetup,
            applyHeaderFooter,
            applyFloatingObjects,
            applyPageDesign,
            applyToc,
            waitForLayoutSettle,
            importHeaderFooter,
            importComments,
        ]
    );

    const onImportFileChange = useCallback(
        (event: React.ChangeEvent<HTMLInputElement>) => {
            const file = event.target.files?.[0];
            event.target.value = '';
            if (!file) return;

            setImportFile(file);
            setImportDialogOpen(true);
        },
        []
    );

    const importWord = useCallback(() => {
        if (!isImportingWord && !readOnlyRef.current) setImportDialogOpen(true);
    }, [isImportingWord]);

    const references = useReferences({
        editor: bundle?.editor,
        getBody: useCallback(() => contentDivRef.current, []),
        author: useMemo(
            () => ({
                email: author?.email ?? 'unknown',
                name: author?.name || author?.email || 'Unknown',
            }),
            [author]
        ),
    });

    const [layoutVersion, setLayoutVersion] = useState(0);

    // The badges beside the Variables panel's rows. The body is read after every settled content change
    // (layoutVersion moves then); the held-apart parts only when they change. Closed, nothing is counted.
    const countsWanted = hasVariablesPanel && isVariablesPanelOpen;
    const partVariableCounts = useMemo(
        () => (countsWanted ? countVariablesInParts(headerFooter, floatingObjects) : NO_VARIABLE_COUNTS),
        [countsWanted, headerFooter, floatingObjects]
    );
    const variableCounts = useMemo(
        () =>
            countsWanted && bundle
                ? addCounts(countVariablesInBody(bundle.editor), partVariableCounts)
                : NO_VARIABLE_COUNTS,
        // eslint-disable-next-line react-hooks/exhaustive-deps -- layoutVersion is what says the body changed
        [countsWanted, bundle, partVariableCounts, layoutVersion]
    );

    const syncReferencesRef = useRef(() => {
        references.syncFromContent();
        setLayoutVersion((v) => v + 1);
    });
    const syncFromContentFn = references.syncFromContent;
    const { gotoPreviousComment, gotoNextComment } = references;
    useEffect(() => {
        syncReferencesRef.current = () => {
            syncFromContentFn();
            setLayoutVersion((v) => v + 1);
        };
    }, [syncFromContentFn]);

    const toggleCommentsPanel = useCallback(() => setIsCommentsPanelOpen((prev) => !prev), []);

    const ribbonContext = useMemo<RibbonContext | null>(() => {
        if (!activeBundle) return null;

        const { editor, imageEditor } = activeBundle;

        const getSelectedText = () => {
            const selection = editor.getDOMSelection();
            return selection?.type == 'range' ? selection.range.toString() : '';
        };

        return {
            editor,
            imageEditor,
            tableBorder,
            zoom,
            setZoom: applyZoom,
            isDarkMode,
            toggleDarkMode: () => {
                const next = !editor.isDarkMode();
                editor.setDarkModeState(next);
                setIsDarkMode(next);
                editor.focus();
            },
            isFullscreen,
            toggleFullscreen: () => {
                setIsFullscreen(!isFullscreen);
                onFullscreenChangeRef.current?.(!isFullscreen);
            },
            isVariablesPanelOpen,
            toggleVariablesPanel: () => showVariablesPanel(!isVariablesPanelOpen),
            hasTextSelection,
            exportHtml,
            exportWord,
            isExportingWord,
            importWord,
            isImportingWord,
            copyFormatting: () => setCopiedFormat(readSegmentFormat(editor)),
            pasteFormatting: () => {
                if (copiedFormat) applySegmentFormat(editor, copiedFormat);
            },
            hasCopiedFormatting: !!copiedFormat,
            readOnly,
            pageSetup,
            applyPageSetup,
            unit,
            setUnit,
            insertPageBreak,
            insertTextBox,
            floatImage: () => {
                if (editingRunning) return floatSelectedImage();
                editor.focus();
                if (setBodyPictureWrap(editor, 'front')) setFormatState(getFormatState(editor));
            },
            inlineImage: () => {
                if (editingRunning) return inlineSelectedPicture();
                editor.focus();
                if (setBodyPictureWrap(editor, 'inline')) setFormatState(getFormatState(editor));
            },
            canFloatImage: editingRunning
                ? !editingFloatingId
                : pictureWrapOf(selectedPicture(editor)) == 'inline',
            canInlineImage: editingRunning
                ? !!selectedFloating && isFloatingPicture(selectedFloating)
                : pictureWrapOf(selectedPicture(editor)) == 'front',
            pageDesign,
            applyPageDesign,
            showMarginGuides,
            toggleMarginGuides: () => setShowMarginGuides((prev) => !prev),
            isPrintLayout,
            togglePrintLayout: () => setPrintLayout(!isPrintLayout),
            showPageBreaks,
            toggleShowPageBreaks,
            showVariableHighlight,
            toggleVariableHighlight: () => setShowVariableHighlight((prev) => !prev),
            headerFooter,
            runningTargetPage,
            applyRunningPreset,
            applyPageNumber,
            editingRunning,
            closeRunning,
            pageCount,
            currentPage,
            fitZoom,
            footnoteCount: references.footnotes.length,
            insertFootnote: () => setOpenDialog('footnote'),
            gotoPreviousFootnote: references.gotoPreviousFootnote,
            gotoNextFootnote: references.gotoNextFootnote,
            commentCount: references.comments.length,
            gotoPreviousComment: () => setActiveCommentId(gotoPreviousComment()),
            gotoNextComment: () => setActiveCommentId(gotoNextComment()),
            addComment: () => {
                if (!references.hasSelection) {
                    notifications.show({
                        title: 'Select text first',
                        message: 'Select the text you want to comment on, then choose New Comment.',
                        color: 'yellow',
                    });
                    return;
                }
                setOpenDialog('comment');
            },
            hasCommentSelection: references.hasSelection,
            hasToc,
            removeToc,
            isCommentsPanelOpen,
            toggleCommentsPanel,
            underline: underlineState,
            applyUnderlineStyle: (style, color) => setUnderlineStyle(editor, style, color),
            applyUnderlineColor: (color) => setUnderlineColor(editor, color, underlineState.style),
            toggleUnderline: () => toggleUnderlineLastStyle(editor),
            removeUnderline: () => removeUnderlineFormat(editor),
            dialogs: {
                insertLink: () => {
                    setSelectedText(getSelectedText());
                    setOpenDialog('link');
                },
                insertTable: () => setOpenDialog('table'),
                insertImageByUrl: () => setOpenDialog('imageUrl'),
                imageAltText: () => setOpenDialog('altText'),
                listStartNumber: () => {
                    setListStartInfo(readListStart(editor));
                    setOpenDialog('startNumber');
                },
                listMarkerStyle: () => {
                    const level = getSelectedListLevel(editor) ?? 0;

                    setMarkerStylistTarget({
                        level,
                        listCount: countListsAtLevel(editor, level),
                        initial: getListLevelStyle(editor) ?? {},
                        scheme: getListLevelScheme(editor),
                        paragraphStyle: getListLevelTextStyle(editor),
                    });
                    setOpenDialog('listMarkerStyle');
                },
                tableTitle: () => setOpenDialog('tableTitle'),
                footnote: () => setOpenDialog('footnote'),
                comment: () => setOpenDialog('comment'),
                findReplace: () => setIsFindReplacePanelOpen(true),
                htmlSource: () => {
                    setHtmlSource(exportBodyHtml(editor, modelToDomRef.current));
                    setOpenDialog('html');
                },
                shortcuts: () => setOpenDialog('shortcuts'),
                pageSetup: () => setOpenDialog('pageSetup'),
                watermark: () => setOpenDialog('watermark'),
                runningPages: () => setOpenDialog('runningPages'),
                pageNumbers: () => setOpenDialog('pageNumbers'),
                pageBorders: () => setOpenDialog('pageBorders'),
                tableBorders: () => setOpenDialog('tableBorders'),
                tableOfContents: () => setOpenDialog('tableOfContents'),
                mapVariable: () => {
                    const text = editor.getDOMHelper().getSelectionRange()?.toString() ?? '';

                    setMappingText(text);
                    setMappingMatches(describeMatches(editor, text, pageOfNode));
                    setOpenDialog('mapVariable');
                },
            },
        };
    }, [
        activeBundle,
        tableBorder,
        underlineState,
        zoom,
        isDarkMode,
        isFullscreen,
        isVariablesPanelOpen,
        showVariablesPanel,
        hasTextSelection,
        copiedFormat,
        readOnly,
        applyZoom,
        exportHtml,
        exportWord,
        isExportingWord,
        importWord,
        isImportingWord,
        pageSetup,
        applyPageSetup,
        unit,
        setUnit,
        insertPageBreak,
        insertTextBox,
        floatSelectedImage,
        inlineSelectedPicture,
        editingFloatingId,
        selectedFloating,
        pageDesign,
        applyPageDesign,
        showMarginGuides,
        isPrintLayout,
        setPrintLayout,
        showPageBreaks,
        toggleShowPageBreaks,
        showVariableHighlight,
        headerFooter,
        runningTargetPage,
        applyRunningPreset,
        applyPageNumber,
        editingRunning,
        closeRunning,
        pageCount,
        currentPage,
        fitZoom,
        references.footnotes.length,
        references.comments.length,
        references.hasSelection,
        references.gotoPreviousFootnote,
        references.gotoNextFootnote,
        gotoPreviousComment,
        gotoNextComment,
        hasToc,
        removeToc,
        isCommentsPanelOpen,
        toggleCommentsPanel,
        pageOfNode,
    ]);

    useEffect(() => {
        dialogShortcutRef.current = (action) => {
            if (ribbonContext) runDialogShortcut(action, ribbonContext);
        };
        wordShortcutRef.current = (action) => {
            if (ribbonContext) runWordShortcut(action, ribbonContext);
        };
    }, [ribbonContext]);

    const selectMarkedMatch = useCallback(({ editor, findContext }: EditorBundle) => {
        const range = findContext.ranges[findContext.markedIndex];
        const canvas = canvasRef.current;

        if (!range) return;

        editor.setDOMSelection({ type: 'range', range: range.cloneRange(), isReverted: false });

        if (!canvas) return;

        const match = range.getBoundingClientRect();
        const view = canvas.getBoundingClientRect();

        if (match.top < view.top + MATCH_SCROLL_MARGIN || match.bottom > view.bottom - MATCH_SCROLL_MARGIN) {
            canvas.scrollTop += match.top - view.top - canvas.clientHeight / 3;
        }
    }, []);

    const findHandlers = useMemo(
        () => ({
            onFind: (text: string, matchCase: boolean, wholeWord: boolean) => {
                if (bundle) find(bundle.editor, bundle.findContext, text || null, matchCase, wholeWord);
            },
            onMove: (forward: boolean) => {
                if (!bundle) return;

                moveHighlight(bundle.editor, bundle.findContext, forward);
                selectMarkedMatch(bundle);
            },
            onReplace: (replaceText: string, replaceAll: boolean) => {
                if (bundle) replace(bundle.editor, bundle.findContext, replaceText, replaceAll);
            },
            onClear: () => {
                if (bundle) find(bundle.editor, bundle.findContext, null);
            },
        }),
        [bundle, selectMarkedMatch]
    );

    const lastOrientationProp = useRef(orientation);

    useEffect(() => {
        if (lastOrientationProp.current == orientation) return;

        lastOrientationProp.current = orientation;
        applyPageSetup({ orientation });
    }, [orientation, applyPageSetup]);

    const resolvedWatermarks = useMemo(
        () => resolvePageWatermarks(pageDesign.watermarks, pageCount),
        [pageDesign.watermarks, pageCount]
    );

    const footnotesByPage = useMemo(() => {
        const byPage: Footnote[][] = Array.from({ length: Math.max(1, pageCount) }, () => []);

        for (const footnote of references.footnotes) {
            const page = footnotePages.get(footnote.id) ?? 0;
            (byPage[page] ?? byPage[byPage.length - 1])?.push(footnote);
        }

        return byPage;
    }, [references.footnotes, footnotePages, pageCount]);


    const pdfDocument = useCallback(
        async (options?: PdfDocumentOptions): Promise<PdfDocument | null> => {
            const content = contentDivRef.current;
            if (!content) return null;

            return withFilledToc(async () => {
                const prepared =
                    pagesRef.current.length > 0
                        ? prepareExport({
                              content,
                              pages: pagesRef.current,
                              pageCount: pageCountRef.current,
                          })
                        : null;

                if (!prepared) return null;

                const document = await buildPagedPdfDocument({
                    pages: prepared.pages,
                    metrics,
                    headerFooter,
                    floatingObjects,
                    design: pageDesign,
                    watermarks: resolvedWatermarks,
                    footnotesByPage: footnotesByPageRef.current,
                    css: options?.css,
                    title: options?.title,
                    landscape: pageSetup.orientation == 'landscape',
                });

                return {
                    ...document,
                    blockers: [...document.blockers, ...prepared.blockers],
                };
            });
        },
        [
            withFilledToc,
            metrics,
            headerFooter,
            floatingObjects,
            pageDesign,
            resolvedWatermarks,
            pageSetup.orientation,
        ]
    );

    useEffect(() => {
        pdfDocumentRef.current = pdfDocument;
    }, [pdfDocument]);

    useEffect(() => {
        footnotesByPageRef.current = footnotesByPage;
    }, [footnotesByPage]);

    useImperativeHandle(
        ref,
        () => ({
            getHtml: () => {
                const editor = bundle?.editor;
                return editor && !editor.isDisposed()
                    ? exportBodyHtml(editor, modelToDomRef.current)
                    : '';
            },
            hasPendingChange: () => changePendingRef.current,
            setHtml,
            focus: () => liveEditor(bundle)?.focus(),
            getEditor: () => liveEditor(bundle),
            getPageSetup: () => pageSetup,
            getPageDesign: () => pageDesign,
            setPageDesign: applyPageDesign,
            getHeaderFooter: () => headerFooter,
            setHeaderFooter: (next: HeaderFooterState) => applyHeaderFooter(() => next),
            getFloatingObjects: () => floatingObjects,
            setFloatingObjects: (next: FloatingObject[]) => applyFloatingObjects(() => next),
            getPageLayout: () => ({ pageCount, pages: describePages(pages) }),
            getCaretPage: caretPage,
            waitForLayout: waitForLayoutSettle,
            relayout,
            getExportArtifact: (options) => {
                const editor = bundle?.editor;
                const html =
                    editor && !editor.isDisposed()
                        ? exportBodyHtml(editor, modelToDomRef.current)
                        : '';

                return serializeDocument(
                    { html, headerFooter, pageSetup, pageDesign, pageCount },
                    { mode: 'canonical-html', ...options }
                );
            },
            getPdfDocument: pdfDocument,
            exportWord,
            importWord: runImport,
        }),
        [
            bundle,
            exportWord,
            runImport,
            setHtml,
            pageSetup,
            pageDesign,
            applyPageDesign,
            headerFooter,
            applyHeaderFooter,
            floatingObjects,
            applyFloatingObjects,
            pageCount,
            pages,
            caretPage,
            waitForLayoutSettle,
            relayout,
            pdfDocument,
        ]
    );

    useEffect(() => {
        for (const url of watermarkImageUrls(pageDesign.watermarks)) {
            const image = new Image();
            image.src = url;
        }
    }, [pageDesign.watermarks]);

    const onCanvasScroll = useCallback(() => {
        const canvas = canvasRef.current;
        if (!canvas) return;

        const page = getPageAt(canvas.scrollTop / zoom + metrics.pageHeightPx / 2, metrics) + 1;

        setCurrentPage((prev) => (prev == page ? prev : Math.max(1, page)));
    }, [metrics, zoom]);

    // The dialogs below write into the part being edited (header, footer, text box or body), not always the body.
    const editor = liveEditor(activeBundle);
    const showCommentsMargin = isCommentsPanelOpen && references.comments.length > 0;
    const commentsMarginPx = showCommentsMargin ? COMMENTS_MARGIN_PX : 0;

    return (
        <div
            className={`kvmb-ae-shell${isFullscreen ? ' kvmb-ae-shell-fullscreen' : ''}${
                isDarkMode ? ' kvmb-ae-shell-dark' : ''
            }${showVariableHighlight ? ' kvmb-ae-variable-highlight' : ''}`}
        >
            <input
                ref={importFileRef}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                hidden
                onChange={onImportFileChange}
            />

            {(() => {
                // One primary button: a host's own filled action takes the fill from Import Word.
                const hostPrimary = (extraTrailingItems ?? []).some(
                    (it) => it.type == 'button' && it.filled
                );
                const baseQuick = getRibbonQuickItems();
                const mergedQuick = baseQuick.map((it) =>
                    hostPrimary && it.key == 'importWord' && it.type == 'button'
                        ? { ...it, filled: false }
                        : it
                );

                const baseTrailing = getRibbonTrailingItems();
                const trailingKeys = new Set(baseTrailing.map((it) => it.key));
                const trailingExtras: typeof extraTrailingItems = [];
                const trailingBefore: typeof extraTrailingItems = [];
                const quickExtras: typeof extraTrailingItems = [];

                for (const it of extraTrailingItems ?? []) {
                    if (it.key === 'fillVariableValues' || it.key === 'trackChanges') trailingExtras.push(it);
                    else if (it.type != 'separator' && it.placeBefore && trailingKeys.has(it.placeBefore))
                        trailingBefore.push(it);
                    else quickExtras.push(it);
                }

                const quickBefore = quickExtras.filter((it) => it.type != 'separator' && it.placeBefore);
                const quickAfter = quickExtras.filter((it) => !quickBefore.includes(it));

                for (const it of quickBefore) {
                    const target = mergedQuick.findIndex(
                        (q) => q.key === (it.type != 'separator' ? it.placeBefore : undefined)
                    );
                    if (target >= 0) mergedQuick.splice(target, 0, it);
                    else quickAfter.unshift(it);
                }

                if (quickAfter.length > 0) {
                    const idx = mergedQuick.findIndex((it) => it.key === 'exportWord');
                    if (idx >= 0) mergedQuick.splice(idx + 1, 0, ...quickAfter);
                    else mergedQuick.push(...quickAfter);
                }

                let trailing: typeof baseTrailing = [...baseTrailing];

                for (const it of trailingBefore) {
                    const target = trailing.findIndex(
                        (t) => t.key === (it.type != 'separator' ? it.placeBefore : undefined)
                    );
                    trailing.splice(target >= 0 ? target : trailing.length, 0, it);
                }

                const highlightIdx = trailing.findIndex((it) => it.key === 'highlightVariable');
                if (highlightIdx >= 0 && trailingExtras.length > 0) {
                    trailing.splice(highlightIdx + 1, 0, ...trailingExtras);
                } else {
                    trailing = [...trailing, ...trailingExtras];
                }

                const hidden = hiddenKeys;

                return (
                    <Ribbon
                        activeTab={activeTab}
                        onTabChange={setActiveTab}
                        tabs={visibleTabs}
                        items={withoutRibbonKeys(getRibbonItems(activeTab, unit), hidden)}
                        quickItems={withoutRibbonKeys(mergedQuick, hidden)}
                        trailingItems={withoutRibbonKeys(trailing, hidden)}
                        overflowItems={[]}
                        headerStatus={headerStatus}
                        formatState={formatState}
                        context={ribbonContext}
                    />
                );
            })()}

            <PasteOptionsButton
                state={pasteOptions}
                getAnchor={getPasteOptionsAnchor}
                onChoose={(type) => pasteOptionsPluginRef.current?.choose(type)}
            />

            <ContextMenu
                state={contextMenuState}
                onClose={() => setContextMenuState(null)}
                toolbarItems={withoutRibbonKeys(getMiniToolbarItems(), hiddenKeys)}
                menuItems={withoutRibbonKeys(getContextMenuItems(formatState), hiddenKeys)}
                context={ribbonContext}
                formatState={formatState}
            />

            <div className="kvmb-ae-body">
                <div
                    className={`kvmb-ae-canvas${isPrintLayout ? '' : ' kvmb-ae-canvas-flow'}${showPageBreaks ? ' kvmb-ae-show-breaks' : ''}`}
                    ref={canvasRef}
                    onScroll={onCanvasScroll}
                >
                    <div
                        className="kvmb-ae-zoom"
                        style={{
                            width: (metrics.pageWidthPx + commentsMarginPx) * zoom,
                            height: canvasHeightPx * zoom,
                        }}
                    >
                        <div
                            ref={docRef}
                            className="kvmb-ae-doc"
                            style={{
                                width: metrics.pageWidthPx,
                                height: canvasHeightPx,
                                transform: zoom == 1 ? undefined : `scale(${zoom})`,
                            }}
                            onMouseDown={(event) => {
                                if (event.detail < 2) return;
                                if ((event.target as Element).closest('.kvmb-ae-running-zone')) return;
                                if (runningBandAt(event.clientX, event.clientY)) event.preventDefault();
                            }}
                            onDoubleClick={(event) => {
                                if ((event.target as Element).closest('.kvmb-ae-running-zone')) return;

                                const band = runningBandAt(event.clientX, event.clientY);
                                if (!band) return;

                                event.preventDefault();
                                editRunning(band.slot, band.page);
                            }}
                        >
                            <PageChromeLayer
                                metrics={metrics}
                                pageCount={pageCount}
                                design={pageDesign}
                                watermarks={resolvedWatermarks}
                            />

                            {editingRunning && (
                                <>
                                    <div
                                        className="kvmb-ae-running-veil"
                                        onMouseDown={closeRunning}
                                    />
                                    <RunningEditor
                                        key={`${editingRunning}-${editingPage}`}
                                        slot={editingRunning}
                                        label={runningEditLabel(
                                            headerFooter,
                                            editingRunning,
                                            editingRule,
                                            pageCount
                                        )}
                                        initialHtml={
                                            editingRule
                                                ? editingRule[editingRunning] ?? ''
                                                : headerFooter[editingRunning]
                                        }
                                        format={DEFAULT_SEGMENT_FORMAT}
                                        zoneStyle={
                                            editingRunning == 'header'
                                                ? {
                                                      top: getPageTop(editingPage, metrics),
                                                      height: metrics.marginTopPx,
                                                  }
                                                : {
                                                      top:
                                                          getPageTop(editingPage, metrics) +
                                                          metrics.pageHeightPx -
                                                          metrics.marginBottomPx,
                                                      height: metrics.marginBottomPx,
                                                  }
                                        }
                                        columnStyle={
                                            editingRunning == 'header'
                                                ? {
                                                      left: metrics.marginLeftPx,
                                                      right: metrics.marginRightPx,
                                                      top: metrics.headerDistancePx,
                                                  }
                                                : {
                                                      left: metrics.marginLeftPx,
                                                      right: metrics.marginRightPx,
                                                      bottom: metrics.footerDistancePx,
                                                  }
                                        }
                                        onBundle={setRunningBundle}
                                        onSyncState={(runningEditor) => {
                                            setFormatState(getFormatState(runningEditor));
                                            setUnderlineState(readUnderlineAtSelection(runningEditor));
                                        }}
                                        onChange={(html, slot) =>
                                            applyHeaderFooter((prev) =>
                                                setRunningAt(prev, slot, editingPage, pageCount, html)
                                            )
                                        }
                                        onHeight={applyLiveRunningHeight}
                                        onExit={closeRunning}
                                        onBackgroundPointerDown={() => {
                                            setSelectedFloatingId(null);
                                            setEditingFloatingId(null);
                                        }}
                                        overlay={
                                            <FloatingObjectLayer
                                                objects={objectsIn(
                                                    floatingObjects,
                                                    editingRunning,
                                                    editingRule?.id ?? null
                                                )}
                                                container={editingRunning}
                                                format={DEFAULT_SEGMENT_FORMAT}
                                                selectedId={selectedFloatingId}
                                                editingId={editingFloatingId}
                                                onSelect={setSelectedFloatingId}
                                                onEdit={setEditingFloatingId}
                                                onChange={changeFloatingObject}
                                                onDelete={deleteFloatingObject}
                                                onBundle={setFloatingBundle}
                                                onSyncState={(boxEditor) => {
                                                    setFormatState(getFormatState(boxEditor));
                                                    setUnderlineState(
                                                        readUnderlineAtSelection(boxEditor)
                                                    );
                                                }}
                                            />
                                        }
                                    />
                                </>
                            )}

                            <div
                                ref={attachEditor}
                                className={`kvmb-ae-content${
                                    editingRunning ? ' kvmb-ae-content-dim' : ''
                                }${showVariableHighlight ? ' kvmb-ae-variable-highlight' : ''}`}
                                role="textbox"
                                aria-multiline
                                aria-label="Template content"
                                style={{
                                    minHeight: documentHeightPx,
                                    paddingTop: metrics.marginTopPx,
                                    paddingRight: metrics.marginRightPx,
                                    paddingBottom: metrics.marginBottomPx,
                                    paddingLeft: metrics.marginLeftPx,
                                }}
                                onContextMenu={(event) => {
                                    event.preventDefault();
                                    setContextMenuState({ x: event.clientX, y: event.clientY });
                                }}
                            />

                            <PageFrameLayer
                                metrics={metrics}
                                pageCount={pageCount}
                                showGuides={showMarginGuides}
                                headerFooter={headerFooter}
                                floatingObjects={floatingObjects}
                                design={pageDesign}
                                watermarks={resolvedWatermarks}
                                editingSlot={editingRunning}
                                editingPage={editingPage}
                                footnotesByPage={footnotesByPage}
                                onBandHeights={applyBandHeights}
                                onRunningHeights={applyRunningHeights}
                                onEditRunning={editRunning}
                            />
                        </div>

                        {showCommentsMargin && (
                            <div
                                className="kvmb-ae-comment-margin-zoom"
                                style={{ transform: zoom == 1 ? undefined : `scale(${zoom})` }}
                            >
                                <CommentMargin
                                    comments={references.comments}
                                    anchorRef={docRef}
                                    left={metrics.pageWidthPx}
                                    activeCommentId={activeCommentId}
                                    onActivate={setActiveCommentId}
                                    onReply={references.addReply}
                                    onResolve={references.removeComment}
                                    onReveal={references.revealComment}
                                    currentUserEmail={author?.email ?? ''}
                                    layoutVersion={layoutVersion}
                                />
                            </div>
                        )}
                    </div>
                </div>

                {hasVariablesPanel &&
                    isVariablesPanelOpen &&
                    (variablesSource ? (
                        <VariablesPanelView
                            {...variablesSource}
                            counts={variableCounts}
                            onInsert={insertVariable}
                            blockReason={variableBlockReasonAtCaret}
                            onClose={() => showVariablesPanel(false)}
                        />
                    ) : (
                        <VariablesPanelView
                            variables={NO_VARIABLES}
                            counts={variableCounts}
                            onInsert={insertVariable}
                            blockReason={variableBlockReasonAtCaret}
                            onClose={() => showVariablesPanel(false)}
                        />
                    ))}

                {sidePanel}

                {isFindReplacePanelOpen && (
                    <FindReplacePanel
                        handlers={findHandlers}
                        matchCount={findState.matchCount}
                        currentMatch={findState.currentMatch}
                        onClose={() => {
                            setIsFindReplacePanelOpen(false);
                            liveEditor(bundle)?.focus();
                        }}
                    />
                )}
            </div>

            <StatusBar
                currentPage={currentPage}
                pageCount={pageCount}
                paginated
                overflowCount={overflowCount}
                pageSetup={pageSetup}
                unit={unit}
                onUnitChange={setUnit}
                onOpenPageSetup={() => setOpenDialog('pageSetup')}
                zoom={zoom}
                onZoomChange={applyZoom}
            />

            {openDialog == 'link' && (
                <InsertLinkDialog
                    opened
                    onClose={closeDialog}
                    initialText={selectedText}
                    onSubmit={({ url, displayText, title }) =>
                        editor && insertLink(editor, url, title, displayText || undefined)
                    }
                />
            )}

            {openDialog == 'table' && (
                <InsertTableDialog
                    opened
                    onClose={closeDialog}
                    onSubmit={({ rows, columns }) => editor && insertTable(editor, columns, rows)}
                />
            )}

            {openDialog == 'imageUrl' && (
                <TextPromptDialog
                    opened
                    onClose={closeDialog}
                    title="Insert image from URL"
                    label="Image URL"
                    placeholder="https://example.com/image.png"
                    confirmLabel="Insert"
                    onSubmit={(url) => editor && insertImage(editor, url)}
                />
            )}

            {openDialog == 'altText' && (
                <TextPromptDialog
                    opened
                    onClose={closeDialog}
                    title="Image alt text"
                    label="Alternative text"
                    placeholder="Describe the image"
                    onSubmit={(text) => editor && setImageAltText(editor, text)}
                />
            )}

            {openDialog == 'tableTitle' && (
                <TextPromptDialog
                    opened
                    onClose={closeDialog}
                    title="Table title"
                    label="Title"
                    placeholder="Table caption"
                    initialValue={editor ? readTableTitle(editor) : ''}
                    onSubmit={(title) => editor && setTableTitle(editor, title)}
                />
            )}

            {openDialog == 'startNumber' && (
                <ListStartNumberDialog
                    opened
                    onClose={closeDialog}
                    info={listStart}
                    onSubmit={(numbers) => editor && setListStart(editor, numbers)}
                />
            )}

            {openDialog == 'listMarkerStyle' && editor && markerStylistTarget.scheme && (
                <ListMarkerStylist
                    opened
                    onClose={closeDialog}
                    level={markerStylistTarget.level}
                    initial={markerStylistTarget.initial}
                    scheme={markerStylistTarget.scheme}
                    listCount={markerStylistTarget.listCount}
                    paragraphStyle={markerStylistTarget.paragraphStyle}
                    onApply={(style, scope) =>
                        setListLevelStyle(editor, markerStylistTarget.level, style, scope)
                    }
                    onReset={(scope) =>
                        resetListLevelStyle(editor, markerStylistTarget.level, scope)
                    }
                />
            )}

            {openDialog == 'footnote' && (
                <NotePromptDialog
                    opened
                    onClose={closeDialog}
                    title="Insert footnote"
                    label={`Footnote #${references.footnotes.length + 1}`}
                    placeholder="Footnote text"
                    confirmLabel="Insert"
                    onSubmit={references.insertFootnote}
                />
            )}

            {openDialog == 'comment' && (
                <NotePromptDialog
                    opened
                    onClose={closeDialog}
                    title="New comment"
                    label="Comment"
                    placeholder="Type your comment"
                    confirmLabel="Add comment"
                    onSubmit={(text) => {
                        const result = references.addComment(text);
                        if (result.error) {
                            notifications.show({
                                title: 'Comment not added',
                                message: result.error,
                                color: 'yellow',
                            });
                        } else {
                            setIsCommentsPanelOpen(true);
                            setLayoutVersion((v) => v + 1);
                            setActiveCommentId(result.id);
                        }
                    }}
                />
            )}

            {openDialog == 'tableOfContents' && (
                <TableOfContentsDialog
                    opened
                    onClose={closeDialog}
                    pageCount={pageCount}
                    currentPage={
                        pageOfNode(contentDivRef.current && findToc(contentDivRef.current)) ||
                        currentPage
                    }
                    initialTitle={
                        contentDivRef.current ? readTocTitle(contentDivRef.current) : DEFAULT_TOC_TITLE
                    }
                    initialStyle={
                        contentDivRef.current ? readTocStyle(contentDivRef.current) : undefined
                    }
                    onSubmit={(placement) => void applyToc(placement)}
                />
            )}

            {openDialog == 'html' && (
                <HtmlSourceDialog
                    opened
                    onClose={closeDialog}
                    html={htmlSource}
                    onApply={setHtml}
                />
            )}

            {openDialog == 'mapVariable' && (
                <MapVariableDialog
                    opened
                    onClose={() => {
                        paintMatchHighlight(null);
                        closeDialog();
                    }}
                    selectedText={mappingText}
                    matches={mappingMatches}
                    onGoToMatch={goToMappingMatch}
                    onApply={replaceMappingMatch}
                    onApplyAll={(variable) => insertVariableEverywhere(variable, mappingText)}
                    blockReason={variableBlockReasonAtCaret}
                    source={variablesSource}
                />
            )}

            {openDialog == 'shortcuts' && <ShortcutsDialog opened onClose={closeDialog} />}

            {openDialog == 'pageSetup' && (
                <PageSetupDialog
                    opened
                    onClose={closeDialog}
                    setup={pageSetup}
                    unit={unit}
                    onSubmit={applyPageSetup}
                />
            )}

            {openDialog == 'watermark' && (
                <WatermarkDialog
                    opened
                    onClose={closeDialog}
                    design={pageDesign}
                    metrics={metrics}
                    pageCount={pageCount}
                    currentPage={currentPage}
                    onSubmit={(watermarks) => applyPageDesign({ watermarks })}
                />
            )}

            {openDialog == 'runningPages' && (
                <RunningPagesDialog
                    opened
                    onClose={closeDialog}
                    headerFooter={headerFooter}
                    pageCount={pageCount}
                    currentPage={currentPage}
                    pageSetup={pageSetup}
                    unit={unit}
                    onSubmit={(rules, copied, distances) => {
                        if (readOnlyRef.current) return;

                        applyRunningRules(rules, copied);
                        applyPageSetup(distances);
                    }}
                />
            )}

            {openDialog == 'pageNumbers' && (
                <PageNumberDialog
                    opened
                    onClose={closeDialog}
                    numbering={headerFooter.numbering}
                    placement={detectPlacement(headerFooter)}
                    pageSetup={pageSetup}
                    pageCount={pageCount}
                    onSubmit={applyNumbering}
                />
            )}

            {openDialog == 'pageBorders' && (
                <PageBordersDialog
                    opened
                    onClose={closeDialog}
                    design={pageDesign}
                    metrics={metrics}
                    onSubmit={(border) => applyPageDesign({ border })}
                />
            )}

            {openDialog == 'tableBorders' && (
                <TableBordersDialog
                    opened
                    onClose={closeDialog}
                    border={tableBorder}
                    onSubmit={({ operation, ...next }) => {
                        const editor = liveEditor(activeBundle);
                        if (!editor) return;

                        setTableBorderState(next);

                        if (applyTableBorders(editor, next, operation as BorderOperations) == 'unchanged') {
                            notifications.show({
                                color: 'gray',
                                message: 'Nothing changed. Those edges already have this border.',
                            });
                        }
                    }}
                />
            )}

            {importDialogOpen && (
                <Modal
                    opened={importDialogOpen}
                    onClose={() => {
                        setImportDialogOpen(false);
                        setImportFile(null);
                        setImportMode('replace');
                    }}
                    title="Import Word document"
                    centered
                    size="lg"
                >
                    <Stack gap="md">
                        <Text size="sm" c="dimmed">
                            All Word formatting, page settings, and visual elements carry over exactly as they appear.
                            Page numbers automatically convert to {'{{page}}'} and {'{{pages}}'} to match this editor&apos;s pagination.
                        </Text>

                        {(!importHeaderFooter || !importComments) && (
                            <Text size="sm" c="dimmed">
                                {importHeaderFooter
                                    ? 'Comments'
                                    : importComments
                                      ? 'Headers and footers'
                                      : 'Headers, footers and comments'}{' '}
                                in the Word file are not imported; they are removed.
                            </Text>
                        )}

                        <Stack gap="xs">
                            <Text fw={500} size="sm">Word file</Text>
                            <Group gap={0}>
                                <FileInput
                                    placeholder="Select a .docx file"
                                    accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                                    value={importFile}
                                    onChange={setImportFile}
                                    style={{ flex: 1 }}
                                />
                                {importFile && (
                                    <ActionIcon
                                        onClick={() => setImportFile(null)}
                                        variant="subtle"
                                        color="gray"
                                    >
                                        <IconX size={18} />
                                    </ActionIcon>
                                )}
                            </Group>
                        </Stack>

                        <Stack gap="xs">
                            <Text fw={500} size="sm">Where it goes</Text>
                            <Radio.Group value={importMode} onChange={(val) => setImportMode(val as 'insert' | 'replace')}>
                                <Stack gap="xs">
                                <Radio value="insert" label="Insert at the cursor, keeping what is already there" />
                                <Radio
                                    value="replace"
                                    label="Replace the whole template content"
                                    disabled={!allowImportReplace}
                                />
                                </Stack>
                            </Radio.Group>
                        </Stack>

                        <Group justify="flex-end" gap="sm">
                            <Button
                                variant="default"
                                onClick={() => {
                                    setImportDialogOpen(false);
                                    setImportFile(null);
                                    setImportMode('replace');
                                }}
                            >
                                Cancel
                            </Button>
                            <Button
                                onClick={() => {
                                    if (!importFile) return;
                                    if (importMode === 'replace' && contentDivRef.current?.textContent?.trim()) {
                                        modals.openConfirmModal({
                                            title: 'Replace this document?',
                                            children: `Importing "${importFile.name}" replaces everything in this template, including its page size and margins. This cannot be undone.`,
                                            labels: { confirm: 'Replace', cancel: 'Cancel' },
                                            confirmProps: { color: 'red' },
                                            onConfirm: () => {
                                                void runImport(importFile, 'replace');
                                            },
                                        });
                                    } else {
                                        void runImport(importFile, importMode);
                                    }
                                }}
                                disabled={!importFile}
                                loading={isImportingWord}
                            >
                                Import
                            </Button>
                        </Group>
                    </Stack>
                </Modal>
            )}
        </div>
    );
});

export default AdvancedEditor;
