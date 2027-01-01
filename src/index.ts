export { ReportEditor } from './core/ReportEditor';
export type {
    ExportedFile,
    ExportFileOptions,
    ReportEditorFeature,
    ReportEditorHandle,
    ReportEditorProps,
} from './core/ReportEditor';
export { ReportEditorProvider } from './core/ReportEditorProvider';
export type { ReportEditorProviderProps } from './core/ReportEditorProvider';
export { fillVariables } from './core/document';
export type { ReportDocument, VariableValues } from './core/document';
export type { CreateVariableRequest, Variable, VariableType } from './features/variables/variables';

// The bare editor and its document model, for a host that wires files up itself.
// Advanced Template Editor; hosts persist HTML, page geometry, and page design to restore layout.
export { default as AdvancedEditor } from './core/AdvancedEditor';
export type { AdvancedEditorHandle, AdvancedEditorProps, EditorExtensions, ExportedWord, ExportWordOptions, PdfDocumentOptions } from './core/AdvancedEditor';
export type { VariablesSource } from './components/variables/VariablesPanel';
export { NewVariablePanel } from './components/variables/NewVariablePanel';

// Layout dimensions and margins; hosts persist to restore template layout.
export { DEFAULT_PAGE_SETUP, parsePageSetup, serializePageSetup } from './features/pagination/pageGeometry';
export {
    EMPTY_HEADER_FOOTER,
    mapRunning,
    parseHeaderFooter,
    runningHtmls,
    serializeHeaderFooter,
} from './features/header-footer/headerFooter';
export type { HeaderFooterState } from './features/header-footer/headerFooter';
export { registerFonts } from './features/fonts/fontEmbedding';

// Floating objects: a layer of their own, persisted beside the running regions rather than inside
// them.
export { parseFloatingObjects, serializeFloatingObjects } from './features/floating/serialize';
export type { FloatingObject, FloatingTextBox } from './features/floating/model';
export type { PageSetup } from './features/pagination/pageGeometry';

// A host can keep a table at its number of rows; the ribbon greys what would add one.
export { setTableRowLock } from './features/tables/tableRowLock';

// Hosts with their own orientation picker ask the same question the ribbon does.
export { confirmOrientationChange } from './components/dialogs/confirmOrientation';

// Page styling (background, watermark, borders); persisted alongside layout.
export {
    DEFAULT_PAGE_DESIGN,
    parsePageDesign,
    serializePageDesign,
} from './features/page-design/pageDesign';
export type { PageDesign } from './features/page-design/pageDesign';

// Ribbon control model; hosts build their own controls for `extraTrailingItems`
export type { RibbonContext, RibbonItem, RibbonTabId } from './core/editor.types';

// Body + running regions as the single `.page` the Word converter expects.
export { buildExportHtml } from './export/document/exportWord';
export { exportFileName } from './export/document/exportFileName';

// A canvas document ready to render: every sheet a whole page, and the page box it is laid out for.
export type { PdfDocument, PdfPageOptions } from './export/document/exportPdf';

// The canonical export contract: the boundary between this editor and every document-generation
// service.
export { ATTR as EXPORT_ATTR, CLS as EXPORT_CLS, EXPORT_VERSION, serializeDocument, serializeParts } from './export/document';
export type {
    DocumentExportArtifact,
    DocumentExportMetadata,
    DocumentExportOptions,
    DocumentExportParts,
    PageNumberFormat,
    TrackChangesMode,
} from './export/document';

export * from './export/word';
export * from './export/pdf';
export * from './export/excel';
