// Advanced Template Editor; hosts persist HTML, page geometry, and page design to restore layout.
export { default as AdvancedEditor } from './AdvancedEditor';
export type { AdvancedEditorHandle, AdvancedEditorProps, EditorExtensions, ExportedWord, ExportWordOptions, PdfDocumentOptions } from './AdvancedEditor';
export type { VariablesSource } from './VariablesPanel';
export { NewVariablePanel } from './NewVariablePanel';

// Layout dimensions and margins; hosts persist to restore template layout.
export { DEFAULT_PAGE_SETUP, parsePageSetup, serializePageSetup } from './pagination/pageGeometry';
export {
    EMPTY_HEADER_FOOTER,
    mapRunning,
    parseHeaderFooter,
    runningHtmls,
    serializeHeaderFooter,
} from './canvas/headerFooter';
export type { HeaderFooterState } from './canvas/headerFooter';
export { registerFonts } from './fontEmbedding';

// Floating objects: a layer of their own, persisted beside the running regions rather than inside
// them.
export { parseFloatingObjects, serializeFloatingObjects } from './floating/serialize';
export type { FloatingObject, FloatingTextBox } from './floating/model';
export type { PageSetup } from './pagination/pageGeometry';

// A host can keep a table at its number of rows; the ribbon greys what would add one.
export { setTableRowLock } from './tableRowLock';

// Hosts with their own orientation picker ask the same question the ribbon does.
export { confirmOrientationChange } from './confirmOrientation';

// Page styling (background, watermark, borders); persisted alongside layout.
export {
    DEFAULT_PAGE_DESIGN,
    parsePageDesign,
    serializePageDesign,
} from './canvas/pageDesign';
export type { PageDesign } from './canvas/pageDesign';

// Ribbon control model; hosts build their own controls for `extraTrailingItems`
export type { RibbonContext, RibbonItem, RibbonTabId } from './types';

// Body + running regions as the single `.page` the Word converter expects.
export { buildExportHtml } from './exportWord';
export { exportFileName } from './exportFileName';

// A canvas document ready to render: every sheet a whole page, and the page box it is laid out for.
export type { PdfDocument, PdfPageOptions } from './exportPdf';

// The canonical export contract: the boundary between this editor and every document-generation
// service.
export { ATTR as EXPORT_ATTR, CLS as EXPORT_CLS, EXPORT_VERSION, serializeDocument, serializeParts } from './export';
export type {
    DocumentExportArtifact,
    DocumentExportMetadata,
    DocumentExportOptions,
    DocumentExportParts,
    PageNumberFormat,
    TrackChangesMode,
} from './export';
