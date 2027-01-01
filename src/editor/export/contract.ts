/*
 * The export contract: the vocabulary a backend service may depend on, and the
 * shapes the export API hands back.
 *
 * The vocabulary every class name and data attribute a
 * backend service is allowed to depend on. Nothing here is for styling — these
 * are identifiers, and the PDF and DOCX adapters both resolve elements through
 * them rather than through editor CSS.
 *
 * Changing a value in this file is a breaking change to the contract. Bump
 * EXPORT_VERSION when you do.
 */

export const EXPORT_VERSION = '1';

/** Semantic class names. */
export const CLS = {
    body: 'document-export',
    document: 'document',
    section: 'document-section',
    header: 'document-header',
    footer: 'document-footer',
    content: 'document-content',
    page: 'document-page',
    pageBreak: 'document-page-break',

    paragraph: 'document-paragraph',
    heading: 'document-heading',
    image: 'document-image',

    table: 'document-table',
    tableHeader: 'document-table-header',
    tableBody: 'document-table-body',
    tableRow: 'document-table-row',
    tableCell: 'document-table-cell',

    list: 'document-list',
    listItem: 'document-list-item',

    variable: 'document-variable',

    trackInsert: 'document-track-insert',
    trackDelete: 'document-track-delete',
    trackFormat: 'document-track-format',

    footnoteReference: 'document-footnote-reference',
    footnotes: 'document-footnotes',
    footnote: 'document-footnote',

    pageNumber: 'document-page-number',

    toc: 'document-toc',
    tocEntry: 'document-toc-entry',
} as const;

/** Data attributes. Values are always strings; numbers are decimal, no units. */
export const ATTR = {
    exportVersion: 'data-export-version',
    documentId: 'data-document-id',
    generatedAt: 'data-generated-at',

    sectionId: 'data-section-id',
    region: 'data-region',

    pageSize: 'data-page-size',
    orientation: 'data-orientation',
    /** Page and margin geometry, in twips — the unit OOXML stores natively. */
    pageWidth: 'data-page-width',
    pageHeight: 'data-page-height',
    marginTop: 'data-margin-top',
    marginRight: 'data-margin-right',
    marginBottom: 'data-margin-bottom',
    marginLeft: 'data-margin-left',
    headerDistance: 'data-header-distance',
    footerDistance: 'data-footer-distance',

    headerType: 'data-header-type',
    footerType: 'data-footer-type',

    pageIndex: 'data-page-index',
    breakType: 'data-break-type',

    variableId: 'data-variable-id',
    variableName: 'data-variable-name',
    variableType: 'data-variable-type',

    changeId: 'data-change-id',
    changeType: 'data-change-type',
    author: 'data-author',
    authorName: 'data-author-name',
    changeDate: 'data-change-date',

    footnoteId: 'data-footnote-id',
    footnoteIndex: 'data-footnote-index',

    pageNumberType: 'data-page-number-type',
    numberFormat: 'data-format',

    rowIndex: 'data-row-index',
    columnIndex: 'data-column-index',
    rowSpan: 'data-row-span',
    columnSpan: 'data-column-span',
    repeatHeader: 'data-repeat-header',

    listType: 'data-list-type',
    listLevel: 'data-list-level',

    tocLevel: 'data-toc-level',
} as const;

/** Running-region variants a section may carry. Maps to docx.js header types. */
export type RunningVariant = 'default' | 'first' | 'even';

/** Page-number field kinds. `current`/`total` are the only two Word can field. */
export type PageNumberType = 'current' | 'total';

/**
 * Number formats. `decimal` and the roman/alpha pair are what both OOXML
 * (w:numFmt) and CSS counter-style can express; anything else is rejected at
 * the serializer rather than emitted and silently mis-rendered.
 */
export type PageNumberFormat =
    | 'decimal'
    | 'upperRoman'
    | 'lowerRoman'
    | 'upperLetter'
    | 'lowerLetter';

export type TrackChangesMode = 'accepted' | 'rejected' | 'preserve';

export type ExportMode = 'canonical-html' | 'pdf' | 'docx';


export interface DocumentExportOptions {
    mode: ExportMode;
    /** Identifies the document in the artifact's metadata. */
    documentId?: string;
    title?: string;

    includeHeader?: boolean;
    includeFooter?: boolean;
    includeFootnotes?: boolean;
    includeVariables?: boolean;
    includeComments?: boolean;

    /** What to do with tracked changes. Defaults to `accepted`. */
    trackChanges?: TrackChangesMode;

    /**
     * Emit the author's explicit page breaks as `.document-page-break`. Automatic
     * page boundaries are never emitted: they belong to the renderer, not the
     * contract.
     */
    preserveExplicitPages?: boolean;

    /** Inline the export stylesheet into <head>. Off for fragment exports. */
    includeStyles?: boolean;

    /** Extra stylesheets appended after the export sheet, e.g. a report theme. */
    css?: string[];
}

export interface ExportSectionMetadata {
    sectionId: string;
    pageSize: string;
    orientation: 'portrait' | 'landscape';
    /** Twips. */
    pageWidth: number;
    pageHeight: number;
    margins: { top: number; right: number; bottom: number; left: number };
    headerDistance: number;
    footerDistance: number;
    hasHeader: boolean;
    hasFooter: boolean;
    runningVariants: RunningVariant[];
}

export interface ExportVariableMetadata {
    id: string;
    name: string;
    type: string;
}

export interface ExportFootnoteMetadata {
    id: string;
    index: number;
    text: string;
}

export interface ExportChangeMetadata {
    id: string;
    type: 'insert' | 'delete';
    author: string;
    authorName: string;
}

export interface DocumentExportMetadata {
    documentId?: string;
    title?: string;
    generatedAt: string;
    /** Page count the editor last laid out. Advisory: the renderer repaginates. */
    pageCount?: number;
    sections: ExportSectionMetadata[];
    variables: ExportVariableMetadata[];
    footnotes: ExportFootnoteMetadata[];
    changes: ExportChangeMetadata[];
    pageNumberFormats: PageNumberFormat[];
    /** Editor features that could not be represented, named for the caller. */
    unsupported: string[];
}

export interface DocumentExportArtifact {
    version: string;
    /** Complete, self-contained canonical HTML document. */
    html: string;
    metadata: DocumentExportMetadata;
}

/** The parts an adapter may want separately. Gotenberg needs its own two files. */
export interface DocumentExportParts {
    /** `.document-content` inner HTML only. */
    content: string;
    /** `.document-header` inner HTML, or '' when absent. */
    header: string;
    /** `.document-footer` inner HTML, or '' when absent. */
    footer: string;
    /** Page 1's header when the section carries the `first` variant ('' prints none there). */
    firstHeader?: string;
    /** Page 1's footer when the section carries the `first` variant ('' prints none there). */
    firstFooter?: string;
    /** `.document-footnotes` inner HTML, or '' when absent. */
    footnotes: string;
    styles: string;
}
