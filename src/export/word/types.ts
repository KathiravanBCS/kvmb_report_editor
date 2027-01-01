/** The HTML to .docx request. */

/** Word's Page Borders, as the section applies them. */
export interface GenerateDocxPageBorders {
  style?: string;
  color?: string;
  /** Line width in points. Word clamps to 0.25–6pt. */
  width?: number;
  /** Gap in points between the border and what it is measured from. */
  offset?: number;
  edges?: { top?: boolean; right?: boolean; bottom?: boolean; left?: boolean };
  display?: 'allPages' | 'firstPage' | 'notFirstPage';
  offsetFrom?: 'page' | 'text';
}

/**
 * A watermark, written as Word's own on each page div whose `data-watermark` is its index.
 * For text, the box is the advance width by the font's line height, which Word fills.
 */
export interface GenerateDocxWatermark {
  kind: 'text' | 'image';
  text?: string;
  fontFamily?: string;
  color?: string;
  semitransparent?: boolean;
  layout?: 'diagonal' | 'horizontal';
  imageUrl?: string;
  washout?: boolean;
  widthPt: number;
  heightPt?: number;
}

/**
 * `standard` lets Word grow lines and repaginate. `page-fidelity` pins line
 * heights and disables widow control so the editor's pagination survives —
 * exact line boxes clip taller content, so it is opt-in.
 */
export type DocxExportMode = 'standard' | 'page-fidelity';

export interface GenerateDocxOptions {
  fileName?: string;
  /** Defaults to 'standard'. See DocxExportMode. */
  exportMode?: DocxExportMode;
  pageSize?: 'A4' | 'LETTER';
  orientation?: 'portrait' | 'landscape';
  /** Exact page size as CSS lengths; sent together they replace the A4/Letter presets. */
  pageWidth?: string;
  pageHeight?: string;
  margins?: {
    top?: string;
    right?: string;
    bottom?: string;
    left?: string;
  };
  /** Used when `margins` is absent: 'normal' | 'narrow' | 'wide', or a CSS length. */
  marginPreset?: string;
  defaultFont?: string;
  defaultFontSizePt?: number;
  /** Tighter Word-only spacing. The templates rely on the CSS spacing, so this stays false. */
  compact?: boolean;
  paraSpacingAfterPt?: number;
  flatMargins?: boolean;
  headerDistance?: string;
  footerDistance?: string;
  pageBorders?: GenerateDocxPageBorders;
  /** Document background colour. Word supports one for the whole document. */
  pageBackground?: string;
  watermarks?: GenerateDocxWatermark[];
  /**
   * The report templates' own look: orange `<th>` fill, opaque cells, floating
   * letterhead. Defaults to true; false for documents that come out as authored.
   */
  templateTheme?: boolean;
  pageClass?: string;
  pageNumberStart?: number;
  includeWarnings?: boolean;
  debug?: boolean;
}

export interface GenerateDocxRequest {
  html: string;
  /** Extra stylesheets, applied after the template sheet. */
  css?: string[];
  options?: GenerateDocxOptions;
}

/** Turns a request into a .docx file. */
export type GenerateDocx = (request: GenerateDocxRequest) => Promise<Blob>;
