/** Types for the HTML to .docx engine (html-to-docx.js). */

/** A resolved declaration block: CSS property name → computed value. */
export type ComputedStyle = Record<string, string>;

export class CSSEngine {
  constructor();
  /** Parse a stylesheet and add it to the cascade. Later sheets win ties. */
  addSheet(cssText: string): void;
  getComputedStyle(el: Element): ComputedStyle;
  getPseudoStyle(el: Element, pseudo: 'before' | 'after'): ComputedStyle;
}

/** Bytes + MIME for one image, as returned by the injected loader. */
export interface LoadedImageBytes {
  data: Uint8Array;
  mime: string;
}

/** The four page margins. Any side left out falls back to `preset`. */
export interface MarginBox {
  top?: string | number;
  right?: string | number;
  bottom?: string | number;
  left?: string | number;
  /** 'normal' | 'narrow' | 'wide', a CSS length, or twips. */
  preset?: string | number;
}

/** Word's Page Borders, as the section applies them. */
export interface PageBordersSpec {
  style?: string;
  color?: string;
  /** Line width in points. Word clamps to 0.25-6pt. */
  width?: number;
  /** Gap in points between the border and what it is measured from. */
  offset?: number;
  edges?: { top?: boolean; right?: boolean; bottom?: boolean; left?: boolean };
  display?: 'allPages' | 'firstPage' | 'notFirstPage';
  offsetFrom?: 'page' | 'text';
}

/**
 * A watermark, drawn as Word's own on each page div whose `data-watermark` is its index. For
 * text, the box is the advance width by the font's line height; a picture keeps its aspect.
 */
export interface WatermarkSpec {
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

export interface RenderDocxOptions {
  defaultFont?: string;
  defaultFontSizePt?: number;
  /** 'a4_portrait' | 'a4_landscape' | 'letter_portrait' | 'letter_landscape' */
  pageSize?: string;
  /** Exact page size in twips, used instead of the A4/Letter presets. */
  pageSizeTwips?: { width: number; height: number } | null;
  /**
   * A single value margins all four sides and lets the header/footer clearance
   * grow the top and bottom; a MarginBox is used verbatim, as Word's own.
   */
  margins?: string | number | MarginBox;
  pageBorders?: PageBordersSpec | null;
  /** Document background colour (hex), overriding the page div's own. */
  pageBackground?: string | null;
  watermarks?: WatermarkSpec[] | null;
  /**
   * Report-template defaults: an orange `<th>` fill, an opaque fill on every
   * other cell, and the first header image drawn as a floating letterhead logo.
   * Off for generic documents, which must come out as authored.
   */
  templateTheme?: boolean;
  pageClass?: string;
  pageNumberStart?: number;
  compact?: boolean;
  /**
   * `page-fidelity` pins line heights (`w:lineRule="exact"`) and disables widow
   * control, so the caller's own pagination survives. Clips taller content.
   */
  exportMode?: 'standard' | 'page-fidelity';
  paraSpacingAfterPt?: number;
  flatMargins?: boolean;
  headerDistance?: string | number | null;
  footerDistance?: string | number | null;
  /**
   * Injected image loader. The engine performs no I/O of its own — the server
   * supplies this so SSRF checks, size caps, timeouts and caching all live in
   * ImageResolverService.
   */
  loadImage?: (src: string) => Promise<LoadedImageBytes | null>;
}

/**
 * Wrap an HTML fragment in a container element using the supplied Document.
 * Under Node this is a jsdom document; no browser globals are touched.
 */
export function parseHtml(html: string, doc: Document): Element;

/** Convert a prepared DOM + engine straight to .docx bytes. */
export function renderDocx(rootElement: Element, engine: CSSEngine, opts?: RenderDocxOptions): Promise<Uint8Array>;

/** Build the docx Document without packing it, for callers that pack themselves. */
export function exportDocxNode(rootElement: Element, engine: CSSEngine, opts?: RenderDocxOptions): Promise<unknown>;

export function cssColorToHex(val: string): string | null;
export function cssFontSizeToHalfPt(val: string, inheritedPt?: number): number | null;
export function cssLengthToTwips(val: string, inheritedPt?: number): number | null;

export function computeListNumbering(root: Element, engine: CSSEngine): Map<Element, string>;
export function computeCounterState(
  root: Element,
  engine: Pick<CSSEngine, 'getComputedStyle'>,
): Map<Element, Array<Record<string, number>>>;
export function formatCounterValue(value: number, style?: string): string;
export function renderContentValue(
  content: string,
  el: Element | null,
  scopes?: Array<Record<string, number>>,
  opts?: { counters?: boolean },
): string | null;
