/**
 * html-to-docx.js
 * Convert HTML + external/inline CSS → .docx
 *
 * Applies full CSS cascade (selector specificity, inheritance, UA defaults,
 * inline styles) before converting each element to its docx equivalent.
 *
 * Requires: css-engine.js, named-colors.js, image-size.js (same directory)
 *
 * Runs in the browser and in Node: every platform dependency (the DOM and the
 * image loader) arrives through arguments or ctx. See ../renderRequest.ts.
 */

import { Document, Packer, Paragraph, TextRun, FootnoteReferenceRun, Table, TableRow, TableCell, ExternalHyperlink, BookmarkStart, BookmarkEnd, HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType, UnderlineType, SectionType, PageNumber, Header, Footer, Tab, TabStopType, TableLayoutType, TableOfContents, ImportedXmlComponent, convertMillimetersToTwip, VerticalAlign, ImageRun, LevelFormat, LevelSuffix, HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TextWrappingType, PageBorderDisplay, PageBorderOffsetFrom, PageOrientation, PageBreak, HeightRule } from 'docx';
import { CSSEngine, computeListNumbering, computeCounterState, formatCounterValue, renderContentValue } from './css-engine.js';
import { FLOATING_ATTR, ANCHOR_PARAGRAPH_SPACING, floatingParagraphs, floatingRuns } from './floating-objects.js';
import { resolveWatermark, watermarkParagraph } from './watermark.js';
import { NAMED_COLORS } from './named-colors.js';
import { intrinsicSizeOf } from './image-size.js';
import JSZip from 'jszip';

// Also re-exported so callers (e.g. TOC numbering in Template.tsx) can pull the
// cascade helpers from the same entry point as exportDocx.

// ─── Page / margin presets ────────────────────────────────────────────────────

const PAGE_SIZES = {
  letter_portrait: { width: 12240, height: 15840 },
  letter_landscape: { width: 15840, height: 12240 },
  a4_portrait:     { width: 11906, height: 16838 },
  a4_landscape:    { width: 16838, height: 11906 },
};
const MARGIN_PRESETS = { normal: 1440, narrow: 720, wide: 2160 };

/** One margin in twips, or null when the value names nothing parseable. */
function marginTwips(value) {
  if (typeof value === 'number' && isFinite(value)) return Math.round(value);
  if (typeof value === 'string') {
    if (MARGIN_PRESETS[value] !== undefined) return MARGIN_PRESETS[value];
    const twips = cssLengthToTwips(value);
    if (twips !== null) return twips;
  }
  return null;
}

function resolveMargin(margins) {
  return marginTwips(margins) ?? MARGIN_PRESETS.narrow;
}

/**
 * The four page margins in twips. A {top,right,bottom,left} object is taken
 * verbatim and marked exact, which suppresses the header/footer inflation
 * below: a caller naming four sides is describing Word's own geometry, where a
 * running region sits inside the margin rather than above it. A single value
 * keeps the legacy behaviour of one margin on all four sides.
 */
function resolveMarginBox(margins) {
  if (margins && typeof margins === 'object') {
    const fallback = marginTwips(margins.preset) ?? MARGIN_PRESETS.narrow;
    return {
      top:    marginTwips(margins.top)    ?? fallback,
      right:  marginTwips(margins.right)  ?? fallback,
      bottom: marginTwips(margins.bottom) ?? fallback,
      left:   marginTwips(margins.left)   ?? fallback,
      exact:  true,
    };
  }
  const m = resolveMargin(margins);
  return { top: m, right: m, bottom: m, left: m, exact: false };
}

const PAGE_BORDER_STYLES = {
  solid: BorderStyle.SINGLE,
  dashed: BorderStyle.DASHED,
  dotted: BorderStyle.DOTTED,
  double: BorderStyle.DOUBLE,
  groove: BorderStyle.THREE_D_ENGRAVE,
  ridge: BorderStyle.THREE_D_EMBOSS,
  inset: BorderStyle.INSET,
  outset: BorderStyle.OUTSET,
};

/**
 * Section page borders (Word's Page Borders), from {style,color,width (pt),
 * offset (pt), display, offsetFrom} plus the edges to draw. Returns null when
 * no edge is asked for, so the section keeps Word's default of none.
 */
function resolvePageBorders(spec) {
  if (!spec) return null;

  const edges = spec.edges ?? { top: true, right: true, bottom: true, left: true };
  if (!edges.top && !edges.right && !edges.bottom && !edges.left) return null;

  const style = PAGE_BORDER_STYLES[String(spec.style ?? 'solid').toLowerCase()] ?? BorderStyle.SINGLE;
  const color = (spec.color ? cssColorToHex(spec.color) : null) ?? '000000';
  // Word measures pgBorders in eighths of a point, and clamps to 0.25pt-6pt.
  const size = Math.max(2, Math.min(48, Math.round((Number(spec.width) || 0.5) * 8)));
  // `space` is a whole number of points, 0-31.
  const space = Math.max(0, Math.min(31, Math.round(Number(spec.offset) || 0)));
  const edge = { style, size, color, space };

  return {
    pageBorders: {
      display: spec.display ?? PageBorderDisplay.ALL_PAGES,
      offsetFrom: spec.offsetFrom === 'text' ? PageBorderOffsetFrom.TEXT : PageBorderOffsetFrom.PAGE,
    },
    ...(edges.top ? { pageBorderTop: edge } : {}),
    ...(edges.right ? { pageBorderRight: edge } : {}),
    ...(edges.bottom ? { pageBorderBottom: edge } : {}),
    ...(edges.left ? { pageBorderLeft: edge } : {}),
  };
}

// A page div's first-page header/footer, and the watermark index that page carries.
const RUNNING_FIRST = 'first';
const RUNNING_EVEN = 'even';
const FIRST_WATERMARK_ATTR = 'data-first-watermark';

// A page div's page numbering: the number its first page prints, and how numbers are written.
const PAGE_NUMBER_START_ATTR = 'data-page-number-start';
const PAGE_NUMBER_FORMAT_ATTR = 'data-page-number-format';
const PAGE_NUMBER_FORMATS = new Set(['decimal', 'lowerRoman', 'upperRoman', 'lowerLetter', 'upperLetter']);

/** The page numbering a page div asks of its section: { start?, formatType? }, empty when it asks nothing. */
function pageNumbering(pageEl) {
  const start = parseInt(pageEl?.getAttribute(PAGE_NUMBER_START_ATTR) ?? '', 10);
  const format = pageEl?.getAttribute(PAGE_NUMBER_FORMAT_ATTR);

  return {
    ...(Number.isInteger(start) && start >= 0 ? { start } : {}),
    // Decimal is kept too: a later section asking for it must reset an earlier section's format.
    ...(format && PAGE_NUMBER_FORMATS.has(format) ? { formatType: format } : {}),
  };
}

const PAGE_NUMBER_PLACEHOLDER = '{{kvmb_page_number}}';
const TOTAL_PAGES_PLACEHOLDER = '{{kvmb_total_pages}}';
// Capturing split, so the placeholders survive as their own parts.
const PAGE_FIELD_SPLIT_RE = /({{kvmb_page_number}}|{{kvmb_total_pages}})/;
const PAGE_FIELD_RE = /{{kvmb_(?:page_number|total_pages)}}/;

// ─── Header / footer clearance ────────────────────────────────────────────────
const HEADER_BODY_GAP = 360; // blank space between the header block and body text
const FOOTER_BODY_GAP = 360; // blank space between body text and the footer block
const HF_LINE_TWIPS   = 260; // approx rendered height of one header/footer line
const WORD_CELL_MARGIN = 108; // Word's own left/right cell margin (Normal Table), twips
const TABLE_AFTER_GAP = 240; // extra spacing after a table to avoid Word's "table is too close to the next paragraph" warning
const PARA_AFTER_PT   = 6;   // default minimum gap after body paragraphs / list items (see opts.paraSpacingAfterPt)

// ─── Theme ────────────────────────────────────────────────────────────────────
const ACCENT_ORANGE = 'E98C30';
const TOC_TITLE_HALF_PT = 44; // 22pt

// ─── Public API ───────────────────────────────────────────────────────────────

/**
 * Convert HTML + CSS string(s) to a .docx and trigger a browser download.
 *
 * @param {string}   html
 * @param {object}  [opts]
 * @param {string}   [opts.cssText='']           Raw CSS string applied when resolving class-based styles
 * @param {string}   [opts.defaultFont='Arial']
 * @param {number}   [opts.defaultFontSizePt=12]
 * @param {string}   [opts.pageSize='a4_landscape']   'letter_portrait' | 'letter_landscape' | 'a4_portrait' | 'a4_landscape'
 * @param {string|number} [opts.margins='narrow'] 'normal' | 'narrow' | 'wide', a CSS length ('10mm'), or twips
 * @param {string}   [opts.pageClass='page']    CSS class on div elements that mark page boundaries
 * @param {number}   [opts.paraSpacingAfterPt=6] Minimum gap (pt) after body paragraphs and list items
 * @param {boolean}  [opts.flatMargins=false]   Keep all four page margins exactly `margins`, reserving the
 *                                              letterhead's height inside the header instead of the top margin
 * @param {string|number} [opts.headerDistance] Page edge to header distance; defaults to the top margin
 * @param {string|number} [opts.footerDistance] Page edge to footer distance; defaults to the bottom margin
 * @param {object}   [opts.pageSizeTwips]      {width,height} in twips, used verbatim instead of the A4/Letter presets
 * @param {object}   [opts.pageBorders]        {display,offsetFrom,top,right,bottom,left} section page borders
 * @param {string}   [opts.pageBackground]     Document background colour (hex), overriding the page div's own
 * @param {object[]} [opts.watermarks]         Watermarks a page div names by index in data-watermark; see watermark.js
 * @param {boolean}  [opts.templateTheme=true] Report-template defaults: orange <th> fill, opaque cells, floating letterhead
 * @param {string}   [opts.filename='document.docx']
 * @returns {Promise<Blob>}
 */
/**
 * Node.js / SSR variant — accepts an already-parsed DOM element.
 * Pass a pre-configured CSSEngine with sheets already loaded.
 */
async function exportDocxNode(rootElement, engine, opts = {}) {
  return buildDocx(rootElement, engine, opts);
}

/** Convert a prepared DOM + engine straight to a .docx Buffer. */
async function renderDocx(rootElement, engine, opts = {}) {
  const doc = await buildDocx(rootElement, engine, opts);
  return slimSectionBreaks(new Uint8Array(await Packer.toArrayBuffer(doc)));
}

/**
 * The docx library carries each section's properties in an extra empty paragraph at the section's end, in
 * Word's default size: a line tall. A page the section fills to the bottom (a cover) pushes that line onto a
 * page of its own, so it is made one point high.
 */
async function slimSectionBreaks(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file('word/document.xml')?.async('string');
  if (!xml || !xml.includes('<w:p><w:pPr><w:sectPr')) return buffer;

  const slim = '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>';
  zip.file('word/document.xml', xml.split('<w:p><w:pPr><w:sectPr').join(`<w:p><w:pPr>${slim}<w:sectPr`));

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// ─── Core builder ─────────────────────────────────────────────────────────────

async function buildDocx(root, engine, opts) {
  const {
    defaultFont       = 'Calibri',
    defaultFontSizePt = 12,
    pageSize          = 'a4_landscape',
    margins           = 'narrow',
    pageClass         = 'page',
    pageNumberStart   = 1,
    // Word-only compaction: tighten line spacing and paragraph margins in the
    // generated .docx so more content fits per page (a long paragraph is less
    // likely to overflow onto the next page). Does NOT touch the source CSS, so
    // the on-screen editor / Preview / PDF are unaffected. See resolveSpacing.
    compact           = true,
    // Minimum gap after body paragraphs / list items. Template CSS margins are
    // often too tight once Word re-flows the text, so this raises them to a
    // floor. Word-only: the source CSS is untouched. 0 disables it.
    paraSpacingAfterPt = PARA_AFTER_PT,
    flatMargins        = false,
    headerDistance     = null,
    footerDistance     = null,
    // Exact page size in twips. Set by callers that know their own geometry
    // (the advanced editor); without it the A4/Letter presets decide.
    pageSizeTwips      = null,
    pageBorders        = null,
    pageBackground     = null,
    watermarks         = [],
    // The report templates' own look: an orange <th> fill, an opaque fill on
    // every other cell, and the first header image drawn as a floating
    // letterhead logo. Off for generic documents, which must come out as
    // authored.
    templateTheme      = true,
    // 'page-fidelity' pins line heights and disables widow control so the
    // caller's own pagination survives. See resolveSpacing / paginationProps.
    exportMode         = 'standard',
    // Injected image loader: (src) => Promise<{ data: Buffer, mime } | null>.
    // Supplied by the server so the converter itself performs no I/O — see
    // ImageResolverService for the SSRF/size/timeout controls behind it.
    loadImage          = null,
  } = opts;

  const mb = resolveMarginBox(margins);
  const m = mb.left;   // legacy single-margin callers; content-width maths below
  const headerGap = headerDistance != null ? resolveMargin(headerDistance) : mb.top;
  const footerGap = footerDistance != null ? resolveMargin(footerDistance) : mb.bottom;

  const exactPage =
    pageSizeTwips && pageSizeTwips.width > 0 && pageSizeTwips.height > 0
      ? { width: Math.round(pageSizeTwips.width), height: Math.round(pageSizeTwips.height) }
      : null;

  const sectionBorders = resolvePageBorders(pageBorders);
  // Word applies "first page" and "all but the first" to the first page of every section, so
  // only the document's first section keeps that choice; a later section is all later pages.
  const sectionBordersFor = (isFirstSection) => {
    const display = sectionBorders?.pageBorders.display;
    if (!sectionBorders || isFirstSection || display === PageBorderDisplay.ALL_PAGES) return sectionBorders;
    if (display === PageBorderDisplay.FIRST_PAGE) return null;
    return { ...sectionBorders, pageBorders: { ...sectionBorders.pageBorders, display: PageBorderDisplay.ALL_PAGES } };
  };

  // Simulate CSS counters once over the whole document so list markers are
  // correct across page/section boundaries (mid-document counter-set continues).
  const listMarkers = computeListNumbering(root, engine);

  // The advanced editor numbers its lists itself and writes each item's marker
  // as a CSS string (`list-style-type: "1.1.3 "`). That text is authoritative:
  // the editor runs one outline across many separate <ol>s, which no per-list
  // count reproduces, so it is printed exactly as the editor shows it.
  // An outline the editor stored a definition for becomes a real Word list, so
  // its items must NOT also carry the marker as text — see registerOutlineNumbering.
  for (const list of root.querySelectorAll('ol[data-editing-info]')) {
    if (!readOutlineScheme(list)) continue;
    for (const li of list.querySelectorAll('li')) li.__kvmbOutlineItem = true;
  }

  const editorMarkers = new WeakSet();
  for (const li of root.querySelectorAll('li')) {
    if (listMarkers.has(li) || li.__kvmbOutlineItem) continue;
    const text = cssStringListMarker(li);
    if (text === null) continue;
    listMarkers.set(li, text);
    editorMarkers.add(li);
  }

  // Full counter state at every element, for the numbering the templates print
  // through ::before content (section/clause/phase/term numbers, table row Sl.
  // No.) rather than through list markers. Same one-pass-over-the-document
  // reason as above: the counters run continuously across page boundaries.
  const counterState = computeCounterState(root, engine);

  // TOC: replace frontend .toc-link rows with native Word TOC field fed by
  // hidden TC fields at target headings. Word recomputes entry list and page
  // numbers after pagination, unlike static .page-index or PAGEREF fields.
  const tocTargetIds = new Set();
  const tocTargets = new Map(); // heading id → { title, level (0-based) }
  const tocEntries = [];        // cached TOC rows, in .toc-link document order
  root.querySelectorAll('.toc-link[href^="#"]').forEach(a => {
    const id = (a.getAttribute('href') || '').slice(1);
    if (!id || tocTargets.has(id)) return;
    tocTargetIds.add(id);
    const explicit = parseInt(a.getAttribute('data-toc-level'), 10); // 1-based, optional
    const target = root.querySelector(`[id="${id}"]`);
    const level = Math.max(0, Math.min(5, !isNaN(explicit) ? explicit - 1 : deriveOutlineLevel(target, listMarkers)));
    const title = (a.querySelector('.toc-title')?.textContent ?? a.textContent ?? '').trim();
    // The number and the page sit in the row, outside the link, each in its own
    // column (see the editor's toc/model.ts rowHtml) — so both are read from the
    // row rather than from the <a>.
    const row = a.closest('.kvmb-ae-toc-row') ?? a.parentElement;
    const marker = (row?.querySelector('.kvmb-ae-toc-marker')?.textContent ?? '').trim();
    const page = parseInt(row?.querySelector('.toc-pageNo')?.textContent ?? '', 10);
    // Word prints the heading's own number as part of the entry, so the cached
    // row has to carry it too or the two disagree until the field is refreshed.
    const labelled = marker ? `${marker} ${title}` : title;
    tocTargets.set(id, { title: labelled, level });
    tocEntries.push({ title: labelled, level: level + 1, ...(isNaN(page) ? {} : { page }), href: bookmarkName(id) });
  });

  // Content width (page width − both margins) for each orientation, so tables can
  // size their columns against the real printable width of the page they sit on.
  // An exact size already states the orientation, so both branches resolve to
  // the one real printable width — a portrait page must not size its tables
  // against a landscape page's width.
  const sideMargins = mb.left + mb.right;
  const portraitW  = exactPage
    ? exactPage.width - sideMargins
    : (PAGE_SIZES[pageSize.startsWith('a4') ? 'a4_portrait'  : 'letter_portrait']).width  - sideMargins;
  const landscapeW = exactPage
    ? exactPage.width - sideMargins
    : (PAGE_SIZES[pageSize.startsWith('a4') ? 'a4_landscape' : 'letter_landscape']).width - sideMargins;

  // The same for the height a page's body has between its top and bottom margins.
  const bodyMargins = mb.top + mb.bottom;
  const portraitH  = exactPage
    ? exactPage.height - bodyMargins
    : (PAGE_SIZES[pageSize.startsWith('a4') ? 'a4_portrait'  : 'letter_portrait']).height - bodyMargins;
  const landscapeH = exactPage
    ? exactPage.height - bodyMargins
    : (PAGE_SIZES[pageSize.startsWith('a4') ? 'a4_landscape' : 'letter_landscape']).height - bodyMargins;

  // The orientation a page has when its div does not say: the document preset's own.
  const defaultPortrait = pageSize.endsWith('_portrait');

  const ctx = { engine, root, defaultFont, defaultFontSizePt, listMarkers, editorMarkers, counterState, tocTargetIds, tocTargets, tocEntries, tocFieldEmitted: false, pageClass, portraitW, landscapeW, portraitH, landscapeH, defaultPortrait, compact, flatMargins, templateTheme, loadImage, pageFidelity: exportMode === 'page-fidelity', asAuthored: !templateTheme, minParaAfter: Math.max(0, Math.round(paraSpacingAfterPt * 20)), spacerParagraphs: new WeakSet(), bookmarkSeq: 0,
    // Every <img> in the document, resolved before the (synchronous) walk so
    // inline images can be emitted as runs. See prepareImageRuns.
    imageRuns: new Map(),
    // Word list definitions collected while walking (see registerListNumbering
    // and registerOutlineNumbering).
    numbering: { configs: [], refByKey: new Map(), outlines: new Map(), outlineVarying: new Map(), outlineInstances: new Map(), nextInstance: 1 } };

  // Resolved up front: the DOM walk below is synchronous and cannot await.
  await prepareImageRuns(root, ctx);

  // Before the pages are collected: the definition block is removed as it is
  // read, so it can never be walked into a section as body content.
  ctx.footnotes = collectFootnotes(root, ctx);

  const pageEls = [...root.querySelectorAll(`div.${pageClass}`)];

  ctx.watermarks = await resolvePageWatermarks(watermarks, pageEls, ctx);
  ctx.watermarkCount = 0;

  /**
   * Build the section `properties` object for a given page element.
   * - Detects .portrait class to switch page orientation per page.
   * - Adds SectionType.NEXT_PAGE for every section after the first so Word
   *   starts each section on a new page (matching the HTML page divs).
   */
  const buildSectionProps = (pageEl, isFirstSection, hf = {}) => {
    const { headerLines = 0, footerLines = 0 } = hf;
    const isPortrait = pageEl?.classList.contains('portrait') ?? false;
    // A `.portrait` page div forces portrait for its own section. Otherwise the
    // document-level pageSize decides — including its orientation, so a request
    // for a4_portrait with no page divs is not silently turned landscape.
    const wantsPortrait = isPortrait || defaultPortrait;
    const pgKey = wantsPortrait
      ? (pageSize.startsWith('a4') ? 'a4_portrait'      : 'letter_portrait')
      : (pageSize.startsWith('a4') ? 'a4_landscape'     : 'letter_landscape');
    // An explicit size is the caller's own geometry, so it wins outright — a
    // `.portrait` page div cannot rotate a page whose dimensions were stated.
    const pg = exactPage ?? PAGE_SIZES[pgKey] ?? PAGE_SIZES[pageSize] ?? PAGE_SIZES.a4_landscape;
    const pgLandscape = pg.width > pg.height;
    const jc = pageEl ? computedStyle(pageEl, ctx)['justify-content'] : undefined;
    const isDividerPage = !!pageEl?.querySelector('.divider-title');
    const verticalAlign =
      (jc === 'center' || isDividerPage) ? VerticalAlign.CENTER :
      jc === 'flex-end' ? VerticalAlign.BOTTOM :
      undefined;

    // Exact margins are Word's own: the running region lives inside the margin,
    // at header/footer distance from the page edge. Only the preset callers
    // grow the margin to clear a letterhead that Word would otherwise overlap.
    const grow = !mb.exact && !flatMargins;
    const topMargin    = grow && headerLines ? mb.top    + headerLines * HF_LINE_TWIPS + HEADER_BODY_GAP : mb.top;
    const bottomMargin = grow && footerLines ? mb.bottom + footerLines * HF_LINE_TWIPS + FOOTER_BODY_GAP : mb.bottom;

    return {
      ...(isFirstSection ? {} : { type: SectionType.NEXT_PAGE }),
      ...(verticalAlign ? { verticalAlign } : {}),
      page: {
        // docx swaps width/height itself for a landscape section, so it is
        // handed the portrait-form pair. Passing the already-swapped values
        // would swap them a second time; passing no orientation at all leaves
        // w:orient="portrait" on a landscape page, which is what Word's Page
        // Setup dialog reads.
        size:   {
          width:  pgLandscape ? pg.height : pg.width,
          height: pgLandscape ? pg.width  : pg.height,
          orientation: pgLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
        },
        margin: {
          top: topMargin, right: mb.right, bottom: bottomMargin, left: mb.left,
          // Word clips a running region that starts below its own margin, so
          // the distance can never exceed the margin it sits in.
          header: Math.min(headerGap, topMargin),
          footer: Math.min(footerGap, bottomMargin),
        },
        ...(sectionBordersFor(isFirstSection) ? { borders: sectionBordersFor(isFirstSection) } : {}),
        // Page numbering starts at pageNumberStart in the first section; a section whose page div
        // names its own start restarts there, and one that names a format writes its numbers so.
        ...(() => {
          const asked = pageNumbering(pageEl);
          const numbers = { ...(isFirstSection ? { start: pageNumberStart } : {}), ...asked };
          return Object.keys(numbers).length ? { pageNumbers: numbers } : {};
        })(),
      },
    };
  };

  let sections;
  // Word's odd/even setting is the whole document's; one page div asking for it turns it on.
  let evenSeen = false;

  if (pageEls.length === 0) {
    // No page divs — a single section using the requested page size.
    const nodes = resolvePageBreaks(walkBlock(root, ctx), { atStart: 'drop' });
    if (!nodes.length) throw new Error('Nothing to export.');
    sections = [{ properties: buildSectionProps(null, true), children: nodes }];
  } else {
    sections = [];
    // Word gives a section without a header or footer the previous section's, so once one has
    // printed, a page without its own says so with an empty one.
    let headerSeen = false;
    let footerSeen = false;
    const emptyRunning = (Kind) => new Kind({ children: [new Paragraph({})] });
    for (let idx = 0; idx < pageEls.length; idx++) {
      const pageEl = pageEls[idx];
      // Extract this page's header/footer BEFORE walking the body so they are
      // not rendered twice, and attach them to the section's real header/footer.
      const { header, footer, firstHeader, firstFooter, evenHeader, evenFooter, headerLines, footerLines } = await extractHeaderFooter(pageEl, ctx);

      // A section starts on a new page anyway, so a page break opening it has nothing to do.
      const bodyNodes = resolvePageBreaks(walkBlock(pageEl, ctx, { skipHeaderFooter: true }), { atStart: 'drop' });

      // Drop trailing <br> spacers. They are invisible at the end of a page (the
      // next page starts a new section anyway) but still take up height, so a
      // page that is otherwise full spills them onto an entirely blank page.
      while (bodyNodes.length && ctx.spacerParagraphs.has(bodyNodes[bodyNodes.length - 1])) {
        bodyNodes.pop();
      }

      const mark = pageWatermark(pageEl, ctx);

      // A page with only a header/footer (e.g. the TOC placeholder page) or a
      // watermark should still produce a section so they render.
      // A blank page div contributes no section, but the pages after it still
      // have to be built — this used to `return`, ending the export there.
      if (!bodyNodes.length && !header && !footer && !mark && !firstHeader && !evenHeader && !evenFooter) continue;

      const titlePage = !!firstHeader;
      const section = {
        properties: {
          ...buildSectionProps(pageEl, sections.length === 0, { headerLines, footerLines }),
          ...(titlePage ? { titlePage: true } : {}),
        },
        children: bodyNodes.length ? bodyNodes : [new Paragraph({ children: [] })],
      };
      const running = watermarkedHeader(header, mark, ctx);
      const firstRunning = titlePage ? watermarkedHeader(firstHeader, pageWatermark(pageEl, ctx, FIRST_WATERMARK_ATTR), ctx) : null;
      const evenPages = !!(evenHeader || evenFooter);
      evenSeen ||= evenPages;
      // Odd/even is the whole document's setting, so once any page div has turned it on every
      // section after it names an even header and footer — an empty one where it has none of
      // its own, or Word would carry the previous section's over. The watermark rides in the
      // header like the default one's.
      const evenRunning = evenSeen ? watermarkedHeader(evenHeader, mark, ctx) ?? emptyRunning(Header) : null;
      if (running || headerSeen || titlePage || evenSeen) {
        section.headers = {
          default: running ?? emptyRunning(Header),
          ...(titlePage ? { first: firstRunning } : {}),
          ...(evenSeen ? { even: evenRunning } : {}),
        };
      }
      if (footer || footerSeen || titlePage || evenSeen) {
        section.footers = {
          default: footer ?? emptyRunning(Footer),
          ...(titlePage ? { first: firstFooter } : {}),
          ...(evenSeen ? { even: evenFooter ?? emptyRunning(Footer) } : {}),
        };
      }
      headerSeen ||= !!running || titlePage || evenPages;
      footerSeen ||= !!footer || titlePage || evenPages;
      sections.push(section);
    }

    if (sections.length === 0) throw new Error('Nothing to export.');
  }

  // docx supports only one document-wide page background; apply it only when a page paints one.
  const bgColor = (pageBackground ? cssColorToHex(pageBackground) : null)
    ?? resolvePageBackgroundColor(pageEls, ctx);

  const tocCount = (ctx.tocEntries && ctx.tocEntries.length) || 0;
  const doc = new Document({
    ...(bgColor ? { background: { color: bgColor } } : {}),
    ...(evenSeen ? { evenAndOddHeaderAndFooters: true } : {}),
    // A browser never stretches a justified line that ends in <br>; Word does unless this is on.
    compatibility: { doNotExpandShiftReturn: true },
    // Only emit numbering.xml when a real bullet/numbered list was actually found —
    // a document whose markers all come from CSS counters needs none.
    ...(ctx.numbering.configs.length ? { numbering: { config: ctx.numbering.configs } } : {}),
    styles: { paragraphStyles: tocParagraphStyles(defaultFont, defaultFontSizePt, tocCount) },
    // Refresh fields on open so TOC regenerates from real pagination, not cached .page-div numbers.
    // Only when a TOC exists: this flag makes Word prompt "contains fields that may refer to other
    // files" on every open, and PAGE fields in headers/footers recompute at layout time without it.
    ...(tocCount ? { features: { updateFields: true } } : {}),
    // Only when the document has notes: an empty map still writes footnotes.xml.
    ...(Object.keys(ctx.footnotes.footnotes).length ? { footnotes: ctx.footnotes.footnotes } : {}),
    sections,
  });

  return doc;
}

/**
 * Extract background color from a single page element.
 */
function extractPageBackgroundColor(pageEl, ctx) {
  if (!pageEl) return null;
  const s = computedStyle(pageEl, ctx);
  const bgImage = s['background-image'];
  const bgColor = s['background-color'];

  // Check both background-image and solid background-color
  if (bgImage && bgImage !== 'none') {
    const hex = bgColor ? cssColorToHex(bgColor) : null;
    return hex || '393939';
  }

  // Also apply a solid background-color if one is explicitly set
  if (bgColor && bgColor !== 'transparent' && bgColor !== 'rgba(0, 0, 0, 0)') {
    const hex = cssColorToHex(bgColor);
    if (hex) return hex;
  }
  return null;
}

/**
 * Resolve the single document-wide page background colour: applies a page's
 * background-color if explicitly set, or neutral dark grey when a background-image
 * is present; else returns null so plain themes stay default white.
 */
function resolvePageBackgroundColor(pageEls, ctx) {
  for (const pageEl of pageEls) {
    const bg = extractPageBackgroundColor(pageEl, ctx);
    if (bg) return bg;
  }
  return null;
}

// ─── Header / footer extraction ───────────────────────────────────────────────

/**
 * Convert a page's `.header` / `.footer` into docx Header / Footer objects.
 * Returns { header, footer } (either may be null).
 */
async function extractHeaderFooter(pageEl, ctx) {
  // Collect all .header / .footer (the template sometimes nests .footer in an
  // <ol>), mark them skipped so none leak into the body, and use the first of each.
  const headerEls = [...pageEl.querySelectorAll('.header')];
  const footerEls = [...pageEl.querySelectorAll('.footer')];
  [...headerEls, ...footerEls].forEach(el => { el.__wordSkip = true; });

  // A page div that is a whole Word section may also carry its first page's own
  // header and footer (Word's "Different first page"), marked data-running="first".
  const isFirst = el => el.getAttribute('data-running') === RUNNING_FIRST;
  // Even pages' own header and footer, for numbering that puts odd and even pages on opposite sides.
  const isEven = el => el.getAttribute('data-running') === RUNNING_EVEN;
  const isDefault = el => !isFirst(el) && !isEven(el);
  const headerEl = headerEls.find(isDefault);
  const footerEl = footerEls.find(isDefault);
  const firstHeaderEl = headerEls.find(isFirst);
  const firstFooterEl = footerEls.find(isFirst);
  const evenHeaderEl = headerEls.find(isEven);
  const evenFooterEl = footerEls.find(isEven);

  const headerParas = headerEl ? await headerFooterParagraphs(headerEl, ctx) : null;
  const footerParas = footerEl ? await headerFooterParagraphs(footerEl, ctx) : null;

  if (ctx.flatMargins && headerParas) {
    const reserve = reserveParagraph(headerParas, ctx);
    if (reserve) headerParas.push(reserve);
  }

  const titlePage = !!(firstHeaderEl || firstFooterEl);
  const evenPages = !!(evenHeaderEl || evenFooterEl);
  const firstParas = async (el) => (el ? headerFooterParagraphs(el, ctx) : [new Paragraph({})]);
  const evenHeaderParas = evenHeaderEl ? await headerFooterParagraphs(evenHeaderEl, ctx) : null;
  const evenFooterParas = evenFooterEl ? await headerFooterParagraphs(evenFooterEl, ctx) : null;

  // The margin is the section's, shared by its odd and even pages, so it clears whichever of
  // the two runs taller.
  const headerLines = Math.max(
    headerEl ? containerLines(headerEl, ctx, headerParas) : 0,
    evenHeaderEl ? containerLines(evenHeaderEl, ctx, evenHeaderParas) : 0,
  );
  const footerLines = Math.max(
    footerEl ? containerLines(footerEl, ctx, footerParas) : 0,
    evenFooterEl ? containerLines(evenFooterEl, ctx, evenFooterParas) : 0,
  );

  return {
    header: headerParas ? new Header({ children: headerParas }) : null,
    footer: footerParas ? new Footer({ children: footerParas }) : null,
    // Word applies "Different first page" to header and footer together, so both are built.
    firstHeader: titlePage ? new Header({ children: await firstParas(firstHeaderEl) }) : null,
    firstFooter: titlePage ? new Footer({ children: await firstParas(firstFooterEl) }) : null,
    // Likewise "Different odd and even pages".
    evenHeader: evenPages ? new Header({ children: evenHeaderParas ?? [new Paragraph({})] }) : null,
    evenFooter: evenPages ? new Footer({ children: evenFooterParas ?? [new Paragraph({})] }) : null,
    headerLines,
    footerLines,
  };
}

/** The index a page div names in `data-watermark` (or `attr`), or null. */
function watermarkIndex(pageEl, attr = 'data-watermark') {
  const raw = pageEl.getAttribute(attr);
  const index = raw ? Number(raw) : NaN;
  return Number.isInteger(index) ? index : null;
}

/** The watermark a page div names by its index in `data-watermark` (or `attr`), or null. */
function pageWatermark(pageEl, ctx, attr) {
  const index = watermarkIndex(pageEl, attr);
  return index === null ? null : ctx.watermarks[index] ?? null;
}

/**
 * The watermarks, by index, with only those a page names resolved. An unused
 * one is never fetched: it would spend the request's remote-image budget that a
 * printed watermark, or a letterhead loaded after this, still needs.
 */
async function resolvePageWatermarks(specs, pageEls, ctx) {
  const named = new Set(pageEls.flatMap(el => [watermarkIndex(el), watermarkIndex(el, FIRST_WATERMARK_ATTR)]));
  return Promise.all((specs ?? []).map((spec, index) => named.has(index)
    ? resolveWatermark(spec, { loadPicture: src => loadWatermarkPicture(src, ctx), toHex: cssColorToHex })
    : null));
}

/**
 * The section's header with the watermark in it. Word keeps a watermark in the
 * header, so a section with no header of its own still gets one to hold it.
 */
function watermarkedHeader(header, mark, ctx) {
  if (!mark) return header;

  const paragraph = watermarkParagraph(mark, ctx.watermarkCount++);
  return new Header({ children: [paragraph, ...(header?.options.children ?? [])] });
}

/**
 * How many header/footer lines of vertical space a container needs, so the
 * section's top/bottom margin clears it. A paragraph is one line; a table is as
 * tall as its rows, and a logo cell is as tall as the image it holds — counting
 * those as one line each would let body text run up under the letterhead.
 */
function containerLines(container, ctx, paras) {
  const kids = [...container.children].map(c => blockLines(c, ctx));

  // A flex row lays its children out side by side, so the block is as tall as
  // its tallest child, not the sum — a letterhead's logo and address share the
  // same lines. Summing would reserve roughly double the space it needs.
  const s = computedStyle(container, ctx);
  if (s['display'] === 'flex' && (s['flex-direction'] || 'row') === 'row') {
    return Math.max(1, ...kids);
  }

  return Math.max(kids.reduce((n, k) => n + k, 0), paras?.length ?? 0, 1);
}

function blockLines(el, ctx) {
  if (!el || el.nodeType !== 1) return 0;
  const tag = el.tagName.toLowerCase();
  if (tag !== 'table') {
    // A logo is as tall as its image, not as one line of text; counting it as a
    // single line would let body text run up under the letterhead.
    if (tag === 'img') return imageLines(el, ctx);
    if (el.querySelector?.('img')) return cellLines(el, ctx);
    // A stacked block (an address block) is as tall as the lines it holds,
    // each of which becomes its own paragraph — see stackedParagraphs.
    if (hasBlockChild(el)) return [...el.children].reduce((n, c) => n + blockLines(c, ctx), 0);
    return 1;
  }
  let total = 0;
  for (const tr of ownRows(el)) {
    let tallest = 1;
    for (const cell of ownCells(tr)) tallest = Math.max(tallest, cellLines(cell, ctx));
    total += tallest;
  }
  return total || 1;
}

function cellLines(cell, ctx) {
  let lines = [...cell.children].filter(c => c.tagName.toLowerCase() !== 'img').length || 1;
  for (const img of cell.querySelectorAll('img')) lines = Math.max(lines, imageLines(img, ctx));
  return lines;
}

/** How many header/footer lines tall an image is (HF_LINE_TWIPS = one line). */
function imageLines(img, ctx) {
  return Math.ceil((imageBoxPx(img, ctx).height * 15) / HF_LINE_TWIPS);
}

/**
 * Anchor for a letterhead logo: pinned to the left of the text column at the top
 * of its paragraph, with no text wrapping. Floating is what lets the logo and the
 * address sit side by side without a layout table — the address paragraphs flow
 * as if the image weren't there, so they stay at the top right beside it.
 */
const LETTERHEAD_FLOAT = {
  horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN,    offset: 0 },
  verticalPosition:   { relative: VerticalPositionRelativeFrom.PARAGRAPH,   offset: 0 },
  wrap: { type: TextWrappingType.NONE },
  behindDocument: false,
};

/** Fallback gap (twips ≈ 0.14") between a letterhead logo and the text beside it. */
const LETTERHEAD_LOGO_GAP = 200;

/** An element whose only meaningful content is a single image (a logo holder). */
function isImageOnly(el) {
  return el.querySelectorAll('img').length === 1 && !el.textContent.trim();
}


const AVG_GLYPH_EM = 0.55;

/** Rough rendered width (twips) of the widest line in a stacked block. */
function estimateBlockWidth(el, ctx) {
  const measure = node => {
    const text = node.textContent.replace(/\s+/g, ' ').trim();
    if (!text) return 0;
    const halfPt = cssFontSizeToHalfPt(computedStyle(node, ctx)['font-size'], ctx.defaultFontSizePt)
                   ?? Math.round(ctx.defaultFontSizePt * 2);
    return Math.round(text.length * AVG_GLYPH_EM * (halfPt / 2) * 20);
  };
  const lines = [...el.children].filter(c => c.nodeType === 1);
  return Math.max(0, ...(lines.length ? lines : [el]).map(measure));
}

/**
 * Whether the page `el` sits on is portrait — the same call buildSectionProps makes for its
 * section: a `.portrait` page div, else the document preset's own orientation (which is also
 * what an element outside any page div gets).
 */
function isPortraitPage(el, ctx) {
  let page = el;
  while (page && !page.classList?.contains(ctx.pageClass)) page = page.parentElement;
  return !!page?.classList?.contains('portrait') || ctx.defaultPortrait;
}

/** Twips left for a page's body, margins taken off, on the page `el` sits on. */
function pageContentHeight(el, ctx) {
  return (isPortraitPage(el, ctx) ? ctx.portraitH : ctx.landscapeH) || ctx.landscapeH || 12000;
}

/** Room kept below a table held to a page's whole height: Word's rounding and the paragraphs after it. */
const TABLE_PAGE_SLACK = 200;

/** Printable width (twips) of the page an element sits on. */
function pageContentWidth(el, ctx) {
  return (isPortraitPage(el, ctx) ? ctx.portraitW : ctx.landscapeW) || ctx.landscapeW || 9000;
}

function letterheadIndent(el, s, logoWidthTwips, ctx) {
  const cssLeft   = cssLengthToTwips(s['margin-left'] || s['padding-left']) ?? 0;
  const clearance = logoWidthTwips ? logoWidthTwips + (cssLeft > 0 ? cssLeft : LETTERHEAD_LOGO_GAP) : 0;

  if (s['margin-left'] !== 'auto') return clearance;

  const width = estimateBlockWidth(el, ctx) + (cssLengthToTwips(s['padding-right']) ?? 0);
  if (!width) return clearance;
  // Right edge of the block lands on the right margin — but never back under the logo.
  return Math.max(clearance, pageContentWidth(el, ctx) - width);
}

/**
 * Top offset (twips) that puts a `height`-tall block on the same center line as
 * the floating logo.
 */
function centerOffset(alignItems, floatHeight, height) {
  if (alignItems !== 'center' || !floatHeight) return 0;
  return Math.max(0, Math.round((floatHeight - height) / 2));
}

/** Build the Paragraph[] for a header/footer container. */
async function headerFooterParagraphs(container, ctx) {
  const paras = [];
  /*
   * Floating objects first, and before the flow walk reads a single child:
   * each marker is flagged __wordSkip as it is converted, so the loop below
   * cannot also emit it as an ordinary div and put the box back in the flow.
   * Their anchors ride in one zero-height paragraph, so they add no height to
   * the region — which is the whole point of floating.
   */
  const convertFloating = marker => walkBlock(marker, ctx, { atStart: 'drop' });
  // An editor region's anchors ride on its first paragraph, as Word's do, so they move nothing.
  const anchors = ctx.asAuthored ? floatingRuns(container, convertFloating) : [];
  if (!ctx.asAuthored) paras.push(...floatingParagraphs(container, convertFloating));
  // Width of the floating logo emitted so far, so the blocks after it (the
  // address lines) can be indented clear of it. 0 until one is drawn.
  let logoWidthTwips = 0;
  let floatHeight = 0;   // tallest floating image, twips
  let flowHeight  = 0;   // in-flow lines, twips
  const alignItems = computedStyle(container, ctx)['align-items'];
  const noteFlow = el => { flowHeight += estimateLineTwips(el, ctx); };
  for (const child of container.children) {
    if (child.nodeType !== 1) continue;
    // Already emitted as a floating anchor above; emitting it again here is
    // exactly the bug that put a floating box back into the header's flow.
    if (child.__wordSkip) continue;
    const tag = child.tagName.toLowerCase();

    // Footnote block: Word can't do the editor's ::before divider, so footnoteParagraphs
    // redraws it as a top border on the first row and forces left alignment.
    if (child.classList?.contains('footnote')) {
      paras.push(...await footnoteParagraphs(child, ctx));
      continue;
    }

    // Legacy letterhead table (logo cell + address cell) — needs the async image path.
    if (tag === 'table') {
      const table = await convertTableWithImages(child, ctx);
      if (table) paras.push(table);
      continue;
    }

    // Letterhead logo. Drawn floating in a zero-height paragraph so it neither
    // pushes the address block down a line nor adds a line of its own.
    if (ctx.templateTheme && (tag === 'img' || isImageOnly(child))) {
      const img = tag === 'img' ? child : child.querySelector('img');
      const run = await imgToImageRun(img, ctx, {
        floating: LETTERHEAD_FLOAT,
        onSize: ({ width, height }) => {                          // 1px = 15 twips
          logoWidthTwips = Math.max(logoWidthTwips, Math.round(width * 15));
          floatHeight    = Math.max(floatHeight,    Math.round(height * 15));
        },
      });
      if (run) paras.push(new Paragraph({
        spacing:  { before: 0, after: 0, line: 20, lineRule: 'exact' },
        children: [run],
      }));
      continue;
    }

    const s = computedStyle(child, ctx);

    // A bare <img> child has no element for the run collector to walk into, so
    // it is emitted here rather than through pageNumberAwareRuns.
    if (tag === 'img') {
      const run = await imgToImageRun(child, ctx);
      noteFlow(child);
      if (run) paras.push(new Paragraph({
        alignment: resolveAlignment(alignItems === 'center' ? { 'text-align': 'center' } : s),
        spacing:   { before: 0, after: 0 },
        children:  [run],
      }));
      continue;
    }

    // Word's three-column header: left, centre and right parts of one line.
    if ([...child.children].some(part => part.getAttribute?.('data-kvmb-col'))) {
      noteFlow(child);
      paras.push(await columnParagraph(child, s, ctx));
      continue;
    }

    const left = letterheadIndent(child, s, logoWidthTwips, ctx);

    // A stacked block (the address lines) needs one paragraph per line —
    // folding them into a single paragraph runs the address into one blob.
    if (hasBlockChild(child)) {
      const lines = [...child.children].filter(line => line.nodeType === 1);
      const blockHeight = lines.reduce((h, line) => h + estimateLineTwips(line, ctx), 0);
      const before = centerOffset(alignItems, floatHeight, blockHeight);
      flowHeight += blockHeight + before;
      paras.push(...await stackedParagraphs(child, ctx, s, left, before));
      continue;
    }

    // Seeded from the block's own computed style: its content is usually a bare
    // text node (the footer caption, the page number), and a text node has no
    // element for the run collector to read a font/size/colour off — unseeded,
    // those runs silently fall back to the document default.
    const runs = await pageNumberAwareRuns(child, ctx, seedFmtFromStyle(s, ctx));
    noteFlow(child);
    paras.push(new Paragraph({
      alignment: resolveAlignment(s),
      ...(ctx.asAuthored ? authoredParagraphProps(child, s, ctx) : left > 0 ? { indent: { left } } : {}),
      children:  runs,
    }));
  }
  if (anchors.length) {
    if (paras[0] instanceof Paragraph) anchors.forEach(run => paras[0].addChildElement(run));
    else paras.unshift(new Paragraph({ spacing: ANCHOR_PARAGRAPH_SPACING, children: anchors }));
  }
  // Fall back to a single paragraph if the container had only text. A region
  // holding nothing but floating objects is already served by their anchor
  // paragraph and must not gain an empty line on top of it.
  if (!paras.length) {
    const cs = computedStyle(container, ctx);
    const runs = await pageNumberAwareRuns(container, ctx, seedFmtFromStyle(cs, ctx));
    noteFlow(container);
    paras.push(new Paragraph({
      alignment: resolveAlignment(cs),
      children:  runs,
    }));
  }
  paras.floatHeight = floatHeight;
  paras.flowHeight  = flowHeight;
  return paras;
}

/**
 * One line split into left, centre and right parts (data-kvmb-col spans), the way Word's own
 * three-column header is: the parts are joined by tabs, on a centre stop and a right stop.
 */
async function columnParagraph(el, s, ctx) {
  const width = pageContentWidth(el, ctx);
  const parts = { left: [], center: [], right: [] };
  for (const part of el.children) {
    const slot = part.getAttribute?.('data-kvmb-col');
    if (!parts[slot]) continue;
    parts[slot].push(...await pageNumberAwareRuns(part, ctx, seedFmtFromStyle(computedStyle(part, ctx), ctx)));
  }
  const seed = seedFmtFromStyle(s, ctx);
  return new Paragraph({
    ...(ctx.asAuthored ? authoredParagraphProps(el, s, ctx) : {}),
    tabStops: [
      { type: TabStopType.CENTER, position: Math.round(width / 2) },
      { type: TabStopType.RIGHT, position: width },
    ],
    children: [...parts.left, tabRun(ctx, seed), ...parts.center, tabRun(ctx, seed), ...parts.right],
  });
}

/** Rendered height (twips) of one line of `el`, from its font-size and line-height. */
function estimateLineTwips(el, ctx) {
  const s = computedStyle(el, ctx);
  const halfPt = cssFontSizeToHalfPt(s['font-size'], ctx.defaultFontSizePt);
  const fontTw = (halfPt ? halfPt / 2 : ctx.defaultFontSizePt) * 20;
  const lh = parseFloat(s['line-height']);
  return Math.round(fontTw * (isNaN(lh) ? 1.15 : lh));
}


function reserveParagraph(paras, ctx) {
  const shortfall = (paras?.floatHeight ?? 0) + HEADER_BODY_GAP - (paras?.flowHeight ?? 0);
  return shortfall > 0 ? gapParagraph(ctx, shortfall) : null;
}

/**
 * One tight paragraph per block child of `el`, for a header/footer block whose
 * children are stacked lines (an address block). Lines that declare no
 * text-align of their own inherit the block's, so a right-aligned address block
 * stays right-aligned.
 */
async function stackedParagraphs(el, ctx, parentStyle, left = 0, before = 0) {
  const paras = [];
  // Seeded from the block, then the line, so a font/size/colour declared on
  // either reaches the runs instead of falling back to the document default.
  const seed = seedFmtFromStyle(parentStyle, ctx);
  for (const line of el.children) {
    if (line.nodeType !== 1) continue;
    const ls = computedStyle(line, ctx);
    paras.push(new Paragraph({
      alignment: resolveAlignment(ls['text-align'] ? ls : parentStyle),
      // `before` lands on the first line only — it offsets the whole block.
      spacing:   { before: paras.length ? 0 : before, after: 0 },
      ...(left > 0 ? { indent: { left } } : {}),
      children:  await pageNumberAwareRuns(line, ctx, { ...seed, ...seedFmtFromStyle(ls, ctx) }),
    }));
  }
  return paras;
}

/* ── native Word footnotes ───────────────────────────────────────────────── */

/**
 * A footnote reference in the editor's markup. Both spellings are accepted: the
 * Word export sends the editor's own `.footnote-ref`, while the canonical
 * export renames it on the way out.
 */
const FOOTNOTE_REF_SELECTOR = '.footnote-ref[data-footnote-id], .document-footnote-reference[data-footnote-id]';

/** The block of note bodies the editor sends alongside the pages. */
const FOOTNOTE_DEFS_SELECTOR = '.document-footnotes .document-footnote[data-footnote-id]';

/**
 * Word footnotes, built from that block and keyed by the id its references
 * carry.
 *
 * Word places and numbers a real footnote itself: the note sits above the page's
 * bottom margin rather than inside the footer, it follows its reference if the
 * text reflows onto another page, it renumbers when notes are added or removed,
 * and the marker is a live link to it. None of that is true of note text drawn
 * into the footer, which is what this replaces.
 *
 * Ids start at 1 — Word reserves 0 and -1 for the separator notes it draws
 * above the footnote area, and docx writes those itself.
 */
function collectFootnotes(root, ctx) {
  const byHtmlId = new Map();
  const footnotes = {};
  let nextId = 1;

  for (const def of root.querySelectorAll(FOOTNOTE_DEFS_SELECTOR)) {
    const htmlId = def.getAttribute('data-footnote-id');
    if (!htmlId || byHtmlId.has(htmlId)) continue;

    const id = nextId++;
    byHtmlId.set(htmlId, id);

    footnotes[id] = {
      children: [new Paragraph({
        children: inlineRuns(def, ctx, seedFmtFromStyle(computedStyle(def, ctx), ctx)),
      })],
    };
  }

  // The definition block is a carrier, not content: left in place it would be
  // walked into the last section as an ordinary run of paragraphs — which is
  // exactly how every note used to turn up a second time on the last page.
  for (const holder of root.querySelectorAll('.document-footnotes')) holder.remove();

  return { byHtmlId, footnotes };
}

/** The Word footnote id a reference element points at, or null for anything else. */
function footnoteIdFor(node, ctx) {
  if (!ctx.footnotes || typeof node.matches !== 'function') return null;
  if (!node.matches(FOOTNOTE_REF_SELECTOR)) return null;

  return ctx.footnotes.byHtmlId.get(node.getAttribute('data-footnote-id')) ?? null;
}

/**
 * Build footer footnote rows: one left-aligned paragraph per `.footnote-item`,
 * with a top border on the first to reproduce the editor's separator line.
 */
async function footnoteParagraphs(footnoteEl, ctx) {
  const items = [...footnoteEl.querySelectorAll('.footnote-item')];
  const rows = items.length ? items : [footnoteEl];
  // pageNumberAwareRuns is async (it embeds images), so the runs must be
  // resolved before they reach Paragraph — a pending Promise as `children`
  // throws "options.children is not iterable".
  return Promise.all(rows.map(async (item, i) => new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing:   { before: i === 0 ? 60 : 0, after: 0 },
    border:    i === 0 ? { top: { style: BorderStyle.SINGLE, size: 4, color: 'A9A9A9', space: 4 } } : undefined,
    children:  await pageNumberAwareRuns(item, ctx, seedFmtFromStyle(computedStyle(item, ctx), ctx)),
  })));
}

// Fallback box (px) when the element declares no usable width/height.
const IMAGE_DEFAULT_BOX = { width: 160, height: 80 };

/** A CSS length in px, or null for auto / percentage / unparseable values. */
function cssLengthToPx(value, ctx) {
  if (!value || value === 'auto' || value === 'none' || String(value).endsWith('%')) return null;
  const twips = cssLengthToTwips(String(value), ctx.defaultFontSizePt);
  return twips === null ? null : twips / 15;   // 1px = 0.75pt = 15 twips
}

/** The px box an <img> should be drawn into, from its CSS/attributes. */
function imageBoxPx(imgEl, ctx) {
  const s = computedStyle(imgEl, ctx);
  // `!== null` rather than truthiness: an explicit 0 is a real declared size
  // (collapse the image), not a missing one that should fall back to the default.
  const pick = (...vals) => { for (const v of vals) { const px = cssLengthToPx(v, ctx); if (px !== null) return px; } return null; };
  return {
    width:  pick(s['max-width'],  s['width'],  imgEl.getAttribute('width'))  ?? IMAGE_DEFAULT_BOX.width,
    height: pick(s['max-height'], s['height'], imgEl.getAttribute('height')) ?? IMAGE_DEFAULT_BOX.height,
  };
}

/**
 * Bytes + MIME for an <img> src, via the injected image loader.
 *
 * The browser build used atob + an unguarded fetch here. Server-side both are
 * replaced by ctx.loadImage (see ImageResolverService): data: URLs are decoded
 * with Buffer, remote URLs go through SSRF checks, size caps and a timeout, and
 * every result is cached for the lifetime of one conversion.
 */
async function loadImageBytes(src, ctx) {
  if (!ctx?.loadImage) return null;
  return ctx.loadImage(src);
}

/**
 * docx ImageRun `type` discriminant (required since docx v9). Returns null for
 * formats docx cannot embed as a plain raster run:
 *   - SVG needs a raster `fallback` alongside it, which we cannot produce here;
 *     a type-only SVG run builds an invalid document.
 *   - WebP has no docx `type` at all (the union is jpg/png/gif/bmp/svg). It is
 *     allowed through the resolver and sized by image-size.js, so without this
 *     it would fall through to 'png' and Word would get WebP bytes in a PNG
 *     part — a broken image. Dropped with a warning, same as SVG.
 */
function docxImageType(mime, src) {
  // Only the MIME and, for non-data URLs, the path — a data: URL's base64 body
  // can itself contain "svg"/"gif" and would otherwise misclassify the image.
  const path = src.startsWith('data:') ? '' : src.split('?')[0];
  const probe = `${mime || ''} ${path}`.toLowerCase();
  if (/svg/.test(probe))   return null;
  if (/webp/.test(probe))  return null;
  if (/jpe?g/.test(probe)) return 'jpg';
  if (/gif/.test(probe))   return 'gif';
  if (/bmp/.test(probe))   return 'bmp';
  return 'png';
}

/**
 * Intrinsic pixel size of encoded image bytes; null when it can't be decoded.
 * Reads the file header (PNG/JPEG/GIF/BMP/WebP) rather than decoding the image,
 * standing in for the browser's createImageBitmap.
 */
async function intrinsicSize(data, mime) {
  try {
    return intrinsicSizeOf(data);
  } catch { return null; }
}

/**
 * Convert an <img> into a docx ImageRun, sized to the box the CSS asks for
 * (max-width / max-height, falling back to width / height) with the image's own
 * aspect ratio preserved. `transformation` is in PIXELS — docx converts to EMU.
 *
 * @param {object}   [opts]
 * @param {object}   [opts.floating]  docx `floating` anchor; see LETTERHEAD_FLOAT
 * @param {function} [opts.onSize]    Called with the drawn { width, height } in px.
 *                                    A floating image is outside the text flow, so
 *                                    the caller needs its real size to keep other
 *                                    content clear of it — see headerFooterParagraphs.
 */
async function imgToImageRun(imgEl, ctx, opts = {}) {
  const src = imgEl.getAttribute('src') || imgEl.getAttribute('data-src');
  if (!src) return null;

  try {
    const loaded = await loadImageBytes(src, ctx);
    if (!loaded) return null;
    const { data, mime } = loaded;

    const type = docxImageType(mime, src);
    if (!type) { console.warn(`[exportDocx] skipping unsupported image format: ${src}`); return null; }

    // Fit the image inside the box its CSS asks for, without distorting it.
    const box = imageBoxPx(imgEl, ctx);
    const natural = await intrinsicSize(data, mime);
    let { width, height } = box;
    if (natural) {
      const scale = Math.min(box.width / natural.width, box.height / natural.height);
      width  = natural.width  * scale;
      height = natural.height * scale;
    }

    const drawn = { width: Math.max(1, Math.round(width)), height: Math.max(1, Math.round(height)) };
    opts.onSize?.(drawn);

    return new ImageRun({
      type,
      data,
      transformation: drawn,
      ...(opts.floating ? { floating: opts.floating } : {}),
    });
  } catch (err) {
    console.warn(`[exportDocx] could not embed image ${src}:`, err);
    return null;
  }
}

/**
 * Anchor for a body picture set "In front of text" (`data-kvmb-wrap="front"`).
 *
 * The editor draws it out of the line, at its own margins from where it would have
 * sat inline. Word's `character` / `line` references are that same origin — the anchor
 * character's left edge and its line's top — so the margins carry over as the offsets.
 */
function frontPictureAnchor(img, ctx) {
  if (img.getAttribute('data-kvmb-wrap') !== 'front') return null;

  const s = computedStyle(img, ctx);
  const emu = (value) => Math.round((cssLengthToPx(value, ctx) ?? 0) * 9525);   // EMU per px

  return {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.CHARACTER, offset: emu(s['margin-left']) },
    verticalPosition:   { relative: VerticalPositionRelativeFrom.LINE,        offset: emu(s['margin-top']) },
    wrap: { type: TextWrappingType.NONE },
    behindDocument: false,
    allowOverlap: true,
    lockAnchor: false,
    layoutInCell: true,
    zIndex: 251658240,
  };
}

/**
 * A paragraph holding only in-front pictures draws no line in the editor (the pictures are out of
 * the flow), but Word gives an empty paragraph a line of its own. One twip of exact line height
 * is the same trick the letterhead logo uses.
 */
function withoutLineHeightIfAnchorOnly(node, spacing, ctx) {
  if (node.textContent.trim()) return spacing;

  const imgs = imagesIn(node);
  // Judged on the pictures actually prepared: one that failed to load (no source, unsupported
  // format, over the resolver's limits) emits nothing, so the paragraph keeps its authored spacing.
  const allAnchored = imgs.length > 0 && imgs.every(img =>
    img.getAttribute('data-kvmb-wrap') === 'front' && ctx.imageRuns?.has(img));
  if (!allAnchored) return spacing;

  return { ...spacing, before: 0, after: 0, line: 20, lineRule: 'exact' };
}

/** The <img> elements of a node: itself if it is one, else its descendants. */
function imagesIn(node) {
  return node.tagName?.toLowerCase() === 'img' ? [node] : [...node.querySelectorAll('img')];
}

/**
 * A block that holds pictures and no text or block children (`<div><img></div>`, a bare `<img>`
 * between blocks) as a paragraph carrying those pictures. Without it the walk recurses into the
 * container, finds no text, and the picture — in-front or inline — is dropped. Null when none of
 * its pictures were prepared, so the caller falls back to its usual handling.
 */
function imageOnlyParagraph(node, s, ctx, opts = {}) {
  if (hasBlockChild(node) || node.textContent.trim()) return null;
  if (!imagesIn(node).some(img => ctx.imageRuns?.has(img))) return null;

  const isImg = node.tagName.toLowerCase() === 'img';
  return new Paragraph({
    ...paginationProps(node, ctx),
    alignment: resolveAlignment(s),
    spacing:   withoutLineHeightIfAnchorOnly(node, resolveSpacing(s, ctx, { applyMinAfter: true, node }), ctx),
    ...withListInset(markerIndentProps(node, s, ctx), opts.listInset),
    ...authoredMark(s, ctx),
    shading:   resolveBgShading(s),
    children:  isImg ? [ctx.imageRuns.get(node)] : inlineRuns(node, ctx, seedFmtFromStyle(s, ctx)),
  });
}

/** The watermark picture's bytes, docx type and intrinsic size, or null if Word cannot embed it. */
async function loadWatermarkPicture(src, ctx) {
  try {
    const loaded = await loadImageBytes(src, ctx);
    const type = loaded ? docxImageType(loaded.mime, src) : null;
    if (!type) { console.warn('[exportDocx] skipping watermark picture Word cannot embed'); return null; }

    return { data: loaded.data, type, natural: await intrinsicSize(loaded.data, loaded.mime) };
  } catch (err) {
    console.warn('[exportDocx] could not embed watermark picture:', err);
    return null;
  }
}

/**
 * Decode every <img> in the tree into an ImageRun, keyed by its element.
 *
 * One pass, before any conversion, so the synchronous DOM walk can emit images
 * without awaiting. Images already handled by a dedicated async path (a
 * letterhead logo, a header/footer table) are resolved again here only if that
 * path did not claim them — imgToImageRun is cheap on a cache hit because the
 * bytes come from the per-request image cache.
 */
async function prepareImageRuns(root, ctx) {
  if (!ctx.loadImage) return;
  for (const img of root.querySelectorAll('img')) {
    // A letterhead image is drawn floating by headerFooterParagraphs; emitting
    // it inline as well would show the logo twice.
    if (img.__wordSkip) continue;
    const floating = frontPictureAnchor(img, ctx);
    const run = await imgToImageRun(img, ctx, floating ? { floating } : {});
    if (run) ctx.imageRuns.set(img, run);
  }
}

/**
 * Like inline run collection, but replaces the {{kvmb_page_number}} placeholder
 * with a live Word PageNumber field so it is correct on every physical page.
 * Also handles images by converting img tags to ImageRun objects.
 *
 * @param {object} [seed]  Run formatting the element's own computed style asks
 *                         for (font, size, colour). Defaults to none, which
 *                         leaves the runs on the document defaults.
 */
async function pageNumberAwareRuns(el, ctx, seed = {}) {
  const out = [];

  // First, handle images at the top level (for header/footer tables with images)
  const images = el.querySelectorAll('img');
  if (images.length > 0) {
    for (const img of images) {
      const imgRun = await imgToImageRun(img, ctx);
      if (imgRun) out.push(imgRun);
      // Claimed here, so the inline collector below does not draw it again.
      ctx.imageRuns?.delete(img);
    }
    // If we found images and no text content, return the image runs
    if (out.length && !el.textContent.trim()) return out;
  }

  const collector = new RunCollector(ctx);
  collector.collect(el, seed);
  // As in inlineRuns: a <br> that ends an editor block draws no line in the browser.
  if (ctx.asAuthored && collector.items[collector.items.length - 1]?.__break) collector.items.pop();

  // Work on raw items (text + formatting) to splice in live PAGE / NUMPAGES
  // fields. Both placeholders are matched in one pass so "Page 1 of 8" — which
  // carries one of each in a single text node — keeps its wording between them.
  for (const item of collector.rawItems()) {
    if (item.__text !== undefined && PAGE_FIELD_RE.test(item.__text)) {
      for (const part of item.__text.split(PAGE_FIELD_SPLIT_RE)) {
        if (!part) continue;
        const field =
          part === PAGE_NUMBER_PLACEHOLDER ? PageNumber.CURRENT :
          part === TOTAL_PAGES_PLACEHOLDER ? PageNumber.TOTAL_PAGES : null;
        out.push(field
          ? new TextRun({ ...runFmtToOpts(item.__fmt, ctx), children: [field] })
          : makeRun(part, ctx, item.__fmt));
      }
    } else if (item.__text !== undefined) {
      out.push(makeRun(item.__text, ctx, item.__fmt));
    } else if (item.__run) {
      out.push(item.__run);
    }
  }
  return out.length ? out : [new TextRun({ text: '', font: ctx.defaultFont })];
}

// ─── HTML parser ──────────────────────────────────────────────────────────────

/**
 * Wrap an HTML fragment in a container element using an injected Document.
 * The browser build reached for the global `document`; under Node the caller
 * supplies a jsdom Document instead, so no browser globals are created.
 */
function parseHtml(html, doc) {
  const div = doc.createElement('div');
  div.innerHTML = html;
  return div;
}

// ─── Computed style lookup ────────────────────────────────────────────────────

function computedStyle(el, ctx) {
  if (!el || el.nodeType !== 1) return {};
  return ctx.engine.getComputedStyle(el);
}

// ─── Font resolution ──────────────────────────────────────────────────────────

// Fonts named in the template that Word/most machines won't have installed, so
// picking them as the run font makes Word substitute an arbitrary (often
// monospace) fallback. Skip these in favour of the next usable font in the stack.
const UNAVAILABLE_FONTS = new Set(['aptos', 'aptos (body)', 'aptos (headings)', 'frank']);
// CSS generic families → resolve to the document default rather than a literal.
const GENERIC_FONTS = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui', 'ui-serif', 'ui-sans-serif', 'ui-monospace', 'inherit', 'initial']);

/**
 * Pick the first usable font from a CSS font-family stack, skipping fonts Word
 * lacks and generic families; falls back to the document default.
 */
function pickFont(fontFamily, ctx) {
  if (!fontFamily) return undefined;
  const candidates = fontFamily.split(',').map(f => f.replace(/['"]/g, '').trim()).filter(Boolean);
  for (const f of candidates) {
    const key = f.toLowerCase();
    if (UNAVAILABLE_FONTS.has(key)) continue;
    if (GENERIC_FONTS.has(key))     continue;
    return f;
  }
  return ctx.defaultFont;
}

// ─── text-transform ───────────────────────────────────────────────────────────
function normalizeTextTransform(value) {
  if (!value) return undefined;
  const v = value.trim().toLowerCase();
  return (v === 'uppercase' || v === 'lowercase' || v === 'capitalize') ? v : undefined;
}

// Small Caps arrives as `font-variant-caps` (editor) or `font-variant` (Word-style HTML).
// The CSS engine collapses `font-variant` and `font` into `font-variant-caps`, so
// the cascade has already picked the winning declaration; read only that longhand.
// Returns true/false when the style decides it, undefined when it says nothing.
function readSmallCaps(s) {
  const v = (s['font-variant-caps'] || '').toLowerCase();
  if (/small-caps/.test(v)) return true;
  if (v === 'normal')       return false;
  return undefined;
}

function applyTextTransform(text, transform) {
  if (!text || !transform) return text;
  switch (transform) {
    case 'uppercase':  return text.toUpperCase();
    case 'lowercase':  return text.toLowerCase();
    case 'capitalize': return text.replace(/(^|\s)(\S)/g, (_, sp, ch) => sp + ch.toUpperCase());
    default:           return text;
  }
}

// ─── Whitespace-collapsing inline run collector ───────────────────────────────

// Collects inline content into TextRuns with browser-like whitespace collapse.
class RunCollector {
  constructor(ctx) {
    this.ctx = ctx;
    this.items = [];            // { __text, __fmt } | { __run } (for br/hyperlink)
    this.pendingSpace = false;  // a collapsed space is owed before the next glyph
    this.atStart = true;        // suppress leading space at block start / after <br>
  }

  /** Append collapsed text under the given formatting. */
  _pushText(raw, fmt) {
    let out = '';
    for (const ch of raw) {
      if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\f') {
        if (!this.atStart) this.pendingSpace = true;
      } else {
        if (this.pendingSpace) { out += ' '; this.pendingSpace = false; }
        out += ch;
        this.atStart = false;
      }
    }
    if (out) this.items.push({ __text: out, __fmt: fmt });
  }

  /** Append a hard line break (from a literal <br>). */
  _pushBreak(fmt) {
    this.pendingSpace = false;
    this.atStart = true; // trim whitespace right after the break
    this.items.push({ __run: new TextRun({ ...runFmtToOpts(fmt, this.ctx), break: 1 }), __break: fmt });
  }

  /** Append a pre-built run object (e.g. a hyperlink). */
  _pushRun(run) {
    this.pendingSpace = false;
    this.atStart = false;
    this.items.push({ __run: run });
  }

  /**
   * Append generated text (::before / ::after content) verbatim — it is not part
   * of the source text, so it is not whitespace-collapsed, but it still settles
   * any space owed by the text before it.
   */
  _pushGenerated(runs) {
    if (!runs.length) return;
    if (this.pendingSpace && !this.atStart) this.items.push({ __text: ' ' });
    this.pendingSpace = false;
    this.atStart = false;
    runs.forEach(run => this.items.push({ __run: run }));
  }

  /** Walk an element's inline content, accumulating runs. */
  collect(el, fmt) {
    el.childNodes.forEach(node => {
      if (node.nodeType === 3) {           // text node
        this._pushText(node.textContent, fmt);
        return;
      }
      if (node.nodeType !== 1) return;      // comment / other

      const tag = node.tagName.toLowerCase();
      if (tag === 'br') { this._pushBreak(fmt); return; }

      // A footnote reference becomes Word's own, and its text is dropped: the
      // editor renders the number itself, but Word numbers a real footnote and
      // would print that number a second time beside ours.
      const footnoteId = footnoteIdFor(node, this.ctx);
      if (footnoteId !== null) { this._pushRun(new FootnoteReferenceRun(footnoteId)); return; }

      // Images are decoded before the walk (see prepareImageRuns), so this
      // stays synchronous while still emitting the picture. Anything the
      // resolver could not load is skipped, as it was before.
      if (tag === 'img') {
        const run = this.ctx.imageRuns?.get(node);
        if (run) this._pushRun(run);
        else node.__skipImg = true;
        return;
      }

      const next = mergeInlineStyle(node, tag, fmt, this.ctx);

      // A gap drawn with a wide word-spacing is Word's tab (the paragraph carries the stop it runs to).
      if (isTabGap(node, this.ctx)) {
        this.items.push({ __run: tabRun(this.ctx, next) });
        this.pendingSpace = false;
        this.atStart = false;
        return;
      }

      if (tag === 'a') {
        const href = node.getAttribute('href');
        const inner = new RunCollector(this.ctx);
        inner.atStart = false; // a link mid-flow shouldn't swallow a leading space
        inner.collect(node, {
          ...next,
          style: 'Hyperlink',
          color: next.color ?? '0563C1',
          underline: next.underline ?? { type: UnderlineType.SINGLE },
        });
        const children = inner.finish();
        // Flush any owed space before the link.
        if (this.pendingSpace && !this.atStart) { this.items.push({ __text: ' ', __fmt: fmt }); this.pendingSpace = false; }
        if (href && children.length) this._pushRun(new ExternalHyperlink({ link: href, children }));
        else children.forEach(c => this._pushRun(c));
        return;
      }

      // An inline element can carry generated content of its own — the `.el-no`
      // marker spans are empty in the markup and print their number entirely
      // from `::before`, so skipping this drops every clause number.
      const startedAt = this.items.length;
      const generated = pseudoRuns(node, 'before', this.ctx);
      this._pushGenerated(generated);
      this.collect(node, next);
      const trailing = pseudoRuns(node, 'after', this.ctx);
      this._pushGenerated(trailing);

      if (this.items.length > startedAt) {
        const ns = computedStyle(node, this.ctx);
        if (ns['position'] === 'absolute') {
          // An absolutely positioned marker sits in the block's left padding,
          // out of the text flow. Word has no such thing, so the marker is
          // written inline and a tab carries the text to the margin the hanging
          // indent set up — see markerIndentProps.
          this.items.push({ __run: tabRun(this.ctx, next) });
          this.pendingSpace = false;
          this.atStart = true;   // drop the whitespace that follows the marker
        } else if ((generated.length || trailing.length) &&
                   (cssLengthToTwips(ns['margin-right']) ?? 0) > 0) {
          // A marker printed inline stands off its text with a margin, which a
          // Word run cannot carry — so it owes a space instead ("1." + gap +
          // "Definitions"). Flushed only if more text actually follows.
          this.pendingSpace = true;
        }
      }
    });
  }

  /** Raw collected items ({ __text, __fmt } | { __run }); trailing space dropped. */
  rawItems() {
    this.pendingSpace = false; // any owed trailing space is trimmed
    return this.items;
  }

  /** Materialise collected items into docx run objects, trimming trailing space. */
  finish() {
    const runs = [];
    for (const item of this.rawItems()) {
      if (item.__run) runs.push(item.__run);
      else            runs.push(makeRun(item.__text, this.ctx, item.__fmt));
    }
    return runs;
  }
}

/** Merge an inline element's computed style + semantic tag defaults into fmt. */
function mergeInlineStyle(node, tag, fmt, ctx) {
  const s = computedStyle(node, ctx);
  const next = { ...fmt };

  const ff = s['font-family'];
  if (ff) { const f = pickFont(ff, ctx); if (f) next.font = f; }

  if (s['font-size']) {
    const hp = cssFontSizeToHalfPt(s['font-size'], ctx.defaultFontSizePt);
    if (hp) next.size = hp;
  }
  if (s['font-weight']) {
    const fw = s['font-weight'];
    next.bold = fw === 'bold' || fw === 'bolder' || parseInt(fw) >= 600;
  }
  if (s['font-style'] === 'italic' || s['font-style'] === 'oblique') next.italics = true;
  else if (s['font-style'] === 'normal') delete next.italics;

  if (s['color']) { const hex = cssColorToHex(s['color']); if (hex) next.color = hex; }

  if (s['background-color']) {
    const hex = cssColorToHex(s['background-color']);
    if (hex && hex !== 'FFFFFF') next.shading = { type: ShadingType.CLEAR, fill: hex };
  }

  const tdLine  = s['text-decoration-line'] || s['text-decoration'] || '';
  if (tdLine.includes('underline')) next.underline = resolveUnderlineStyle(s['text-decoration-style'], s['text-decoration-color']);
  else if (tdLine === 'none')       delete next.underline;
  if (tdLine.includes('line-through')) next.strike = true;

  if (s['letter-spacing'] && s['letter-spacing'] !== 'normal') {
    const twips = cssLengthToTwips(s['letter-spacing']);
    if (twips !== null) next.characterSpacing = twips;
  }

  // `text-transform` inherits, so the computed value already reflects an
  // ancestor's setting; an explicit `none` here must clear it again.
  if (s['text-transform']) {
    const tt = normalizeTextTransform(s['text-transform']);
    if (tt) next.textTransform = tt;
    else    delete next.textTransform;
  }

  const sc = readSmallCaps(s);
  if (sc === true)       next.smallCaps = true;
  else if (sc === false) delete next.smallCaps;

  if (s['vertical-align'] === 'super') { next.superScript = true; delete next.subScript; }
  if (s['vertical-align'] === 'sub')   { next.subScript = true;   delete next.superScript; }
  if (s['vertical-align'] === 'baseline') { delete next.superScript; delete next.subScript; }

  // Semantic tag overrides
  if (tag === 'b' || tag === 'strong') next.bold = true;
  if (tag === 'i' || tag === 'em')     next.italics = true;
  if (tag === 'u' && !next.underline)  next.underline = { type: UnderlineType.SINGLE };
  if ((tag === 's' || tag === 'del' || tag === 'strike') && !next.strike) next.strike = true;
  if (tag === 'sup') { next.superScript = true; delete next.subScript; }
  if (tag === 'sub') { next.subScript = true;   delete next.superScript; }
  if (tag === 'mark' && !next.shading) next.shading = { type: ShadingType.CLEAR, fill: 'FFFF00' };
  if (tag === 'code' || tag === 'kbd') {
    if (!next.font) next.font = 'Courier New';
    if (!next.shading) next.shading = { type: ShadingType.CLEAR, fill: 'F0F0F0' };
  }
  return next;
}

/** Collect the whitespace-collapsed inline runs of an element. */
function inlineRuns(el, ctx, fmt = {}) {
  const collector = new RunCollector(ctx);
  collector.collect(el, fmt);
  // A <br> that ends a block adds no line in the browser, but Word draws one:
  // the editor's empty `<p><br></p>` came out two lines tall. An emptied
  // paragraph keeps the break's formatting.
  const last = collector.items[collector.items.length - 1];
  if (last?.__break) collector.items.pop();
  const runs = collector.finish();
  if (runs.length) return runs;
  return [last?.__break ? makeRun('', ctx, last.__break) : new TextRun({ text: '', font: ctx.defaultFont })];
}

function runFmtToOpts(fmt = {}, ctx) {
  const opts = { font: fmt.font ?? ctx.defaultFont };
  if (fmt.size)             opts.size             = fmt.size;
  if (fmt.bold)             opts.bold             = true;
  if (fmt.italics)          opts.italics          = true;
  if (fmt.underline)        opts.underline        = fmt.underline;
  if (fmt.strike)           opts.strike           = true;
  if (fmt.smallCaps)        opts.smallCaps        = true;
  if (fmt.superScript)     opts.superScript      = true;
  if (fmt.subScript)        opts.subScript        = true;
  if (fmt.color)            opts.color            = fmt.color;
  if (fmt.shading)          opts.shading          = fmt.shading;
  if (fmt.characterSpacing) opts.characterSpacing = fmt.characterSpacing;
  if (fmt.style)            opts.style            = fmt.style;
  return opts;
}

function makeRun(text, ctx, fmt = {}) {
  return new TextRun({ text: applyTextTransform(text, fmt.textTransform), ...runFmtToOpts(fmt, ctx) });
}

/**
 * A run holding a single tab. OOXML has a dedicated `<w:tab/>` element for this:
 * a literal TAB character inside `<w:t>` is just whitespace to Word, so a marker
 * written as `"1.1\t"` collapses back onto its text and the hanging indent set up
 * by markerIndentProps / resolveListIndent never takes effect.
 */
function tabRun(ctx, fmt = {}) {
  return new TextRun({ ...runFmtToOpts(fmt, ctx), children: [new Tab()] });
}

// ─── Block walking ────────────────────────────────────────────────────────────

/**
 * Walk every child node of a container, branching on each child's tag. Unknown
 * tags recurse into their children so no content is silently dropped.
 */
/**
 * Empty paragraph standing in for a block-level <br>. Tracked on ctx so a run of
 * them at the very end of a page can be dropped (see buildDocx).
 */
function spacerParagraph(ctx) {
  const p = new Paragraph({ children: [] });
  ctx.spacerParagraphs.add(p);
  return p;
}

function gapParagraph(ctx, twips) {
  const p = new Paragraph({ spacing: { before: 0, after: 0, line: Math.max(1, twips), lineRule: 'exact' }, children: [] });
  ctx.spacerParagraphs.add(p);
  return p;
}


function emptyBoxSpacer(node, s, ctx) {
  if (node.textContent.trim() || node.querySelector?.('img, table, hr, br')) return null;
  const h = cssLengthToTwips(s['height'] || s['min-height'], ctx.defaultFontSizePt);
  return h && h > 0 ? gapParagraph(ctx, h) : null;
}

function withContainerSpacing(blocks, s, ctx) {
  if (!blocks.length) return blocks;
  const before = (cssLengthToTwips(s['margin-top'])    ?? 0) + (cssLengthToTwips(s['padding-top'])    ?? 0);
  const after  = (cssLengthToTwips(s['margin-bottom']) ?? 0) + (cssLengthToTwips(s['padding-bottom']) ?? 0);
  if (before <= 0 && after <= 0) return blocks;
  return [
    ...(before > 0 ? [gapParagraph(ctx, before)] : []),
    ...blocks,
    ...(after  > 0 ? [gapParagraph(ctx, after)]  : []),
  ];
}

function walkBlock(container, ctx, opts = {}) {
  const blocks = [];
  container.childNodes.forEach(node => {
    const result = walkNode(node, ctx, opts);
    if (Array.isArray(result)) blocks.push(...result);
    else if (result)           blocks.push(result);
  });
  return resolvePageBreaks(blocks, opts);
}

// The editor's own page break (`<div data-kvmb-break="page">`), until it is placed.
const PAGE_BREAK = Object.freeze({ pageBreak: true });

/**
 * Places each page break as Word writes one: at the end of the paragraph before it, so it adds
 * no line of its own. One with no paragraph before it in `blocks` is kept for the caller, which
 * can see further back, or dropped (`atStart: 'drop'`) where nothing precedes it at all.
 */
function resolvePageBreaks(blocks, { atStart = 'keep' } = {}) {
  const out = [];
  for (const block of blocks) {
    if (block !== PAGE_BREAK) { out.push(block); continue; }
    const last = out[out.length - 1];
    if (last instanceof Paragraph) last.addChildElement(new PageBreak());
    else if (last && last !== PAGE_BREAK) out.push(new Paragraph({ children: [new PageBreak()] }));
    else if (atStart === 'keep') out.push(block);
  }
  return out;
}

function walkNode(node, ctx, opts = {}) {
  // Bare block-level text.
  if (node.nodeType === 3) {
    const text = node.textContent.replace(/\s+/g, ' ').trim();
    return text ? new Paragraph({ children: [new TextRun({ text, font: ctx.defaultFont })] }) : null;
  }
  if (node.nodeType !== 1) return null;

  // Elements lifted into section header/footer must not appear in the body.
  if (node.__wordSkip) return null;

  if (node.getAttribute('data-kvmb-break') === 'page') return PAGE_BREAK;

  const tag = node.tagName.toLowerCase();
  const s   = computedStyle(node, ctx);

  /*
   * A floating marker reaching the flow walk belongs to a region with no
   * floating handling of its own (the body). Its text is emitted in place
   * rather than dropped — unplaced content is a smaller loss than missing
   * content — but never as the positioned div it looks like, because CSS
   * `position:absolute` means nothing to Word.
   */
  if (node.hasAttribute && node.hasAttribute(FLOATING_ATTR)) return walkBlock(node, ctx);

  // Skip invisible elements
  if (s['display'] === 'none' || s['visibility'] === 'hidden') return null;

  // TOC container (or a stray row): replace the frontend-generated .toc-link rows
  // with a single native Word TOC field (see tocContainerBlocks/nativeTocField).
  if (node.classList?.contains('toc-link') || (node.querySelector && node.querySelector('.toc-link'))) {
    return tocContainerBlocks(node, ctx);
  }

  const headingMap = {
    h1: HeadingLevel.HEADING_1, h2: HeadingLevel.HEADING_2,
    h3: HeadingLevel.HEADING_3, h4: HeadingLevel.HEADING_4,
    h5: HeadingLevel.HEADING_5, h6: HeadingLevel.HEADING_6,
  };
  if (headingMap[tag]) {
    return new Paragraph({
      heading:   headingMap[tag],
      ...tocOutlineProps(node, ctx, { isHeading: true }),
      ...paginationProps(node, ctx),
      alignment: resolveAlignmentWithWrapper(node, s, ctx),
      spacing:   resolveSpacing(s, ctx, { node }),
      ...withListInset(markerIndentProps(node, s, ctx), opts.listInset),
      ...authoredMark(s, ctx),
      shading:   resolveBgShading(s),
      ...withOutlineNumbering(node, ctx, inlineRuns(node, ctx, seedFmtFromStyle(s, ctx))),
    });
  }

  // ── Paragraph ───────────────────────────────────────────────────────────────
  if (tag === 'p') {
    return new Paragraph({
      ...tocOutlineProps(node, ctx),
      ...paginationProps(node, ctx),
      alignment: resolveAlignmentWithWrapper(node, s, ctx),
      spacing:   withoutLineHeightIfAnchorOnly(node, resolveSpacing(s, ctx, { applyMinAfter: true, node }), ctx),
      ...withListInset(markerIndentProps(node, s, ctx), opts.listInset),
      ...authoredMark(s, ctx),
      shading:   resolveBgShading(s),
      border:    resolveBorder(s),
      ...withOutlineNumbering(node, ctx, inlineRuns(node, ctx, seedFmtFromStyle(s, ctx))),
    });
  }

  // ── Pre / code block ────────────────────────────────────────────────────────
  if (tag === 'pre') {
    const monoCtx = { ...ctx, defaultFont: s['font-family']?.split(',')[0].replace(/['"]/g,'').trim() || 'Courier New' };
    return new Paragraph({
      spacing: { before: 160, after: 160, ...resolveSpacing(s, ctx, { node }) },
      indent:  resolveIndent(s)       ?? { left: 720 },
      shading: resolveBgShading(s)    ?? { fill: 'F5F5F5', type: ShadingType.CLEAR },
      children: inlineRuns(node, monoCtx, seedFmtFromStyle(s, ctx)),
    });
  }

  // ── Horizontal rule ─────────────────────────────────────────────────────────
  if (tag === 'hr') {
    // A rule the editor draws with its own line, length and spacing (a short rule under a cover's subtitle)
    // keeps them: the line is the paragraph's bottom border, the length a right indent worked out from the
    // text width of the cell, or page, it sits in.
    const top = s['border-top'] || longhandBorder(s, 'top');
    const drawn = top && top !== 'none' && cssBorderToDocx(top).style !== BorderStyle.NONE ? cssBorderToDocx(top) : null;

    if (drawn) {
      const container = node.closest?.('td, th')?.__kvmbTextWidth ?? pageContentWidth(node, ctx);
      // A percentage is of that container, which cssLengthToTwips has no way to know.
      const ofContainer = value => {
        const pct = value?.trim().endsWith('%') ? parseFloat(value) : NaN;
        return isNaN(pct) ? cssLengthToTwips(value) : Math.round(container * pct / 100);
      };
      const width = ofContainer(s['width']);
      const left = ofContainer(s['margin-left']) ?? 0;

      return new Paragraph({
        border: { bottom: { ...drawn, space: 1 } },
        spacing: {
          before: Math.max(0, cssLengthToTwips(s['margin-top']) ?? 0),
          after: Math.max(0, cssLengthToTwips(s['margin-bottom']) ?? 0),
          line: 20,
          lineRule: 'exact',
        },
        ...(left > 0 || width ? { indent: { ...(left > 0 ? { left } : {}), ...(width ? { right: Math.max(0, container - width - left) } : {}) } } : {}),
        children: [],
      });
    }

    const color = cssColorToHex(s['border-color'] || s['color']) ?? 'CCCCCC';
    return new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color, space: 1 } }, children: [] });
  }

  // ── Blockquote ──────────────────────────────────────────────────────────────
  if (tag === 'blockquote') return blockquoteParagraphs(node, ctx, s);

  if (tag === 'ul' || tag === 'ol') return walkList(node, ctx, 0);

  if (tag === 'table') return tableBlocks(node, ctx);

  // <br> at block level → an empty spacing paragraph (source uses <br> between
  // list items and headings for vertical rhythm).
  if (tag === 'br') return spacerParagraph(ctx);

  // A picture standing on its own between blocks (a <figure>'s <img>, or one in a bare container).
  if (tag === 'img') return imageOnlyParagraph(node, s, ctx, opts);

  if (tag === 'figure') return imageOnlyParagraph(node, s, ctx, opts) ?? walkBlock(node, ctx);

  // <center> and generic block containers: recurse into children.
  if (tag === 'center') {
    // If it directly wraps inline text, emit a centered paragraph.
    if (!hasBlockChild(node)) {
      return new Paragraph({ alignment: AlignmentType.CENTER, children: inlineRuns(node, ctx, seedFmtFromStyle(s, ctx)) });
    }
    return walkBlock(node, ctx);
  }

  const blockTags = ['div', 'section', 'article', 'main', 'header', 'footer', 'nav', 'aside', 'body', 'form', 'fieldset'];
  if (blockTags.includes(tag)) {
    const spacer = emptyBoxSpacer(node, s, ctx);
    if (spacer) return spacer;

    const pictures = imageOnlyParagraph(node, s, ctx, opts);
    if (pictures) return withContainerSpacing([pictures], s, ctx);

    // A div/span that directly holds inline text (no block children) becomes a
    // paragraph so its text is not lost; otherwise recurse.
    if (!hasBlockChild(node) && node.textContent.trim()) {
      return new Paragraph({
        ...tocOutlineProps(node, ctx),
        ...paginationProps(node, ctx),
        alignment: resolveAlignment(s),
        spacing:   resolveSpacing(s, ctx, { applyMinAfter: true, node }),
        ...withListInset(markerIndentProps(node, s, ctx), opts.listInset),
        ...authoredMark(s, ctx),
        shading:   resolveBgShading(s),
        ...withOutlineNumbering(node, ctx, inlineRuns(node, ctx, seedFmtFromStyle(s, ctx))),
      });
    }
    return withContainerSpacing(walkBlock(node, ctx, opts), s, ctx);
  }

  // Unknown/unexpected tag: recurse into its children so nothing is lost.
  // If it holds only inline content, emit it as a paragraph.
  if (!hasBlockChild(node) && node.textContent.trim()) {
    return new Paragraph({
      ...tocOutlineProps(node, ctx),
      children: withHeadingBookmark(node, ctx, inlineRuns(node, ctx, seedFmtFromStyle(s, ctx))),
    });
  }
  return walkBlock(node, ctx);
}

// ─── Table of contents ─────────────────────────────────────────────────────────

/** Sanitise an HTML id into a valid Word bookmark name (letters/digits/_). */
function bookmarkName(id) {
  return '_' + String(id).replace(/[^A-Za-z0-9_]/g, '_');
}

// Raw OOXML run helper: fromXmlString wraps the parsed element in an extra
// component that serializes as a bogus <undefined> tag — unwrap via .root[0].
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
function rawXmlRun(xml) {
  return ImportedXmlComponent.fromXmlString(xml).root[0];
}

/**
 * Serialise a run format as `<w:rPr>` XML, for runs built from raw XML rather
 * than docx's TextRun. Element order follows the OOXML rPr sequence.
 */
function rPrXmlFromFmt(fmt = {}, ctx) {
  const esc   = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const parts = [];

  const font = fmt.font ?? ctx.defaultFont;
  if (font) {
    const f = esc(font);
    parts.push(`<w:rFonts w:ascii="${f}" w:cs="${f}" w:eastAsia="${f}" w:hAnsi="${f}"/>`);
  }
  // NB: deliberately no <w:b/> here even when the host heading is bold. Word
  // carries the TC run's toggle formatting (bold/italic) into the TOC rows it
  // generates — but not the size — so bolding these runs bolds every TOC entry,
  // which tocParagraphStyles explicitly wants unbolded. Verified in Word (COM).
  if (fmt.italics) parts.push('<w:i/><w:iCs/>');
  if (fmt.color)   parts.push(`<w:color w:val="${esc(fmt.color)}"/>`);

  const sz = fmt.size ?? Math.round(ctx.defaultFontSizePt * 2);
  parts.push(`<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`);

  return `<w:rPr>${parts.join('')}</w:rPr>`;
}

// Hidden TC field runs with explicit text (entry text only, no heading markers).
// Must use complex field structure (not fldSimple) and avoid vanish formatting.
// `rPr` matches the host heading's formatting — see rPrXmlFromFmt.
function tcFieldRuns(title, level, rPr = '') {
  // Double quotes would terminate the TC argument early — soften to apostrophes.
  const safe = String(title).replace(/"/g, "'")
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return [
    rawXmlRun(`<w:r ${W_NS}>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>`),
    rawXmlRun(`<w:r ${W_NS}>${rPr}<w:instrText xml:space="preserve"> TC "${safe}" \\f C \\l "${level}" </w:instrText></w:r>`),
    rawXmlRun(`<w:r ${W_NS}>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`),
  ];
}

// Wrap TOC target headings in bookmarks with unique ids and prepend TC fields.
// Must emit ids directly to avoid the docx Bookmark class bug (all get id="1").
function withHeadingBookmark(node, ctx, runs) {
  const id = node.getAttribute && node.getAttribute('id');
  if (!id || !ctx.tocTargetIds?.has(id)) return runs;
  const target = ctx.tocTargets?.get(id);
  const rPr = rPrXmlFromFmt(seedFmtFromStyle(computedStyle(node, ctx), ctx), ctx);
  const tc = target ? tcFieldRuns(target.title, target.level + 1, rPr) : [];
  const linkId = ++ctx.bookmarkSeq;
  // TC runs go AFTER the heading text. They render nothing, but they cannot
  // carry the heading's bold (see rPrXmlFromFmt), so leading them would splice
  // unbolded runs into the heading's first word — Word then reports that word,
  // and any selection starting at the line, as mixed and greys out the ribbon's
  // B button on a heading that is bold. Trailing them keeps the text uniform.
  return [new BookmarkStart(bookmarkName(id), linkId), ...runs, ...tc, new BookmarkEnd(linkId)];
}

// Outline level for non-target headings; keeps them out of Word's navigation pane.
const OUTLINE_EXCLUDE = 9;

// Assign outline levels: TOC targets get their level; non-target headings get OUTLINE_EXCLUDE.
function tocOutlineProps(node, ctx, { isHeading = false } = {}) {
  const id = node.getAttribute && node.getAttribute('id');
  const target = id ? ctx.tocTargets?.get(id) : undefined;
  if (target) return { outlineLevel: target.level };
  if (isHeading) return { outlineLevel: OUTLINE_EXCLUDE };
  return {};
}

function tocParagraphStyles(font, sizePt, tocCount = 0) {
  const size = Math.round(sizePt * 2);
  // Determine line spacing multiple based on TOC entry count:
  // - fewer than 10 entries: double spacing (2.0)
  // - 10..14 entries: 1.5 spacing
  // - 15 or more: single spacing (1.0)
  let lineMultiple;
  if (tocCount < 10) lineMultiple = 2.0;
  else if (tocCount < 15) lineMultiple = 1.5;
  else lineMultiple = 1.0;

  // In this codebase a single-line multiple is represented by 240 units.
  // So compute the docx `line` value as multiple * 240.
  const lineVal = Math.round(lineMultiple * 240);

  // Levels 1..6: the harvest clamps a TOC level to 5 (0-based), so a deep
  // heading asks for TOC6 — undefined styles leave Word falling back to Normal,
  // losing the row's indent and dot leader.
  return [1, 2, 3, 4, 5, 6].map(level => ({
    id:          `TOC${level}`,
    name:        `toc ${level}`,
    basedOn:     'Normal',
    next:        'Normal',
    quickFormat: true,

    run:       { font, size, bold: false },
    paragraph: {
      spacing: { before: 0, after: 200, line: lineVal, lineRule: 'auto' },
      indent:  { left: 0 },
    },
  }));
}

// Derive outline level for TOC target: headings by tag, <li> by marker dot-count, else 0.
function deriveOutlineLevel(target, listMarkers) {
  if (!target) return 0;
  // The editor keeps a numbered heading's id on the <p> that opens its item.
  const owner = target.parentElement;
  if (owner && owner.tagName.toLowerCase() === 'li' && leadBlockOf(owner) === target) target = owner;
  const tag = target.tagName.toLowerCase();
  const h = /^h([1-6])$/.exec(tag);
  if (h) return parseInt(h[1], 10) - 1;
  if (tag === 'li') {
    const marker = listMarkers.get(target);
    if (marker && !/^[a-z]+\)/i.test(marker.trim())) {
      return marker.replace(/\.+$/, '').split('.').length - 1;
    }
  }
  return 0;
}

/**
 * Parts of a TOC row the editor draws itself and Word must not receive as text:
 * the heading number, the dot leader and the page number. The editor keeps each
 * in its own span outside the link so titles stay aligned however wide the
 * numbers get; the native TOC field rebuilds all of them.
 */
const TOC_ROW_FURNITURE = [
  'kvmb-ae-toc-marker',
  'toc-filler',
  'toc-pageNo',
  'kvmb-ae-toc-hint',
];

const isTocRowFurniture = el =>
  !!el.classList && TOC_ROW_FURNITURE.some(c => el.classList.contains(c));

// Render #toc container: emit title, then one native TOC field (replaces .toc-link rows).
function tocContainerBlocks(node, ctx) {
  const blocks = [];

  // Walk DOM in order: first .toc-link → emit TOC field (rest dropped);
  // wrapper → recurse; else (title) → walkNode.
  const emit = el => {
    if (el.nodeType === 3) {
      // Whitespace between the row's spans; anything else here is stray text a
      // TOC row has no place emitting (see TOC_ROW_FURNITURE).
      if (!(el.textContent ?? '').trim()) return;
      const r = walkNode(el, ctx);
      if (r) blocks.push(r);
      return;
    }
    if (el.nodeType !== 1) return;

    // The editor's own row furniture: the heading number, the dot leader and the
    // page number each live OUTSIDE the <a class="toc-link"> (see the editor's
    // toc/model.ts rowHtml). They are presentation for the on-screen and PDF
    // render; Word regenerates all three from the TOC field, so emitting them
    // here would spill a column of bare numbers under the contents page.
    if (isTocRowFurniture(el)) return;

    if (el.classList?.contains('toc-link')) {
      if (!ctx.tocFieldEmitted) {
        ctx.tocFieldEmitted = true;
        blocks.push(nativeTocField(ctx));
      }
      return;
    }
    if (el.querySelector && el.querySelector('.toc-link')) {
      el.childNodes.forEach(emit);   // wrapper around the rows — descend
      return;
    }
    // The editor titles its contents page with a <p class="kvmb-ae-toc-title">,
    // not a heading — styling it as one here would also let it list itself.
    if (/^h[1-6]$/.test(el.tagName.toLowerCase()) ||
        el.classList?.contains('kvmb-ae-toc-title')) {
      blocks.push(tocTitleParagraph(el, ctx));
      return;
    }
    const r = walkNode(el, ctx);     // other non-link content
    if (Array.isArray(r)) blocks.push(...r);
    else if (r) blocks.push(r);
  };

  if (node.classList?.contains('toc-link')) emit(node);
  else node.childNodes.forEach(emit);
  return blocks;
}

/**
 * The contents page's heading, per the look the author picked in the editor
 * (`data-toc-style` on the TOC wrapper — see the editor's toc/model.ts). The rows
 * below are Word's own TOC field, so the heading is the part that carries the
 * style across. A page without the attribute is the original formal look.
 */
const TOC_TITLE_STYLES = {
  formal:  { alignment: AlignmentType.CENTER, after: 480, run: { bold: true,  color: ACCENT_ORANGE, size: TOC_TITLE_HALF_PT } },
  word:    { alignment: AlignmentType.CENTER, after: 480, run: { bold: true,  color: ACCENT_ORANGE, size: TOC_TITLE_HALF_PT, font: 'Calibri' } },
  classic: { alignment: AlignmentType.LEFT,   after: 240, run: { bold: false, color: '2F5496', size: 32, font: 'Calibri Light' } },
  plain:   { alignment: AlignmentType.LEFT,   after: 240, run: { bold: true,  color: '000000', size: 28, font: 'Calibri' } },
  modern:  { alignment: AlignmentType.LEFT,   after: 320, run: { bold: true,  color: 'E07B28', size: 36, font: 'Calibri' },
             border: { bottom: { style: BorderStyle.SINGLE, size: 16, color: 'E07B28', space: 4 } } },
};

function tocTitleParagraph(el, ctx) {
  const fmt = seedFmtFromStyle(computedStyle(el, ctx), ctx);
  const chosen = el.closest?.('[data-toc-style]')?.getAttribute('data-toc-style');
  const look = Object.hasOwn(TOC_TITLE_STYLES, chosen) ? TOC_TITLE_STYLES[chosen] : TOC_TITLE_STYLES.formal;

  return new Paragraph({
    alignment:    look.alignment,
    outlineLevel: OUTLINE_EXCLUDE,
    spacing:      { before: 0, after: look.after },
    ...(look.border ? { border: look.border } : {}),
    children:     inlineRuns(el, ctx, { ...fmt, ...look.run }),
  });
}

// Native TOC field fed by hidden TC fields, not outline levels (avoids marker text in rows).
function nativeTocField(ctx) {
  return new TableOfContents('Table of Contents', {
    hyperlink: true,
    tcFieldIdentifier: 'C',
    cachedEntries: ctx.tocEntries ?? [],
  });
}

/** Does the element contain at least one block-level element child? */
function hasBlockChild(el) {
  const BLOCK = new Set(['div','section','article','main','header','footer','nav','aside','p','ol','ul','li','table','figure','blockquote','hr','h1','h2','h3','h4','h5','h6','center','form','fieldset','pre']);
  for (const c of el.children) if (BLOCK.has(c.tagName.toLowerCase())) return true;
  return false;
}

/** Seed inline formatting from a block element's own computed style. */
function seedFmtFromStyle(s, ctx) {
  const fmt = {};
  const color = cssColorToHex(s['color']);
  if (color) fmt.color = color;
  if (s['font-family']) { const f = pickFont(s['font-family'], ctx); if (f) fmt.font = f; }
  if (s['font-size']) { const hp = cssFontSizeToHalfPt(s['font-size'], ctx.defaultFontSizePt); if (hp) fmt.size = hp; }
  if (s['font-weight']) fmt.bold = s['font-weight'] === 'bold' || s['font-weight'] === 'bolder' || parseInt(s['font-weight']) >= 600;
  if (s['font-style'] === 'italic' || s['font-style'] === 'oblique') fmt.italics = true;
  // A block can decorate its own text (`.el-phase` underlines its whole line);
  // the runs are built from this seed, so it has to survive here.
  const tdLine = s['text-decoration-line'] || s['text-decoration'] || '';
  if (tdLine.includes('underline'))    fmt.underline = resolveUnderlineStyle(s['text-decoration-style'], s['text-decoration-color']);
  if (tdLine.includes('line-through')) fmt.strike = true;
  const tt = normalizeTextTransform(s['text-transform']);
  if (tt) fmt.textTransform = tt;
  if (readSmallCaps(s)) fmt.smallCaps = true;
  return fmt;
}

/**
 * Runs for an element's `::before` / `::after` content — where every
 * engagement-letter number comes from (empty `.el-no` holders + a CSS counter).
 */
function pseudoRuns(el, pseudo, ctx, opts) {
  if (!el || el.nodeType !== 1 || !ctx.engine.getPseudoStyle) return [];
  const ps = ctx.engine.getPseudoStyle(el, pseudo);
  // No scopes = an element the counter walk never saw (a detached clone from
  // inlineRunsExcludingBlocks); resolving anyway would print a confident "0".
  const scopes = ctx.counterState?.get(el);
  const text = renderContentValue(ps['content'], el, scopes, scopes ? opts : { ...opts, counters: false });
  if (text === null) return [];
  // Pseudo inherits from its owner, so the ::before rule overrides owner style.
  const fmt = { ...seedFmtFromStyle(computedStyle(el, ctx), ctx), ...seedFmtFromStyle(ps, ctx) };
  return [makeRun(text, ctx, fmt)];
}

/**
 * Run formatting for a marker Word draws itself from a numbering definition.
 * Without `style.run` on the level Word falls back to the paragraph mark and the
 * number ignores the CSS, so sample the same owner + `::before` merge pseudoRuns
 * uses. `bold` is emitted even when false — `<w:b w:val="false"/>` is what stops
 * a marker inheriting bold from its paragraph.
 */
function markerRunStyle(el, ctx) {
  if (!el || el.nodeType !== 1) return null;
  const fmt = {
    ...seedFmtFromStyle(computedStyle(el, ctx), ctx),
    ...seedFmtFromStyle(ctx.engine.getPseudoStyle?.(el, 'before') ?? {}, ctx),
  };
  const run = {};
  if (fmt.font)  run.font  = fmt.font;
  if (fmt.size)  run.size  = fmt.size;
  if (fmt.color) run.color = fmt.color;
  if (typeof fmt.bold === 'boolean') run.bold = fmt.bold;
  if (fmt.italics)   run.italics   = true;
  // `.el-phase` underlines its whole line, marker included.
  if (fmt.underline) run.underline = fmt.underline;
  if (fmt.strike)    run.strike    = true;
  if (fmt.smallCaps) run.smallCaps = true;
  return Object.keys(run).length ? run : null;
}

// Run properties a numbering level can carry, in the shape markerRunStyle returns.
const MARKER_RUN_PROPS = ['font', 'size', 'color', 'bold', 'italics', 'underline', 'strike', 'smallCaps'];

/**
 * Marker formatting for one outline level, sampled across *every* element of the
 * class — a class need not be uniform (`.el-step` covers both bold headings and
 * body-weight clauses), and a Word level stores only one run style.
 *
 * Properties the whole class agrees on go on the level; the rest are reported as
 * `varying` and left to the paragraph mark (see outlineMarkRun).
 */
function outlineLevelRun(cls, ctx) {
  const styles = [...(ctx.root?.querySelectorAll(`.${cls}`) ?? [])]
    .map(el => markerRunStyle(el, ctx))
    .filter(Boolean);
  if (!styles.length) return { run: null, varying: [] };

  // By value, not identity: `underline` is a fresh { type, color } per element.
  const same = (a, b) => a === b || (a && b && typeof a === 'object' && JSON.stringify(a) === JSON.stringify(b));

  const run = {}, varying = [];
  for (const key of MARKER_RUN_PROPS) {
    const first = styles[0][key];
    if (styles.every(s => same(s[key], first))) { if (first !== undefined) run[key] = first; }
    else varying.push(key);
  }
  return { run: Object.keys(run).length ? run : null, varying };
}

/**
 * Paragraph-mark run properties (`w:pPr/w:rPr`) for an outline-numbered block —
 * the fallback Word draws the number with, for whatever its level left off (see
 * outlineLevelRun). Null when the level's class is uniform.
 */
function outlineMarkRun(node, ctx, numbering) {
  const varying = ctx.numbering.outlineVarying.get(numbering.reference)?.[numbering.level];
  if (!varying || !varying.length) return null;
  const fmt = markerRunStyle(node, ctx);
  if (!fmt) return null;
  const run = {};
  for (const key of varying) if (fmt[key] !== undefined) run[key] = fmt[key];
  return Object.keys(run).length ? run : null;
}

function markerGapRun(ps, el, ctx) {
  const fmt = seedFmtFromStyle(computedStyle(el, ctx), ctx);
  if (ps['position'] === 'absolute')                   return tabRun(ctx, fmt);
  if ((cssLengthToTwips(ps['margin-right']) ?? 0) > 0) return makeRun(' ', ctx, fmt);
  return null;
}

/** Wrap inline runs with any ::before / ::after pseudo content for `el`. */
function withPseudoRuns(el, ctx, runs, opts) {
  const before = pseudoRuns(el, 'before', ctx, opts);
  const after  = pseudoRuns(el, 'after', ctx, opts);
  if (!before.length && !after.length) return runs;

  const gap = before.length && runs.length ? markerGapRun(ctx.engine.getPseudoStyle?.(el, 'before') ?? {}, el, ctx) : null;
  return [...before, ...(gap ? [gap] : []), ...runs, ...after];
}

// ─── Native Word lists (numbering.xml) ────────────────────────────────────────
//
// A list whose marker comes from a real `list-style-type` becomes a Word list
// paragraph, so it behaves as a list in the .docx (non-selectable marker, list
// buttons, Enter continues it). Lists the stylesheet draws itself (`ol >
// li::before` counters, `.el-no`, `.el-dash`) keep the literal-run path —
// their text is already correct and a Word marker would double up on it.

/** Word's own bullet glyphs, per CSS list-style-type. */
const BULLET_MARKERS = {
  disc:   { text: '\uF0B7', font: 'Symbol'      },
  circle: { text: 'o',      font: 'Courier New' },
  square: { text: '\uF0A7', font: 'Wingdings'   },
};

/** Word's default bullet ladder, for a nesting depth the markup never declares. */
const BULLET_LADDER = ['disc', 'circle', 'square'];

/** CSS list-style-type → Word numbering format. */
const LIST_NUMBER_FORMATS = {
  'decimal':              LevelFormat.DECIMAL,
  'decimal-leading-zero': LevelFormat.DECIMAL_ZERO,
  'lower-alpha':          LevelFormat.LOWER_LETTER,
  'lower-latin':          LevelFormat.LOWER_LETTER,
  'upper-alpha':          LevelFormat.UPPER_LETTER,
  'upper-latin':          LevelFormat.UPPER_LETTER,
  'lower-roman':          LevelFormat.LOWER_ROMAN,
  'upper-roman':          LevelFormat.UPPER_ROMAN,
};

// Word supports nine list levels (0–8).
const LIST_MAX_LEVEL = 8;
// Indent ladder baked into the definition. Each paragraph's own CSS indent wins
// (see resolveListIndent); this is only Word's fallback, e.g. for items typed
// after export.
const LIST_LEVEL_STEP = 720;

/** Effective CSS list-style-type of a list element (UA default when unset). */
function listStyleTypeOf(listEl, ctx) {
  const t = (computedStyle(listEl, ctx)['list-style-type'] || '').trim().toLowerCase();
  if (t) return t;
  return listEl.tagName.toLowerCase() === 'ol' ? 'decimal' : 'disc';
}

/** Does this element's `::before` print a marker of its own? */
function pseudoPrintsMarker(el, ctx) {
  const content = (ctx.engine.getPseudoStyle?.(el, 'before') ?? {})['content'];
  return !!content && !/^(none|normal|""|'')$/.test(content.trim());
}

/**
 * Whether this <li> becomes a native Word list paragraph: only when nothing else
 * already draws its marker and Word can reproduce the list style.
 */
function usesNativeListMarker(li, listEl, ctx) {
  if (ctx.listMarkers.has(li))     return false;   // a CSS counter or the editor resolved its marker
  if (pseudoPrintsMarker(li, ctx)) return false;   // the item prints its own (`.el-dash`)
  const type = listStyleTypeOf(listEl, ctx);
  return !!(BULLET_MARKERS[type] || LIST_NUMBER_FORMATS[type]);
}

/**
 * The list-style-type at each nesting depth of a list tree. Word needs every
 * level declared up front, so the whole tree is inspected before the first item.
 */
function listTreeTypes(rootList, ctx) {
  const types = [];
  const visit = (listEl, depth) => {
    if (depth > LIST_MAX_LEVEL) return;
    if (!types[depth]) types[depth] = listStyleTypeOf(listEl, ctx);
    // Same nesting rule walkList follows: a list inside an <li>, or a bare
    // sibling of one (invalid HTML the templates rely on).
    listEl.querySelectorAll(':scope > ol, :scope > ul, :scope > li > ol, :scope > li > ul')
      .forEach(child => visit(child, depth + 1));
  };
  visit(rootList, 0);
  return types;
}

/** One level of a numbering definition. `runFmt` keeps the marker on the list's own font/size. */
function numberingLevel(index, type, runFmt, start) {
  const bullet = BULLET_MARKERS[type];
  const run = { ...runFmt, ...(bullet ? { font: bullet.font } : {}) };
  const base = {
    level:     index,
    alignment: AlignmentType.LEFT,
    style:     { run, paragraph: { indent: { left: LIST_LEVEL_STEP * (index + 1), hanging: 360 } } },
  };
  if (bullet) return { ...base, format: LevelFormat.BULLET, text: bullet.text };
  return {
    ...base,
    format: LIST_NUMBER_FORMATS[type] ?? LevelFormat.DECIMAL,
    text:   `%${index + 1}.`,
    ...(index === 0 && start > 1 ? { start } : {}),
  };
}

/**
 * Register (or reuse) the numbering definition for a whole list tree and take a
 * fresh instance of it — identical lists share a definition, and the instance is
 * what restarts each top-level list at 1.
 *
 * `baseDepth` is the depth `rootList` itself sits at, not always 0: a <ul> can
 * hang off a counter-numbered <ol> that registered nothing, and its items are
 * level 0 of their own definition.
 */
function registerListNumbering(rootList, ctx, baseDepth) {
  const reg   = ctx.numbering;
  const types = listTreeTypes(rootList, ctx);
  // Sampled from the first item, not the list: a browser's ::marker inherits
  // from its own <li>, which is where Word-pasted lists carry weight/font.
  const sample = rootList.querySelector(':scope > li') ?? rootList;
  const seed   = markerRunStyle(sample, ctx) ?? {};
  const runFmt = { ...seed, font: seed.font ?? ctx.defaultFont };
  const start = parseInt(rootList.getAttribute('start'), 10);

  const levels = [];
  for (let i = 0; i <= LIST_MAX_LEVEL; i++) {
    // Undeclared depth: the root's format for a numbered list, Word's
    // disc/circle/square ladder for a bulleted one.
    const rootType = types[0];
    const fallback = LIST_NUMBER_FORMATS[rootType] ? rootType : BULLET_LADDER[i % BULLET_LADDER.length];
    levels.push(numberingLevel(i, types[i] || fallback, runFmt, i === 0 && !isNaN(start) ? start : 1));
  }

  const key = JSON.stringify(levels);
  let reference = reg.refByKey.get(key);
  if (!reference) {
    reference = `kvmb-list-${reg.refByKey.size + 1}`;
    reg.refByKey.set(key, reference);
    reg.configs.push({ reference, levels });
  }
  return { reference, instance: reg.nextInstance++, baseDepth };
}

/* ── the advanced editor's outline lists ─────────────────────────────────── */
//
// The editor numbers its own outlines: each <li> carries the marker it shows as
// a CSS string (`list-style-type: "1.1.3 "`), and one outline runs across many
// separate <ol> fragments tied together by a shared instance id. That text used
// to be printed verbatim, which rendered correctly and left Word with no list at
// all — no renumbering, no promote/demote, no list gallery entry.
//
// It does not have to be that way. The editor also stores the DEFINITION behind
// those markers on the outline's root <ol>, and it is a multilevel list in
// everything but name: a format and a pattern per level, its own indents, its
// own marker font. That maps onto a Word multilevel definition directly, and the
// instance id maps onto a Word numbering instance — which is exactly how Word
// itself continues one list across separate runs of paragraphs.

/** The editor's NumberingListType values → Word level formats. Punctuation is
 *  not read from here: the level's own pattern carries it. */
const EDITOR_NUMBER_FORMATS = {
  1: LevelFormat.DECIMAL,     2: LevelFormat.DECIMAL,     3: LevelFormat.DECIMAL,     4: LevelFormat.DECIMAL,
  5: LevelFormat.LOWER_LETTER, 6: LevelFormat.LOWER_LETTER, 7: LevelFormat.LOWER_LETTER, 8: LevelFormat.LOWER_LETTER,
  9: LevelFormat.UPPER_LETTER, 10: LevelFormat.UPPER_LETTER, 11: LevelFormat.UPPER_LETTER, 12: LevelFormat.UPPER_LETTER,
  13: LevelFormat.LOWER_ROMAN, 14: LevelFormat.LOWER_ROMAN, 15: LevelFormat.LOWER_ROMAN, 16: LevelFormat.LOWER_ROMAN,
  17: LevelFormat.UPPER_ROMAN, 18: LevelFormat.UPPER_ROMAN, 19: LevelFormat.UPPER_ROMAN, 20: LevelFormat.UPPER_ROMAN,
};

const TWIPS_PER_INCH_OUTLINE = 1440;

/** The outline definition stored on a list, or null for an ordinary list. */
function readOutlineScheme(listEl) {
  const raw = listEl.getAttribute && listEl.getAttribute('data-editing-info');
  if (!raw || raw.indexOf('kvmbOutlineDef') < 0) return null;

  let parsed;
  try { parsed = JSON.parse(raw); } catch { return null; }

  const scheme = parsed && parsed.kvmbOutlineDef;
  if (!scheme || !Array.isArray(scheme.levels) || !scheme.levels.length) return null;

  return scheme;
}

/**
 * The editor's pattern as Word's `lvlText`.
 *
 * `%1:d.%2:d` and `%1.%2` mean the same numbers; the `:d` says every level is
 * rendered as a decimal whatever its own format is, which is Word's own
 * `isLgl` — reported back through `legal` so the level can set it.
 */
function outlineLevelText(pattern) {
  const text = String(pattern || '');
  return { text: text.replace(/%([1-9])(?::[daAiI])?/g, '%$1'), legal: /%[1-9]:[daAiI]/.test(text) };
}

/** The marker's own run formatting, as the editor stored it. */
function outlineMarkerRun(level, ctx) {
  const run = { font: ctx.defaultFont };
  const marker = level.marker;
  if (!marker) return run;

  if (marker.fontFamily) run.font = pickFont(marker.fontFamily, ctx) || run.font;
  if (marker.fontSize)   { const half = cssFontSizeToHalfPt(marker.fontSize); if (half) run.size = half; }
  if (marker.textColor)  { const hex = cssColorToHex(marker.textColor); if (hex) run.color = hex; }
  if (marker.fontWeight) run.bold = marker.fontWeight === 'bold' || Number(marker.fontWeight) >= 600;
  if (marker.italic)     run.italics = true;

  return run;
}

/** One level of the outline, as a Word numbering level. */
function outlineNumberingLevel(level, index, ctx) {
  const run = outlineMarkerRun(level, ctx);

  // The editor states both indents absolutely, from the text margin, exactly as
  // Word does — so they carry over unchanged rather than being re-derived from
  // the CSS the editor rendered them with.
  const textIndent = typeof level.textIndent === 'number' ? level.textIndent : 0.25 * (index + 1);
  const markerAt   = typeof level.indentAt   === 'number' ? level.indentAt   : textIndent - 0.25;
  const indent = {
    left:    Math.round(textIndent * TWIPS_PER_INCH_OUTLINE),
    hanging: Math.max(0, Math.round((textIndent - markerAt) * TWIPS_PER_INCH_OUTLINE)),
  };

  const base = { level: index, alignment: AlignmentType.LEFT, style: { run, paragraph: { indent } } };

  if (level.type === 'bullet') {
    // A bullet imported from Word goes back as Word's own glyph and font (the editor draws it as
    // Unicode): Word sizes a bulleted line by the marker's font too.
    const word = level.wordBullet;
    if (word && word.text && word.font) {
      return { ...base, style: { ...base.style, run: { ...run, font: word.font } }, format: LevelFormat.BULLET, text: word.text };
    }
    return { ...base, format: LevelFormat.BULLET, text: level.bullet || '\u2022' };
  }

  const { text, legal } = outlineLevelText(level.pattern);

  return {
    ...base,
    format: EDITOR_NUMBER_FORMATS[level.numbering] || LevelFormat.DECIMAL,
    text:   text || `%${index + 1}.`,
    ...(legal ? { isLegalNumberingStyle: true } : {}),
    ...(level.startAt > 1 ? { start: level.startAt } : {}),
  };
}

/**
 * Register (or reuse) the Word definition for one editor outline, and take the
 * instance its fragments share.
 *
 * The instance is keyed on the editor's own instance id, which is what makes
 * "2." and "2.1" keep counting across the separate <ol>s an interruption split
 * them into — the same id the editor derives its own markers from. A list with
 * no id (one the editor built rather than imported) takes a fresh instance, so
 * it starts at 1 as it does on screen.
 */
function registerEditorOutlineNumbering(rootList, scheme, ctx, baseDepth) {
  const reg = ctx.numbering;
  const schemeLevels = scheme.levels
    .slice(0, LIST_MAX_LEVEL + 1)
    .map((level, index) => outlineNumberingLevel(level, index, ctx));

  // The first fragment of a sequence fixes where it starts; later fragments join the same instance and
  // just keep counting. Keyed on the scheme as stored, so a start value does not split the sequence.
  const sequence = rootList.getAttribute('data-kvmb-list-instance');
  const sequenceKey = sequence ? `${JSON.stringify(schemeLevels)}#${sequence}` : null;

  let joined = sequenceKey ? reg.outlineInstances.get(sequenceKey) : undefined;
  if (!joined) {
    // "Start numbering value" and Word's own start-at live on the <ol> as `start`; it is read when the
    // list's first item sits directly in it (an item nested a level down counts from its parent).
    const first = rootList.querySelector(':scope > li') ? parseInt(rootList.getAttribute('start'), 10) : NaN;
    // Any start the list names wins over the stored one — including 1 (and 0), which is how a list
    // whose stored level starts higher is brought back down. A level with no `start` already counts from 1.
    const levels = first >= 0
      ? schemeLevels.map((level, index) => (
        index === 0 && level.format !== LevelFormat.BULLET && (level.start ?? 1) !== first ? { ...level, start: first } : level
      ))
      : schemeLevels;

    const key = JSON.stringify(levels);
    let reference = reg.refByKey.get(key);
    if (!reference) {
      reference = `kvmb-outline-${reg.refByKey.size + 1}`;
      reg.refByKey.set(key, reference);
      reg.configs.push({ reference, levels });
    }

    joined = { reference, instance: reg.nextInstance++, levels };
    if (sequenceKey) reg.outlineInstances.set(sequenceKey, joined);
  }

  // The same indents the definition declares, so the paragraph agrees with it
  // rather than being re-derived from the CSS the editor rendered it with.
  return {
    reference: joined.reference, instance: joined.instance, baseDepth, outline: true,
    indents: joined.levels.map((level) => level.style.paragraph.indent),
  };
}

// ─── Outline numbering (headings/clauses numbered by CSS counters) ────────────
//
// The templates number their outline with CSS counters printed through
// `::before` on plain <div>/<p> — no <ol>/<li> anywhere. Writing those numbers as
// literal text renders correctly, but Word then sees no outline, so inserting a
// clause renumbers nothing. This table maps each class to a Word multilevel
// definition instead, and the marker text is dropped because Word prints it.
//
// Two Word limits leak through:
//  • A level restarts whenever a higher one occurs and docx exposes no
//    `lvlRestart`. The stylesheet never resets el-clause per section, so a clause
//    under a *later* section prints 3.1 in Word but 1.5 in the editor. Every
//    other level's restart matches the stylesheet's counter-reset.
//  • `.el-phase` prints its counter as roman but `.el-step` prints the same one
//    as decimal. One counter cannot carry two formats, so the step level sets
//    isLegalNumberingStyle (`w:isLgl`), forcing its counters to decimal.
const OUTLINE_LEVELS = [
  { cls: 'el-section', format: LevelFormat.UPPER_ROMAN,  text: '%1.'    },
  // Prints "1.1" under a section that prints "I." — hence isLegalNumberingStyle.
  { cls: 'el-clause',  format: LevelFormat.DECIMAL,      text: '%1.%2', legal: true },
  { cls: 'el-group',   format: LevelFormat.UPPER_LETTER, text: '%3.'    },
  // ` ` not a plain space, matching the stylesheet's `"\2013\00a0"` — and
  // NOTHING because the gap is in the text, not a tab to a stop.
  { cls: 'el-phase',   format: LevelFormat.UPPER_ROMAN,  text: 'Phase %4 \u2013\u00a0', suffix: LevelSuffix.NOTHING },
  { cls: 'el-step',    format: LevelFormat.DECIMAL,      text: '%4.%5.', legal: true },
];
const OUTLINE_REF = 'kvmb-outline';

// Sequences numbered by a counter of their own, outside the outline hierarchy
// (Appendix A's standard terms run 1.–14. regardless of the sections above).
const STANDALONE_OUTLINES = [
  { cls: 'el-term', reference: 'kvmb-terms', format: LevelFormat.DECIMAL, text: '%1.', suffix: LevelSuffix.SPACE },
];

/**
 * Register (once) a definition from an outline table and return the handle for
 * `level`. One shared instance keeps the counters running continuously across
 * the whole document, page/section breaks included.
 */
function registerOutlineNumbering(ctx, reference, spec, level) {
  const reg = ctx.numbering;
  let handle = reg.outlines.get(reference);
  if (!handle) {
    const varyingByLevel = [];
    reg.configs.push({
      reference,
      // No `style.paragraph` on purpose: every outline paragraph carries its own
      // CSS indent (see markerIndentProps), and a baked-in ladder would push the
      // ones that sit flush at the margin (`.el-term`) off it.
      // `style.run` is sampled across the whole class, not the element that
      // happened to trigger registration; what the class disagrees on lands in
      // `varying` and is applied per paragraph.
      levels: spec.map((l, i) => {
        const { run, varying } = outlineLevelRun(l.cls, ctx);
        varyingByLevel[i] = varying;
        return {
          level:     i,
          format:    l.format,
          text:      l.text,
          alignment: AlignmentType.LEFT,
          ...(run ? { style: { run } } : {}),
          ...(l.suffix ? { suffix: l.suffix } : {}),
          ...(l.legal  ? { isLegalNumberingStyle: true } : {}),
        };
      }),
    });
    handle = { reference, instance: reg.nextInstance++ };
    reg.outlines.set(reference, handle);
    reg.outlineVarying.set(reference, varyingByLevel);
  }
  return { ...handle, level };
}

/**
 * The Word numbering an outline-numbered block claims, or null when it is not
 * part of one (its `::before` marker is then written as text).
 */
function outlineNumbering(node, ctx) {
  if (!node.classList || !ctx.numbering) return null;

  const level = OUTLINE_LEVELS.findIndex(l => node.classList.contains(l.cls));
  if (level >= 0) return registerOutlineNumbering(ctx, OUTLINE_REF, OUTLINE_LEVELS, level);

  const solo = STANDALONE_OUTLINES.find(l => node.classList.contains(l.cls));
  if (solo) return registerOutlineNumbering(ctx, solo.reference, [solo], 0);

  return null;
}

/**
 * Paragraph options for a block that may be outline-numbered. Word prints the
 * marker for a numbered block, so its `::before` runs must not be written too.
 */
function withOutlineNumbering(node, ctx, runs) {
  const numbering = outlineNumbering(node, ctx);
  // Marker formatting the level could not pin down document-wide.
  const markRun = numbering ? outlineMarkRun(node, ctx, numbering) : null;
  return {
    ...(numbering ? { numbering } : {}),
    ...(markRun ? { run: markRun } : {}),
    children: withHeadingBookmark(node, ctx, numbering ? runs : withPseudoRuns(node, ctx, runs)),
  };
}

// ─── List walking ─────────────────────────────────────────────────────────────

/**
 * Convert a <ol>/<ul> into Paragraph/Table blocks, preserving <li> and bare
 * <p>/<table>/<ol>/<ul> children (invalid but browser-tolerated HTML the
 * templates rely on). `depth` is 0-based nesting; `inherited` is the numbering
 * handle of the top-level list, so a whole tree shares one definition/instance.
 */
function walkList(listEl, ctx, depth, inherited) {
  const blocks = [];
  const isOrdered = listEl.tagName.toLowerCase() === 'ol';

  // Created on first use: a list whose markers all come from CSS counters must
  // not register a definition Word would then show in its list gallery.
  let numbering = inherited;
  const listNumbering = () => (numbering ||= registerListNumbering(listEl, ctx, depth));

  // An outline carries its definition on its root; nested fragments inherit the
  // handle through the caller, so only the root ever registers one.
  const scheme = inherited && inherited.outline ? null : readOutlineScheme(listEl);
  if (scheme) numbering = registerEditorOutlineNumbering(listEl, scheme, ctx, depth);
  const outline = numbering && numbering.outline ? numbering : null;

  for (const child of listEl.childNodes) {
    if (child.nodeType === 3) continue;         // whitespace between items
    if (child.nodeType !== 1) continue;
    if (child.__wordSkip) continue;

    const tag = child.tagName.toLowerCase();

    if (tag === 'li') {
      // An outline item is always native: its marker is the definition's, not
      // the CSS list-style-type usesNativeListMarker inspects — which for these
      // is the rendered string the editor pinned, and no list style at all.
      const native = outline ?? (usesNativeListMarker(child, listEl, ctx) ? listNumbering() : null);
      blocks.push(...listItemBlocks(child, listEl, ctx, depth, isOrdered, native, numbering));
      continue;
    }

    if (tag === 'ol' || tag === 'ul') {          // bare nested list (sibling of <li>)
      blocks.push(...walkList(child, ctx, depth + 1, numbering));
      continue;
    }

    if (tag === 'table') { blocks.push(...tableBlocks(child, ctx)); continue; }

    if (tag === 'br') { blocks.push(spacerParagraph(ctx)); continue; }

    // <p>, headings, and any other block that is a direct child of the list.
    const result = walkNode(child, ctx);
    if (Array.isArray(result)) blocks.push(...result);
    else if (result)           blocks.push(result);
  }

  return blocks;
}

// Block children of an <li>: each starts a line of its own, so none is part of
// the marker's inline run (see leadBlockOf / listItemBlocks).
const LI_BLOCK_TAGS = new Set(['ol', 'ul', 'table', 'p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'figure']);

// The advanced editor exports a list item that runs onto the next page as one
// <li> per page, and marks every one after the first with this. It is the same
// item, so it takes no marker and does not count.
const CONTINUED_ATTR = 'data-kvmb-continued';
const isContinuedItem = (li) => li.hasAttribute(CONTINUED_ATTR);

/**
 * The block that opens a list item and so shares its line with the marker. The
 * editor writes every item as `<li><p>…</p></li>`; without this the marker sat
 * on an empty line and the text was lost. Null when the item holds loose inline
 * content (that is its first line) or opens with something a marker cannot
 * share a line with (a table, a nested list).
 */
function leadBlockOf(li) {
  let lead;
  for (const n of li.childNodes) {
    if (n.nodeType === 3) { if (n.textContent.trim()) return null; continue; }
    if (n.nodeType !== 1) continue;
    const tag = n.tagName.toLowerCase();
    if (!LI_BLOCK_TAGS.has(tag)) {
      if (tag === 'img' || n.textContent.trim() || n.querySelector?.('img')) return null;
      continue;
    }
    if (lead === undefined) lead = (/^(p|h[1-6])$/.test(tag) || (tag === 'div' && !hasBlockChild(n))) ? n : null;
  }
  return lead ?? null;
}

/**
 * The blocks one <li> becomes: its marker paragraph, then the rest of its
 * content in document order. A multi-paragraph item's later paragraphs carry no
 * marker but sit on the item's text column, as in the browser; nested lists
 * continue at the next depth.
 */
function listItemBlocks(li, listEl, ctx, depth, isOrdered, native, numbering) {
  const lead = leadBlockOf(li);
  const blocks = [listItemParagraph(li, listEl, ctx, depth, isOrdered, native, lead)];
  const listInset = cssLeftOffset(li, ctx);

  for (const child of li.children) {
    if (child === lead || child.__wordSkip) continue;
    const tag = child.tagName.toLowerCase();
    if (tag === 'ol' || tag === 'ul') { blocks.push(...walkList(child, ctx, depth + 1, numbering)); continue; }
    if (!LI_BLOCK_TAGS.has(tag)) continue;   // inline content is already on the marker's line
    if (tag === 'table') { blocks.push(...tableBlocks(child, ctx)); continue; }
    const result = walkNode(child, ctx, { listInset });
    if (Array.isArray(result)) blocks.push(...result);
    else if (result)           blocks.push(result);
  }
  return blocks;
}

/**
 * Build the Paragraph for a single <li>. `native` is the numbering handle when
 * Word draws the marker itself; otherwise the marker is written as literal runs.
 * `lead` is the block that opens the item (see leadBlockOf), whose text,
 * alignment and spacing then make up the marker's line.
 */
function listItemParagraph(li, listEl, ctx, depth, isOrdered, native = null, lead = null) {
  const liS = computedStyle(li, ctx);
  const fmt = seedFmtFromStyle(liS, ctx);   // underline/strike included
  if (liS['background-color']) { const bg = cssColorToHex(liS['background-color']); if (bg) fmt.shading = { type: ShadingType.CLEAR, fill: bg }; }

  // Leading marker run. `list-style-type: none` yields no glyph — an empty run
  // plus a tab would push the item's own `li::before` marker (`.el-dash`'s "– ")
  // a tab stop right of where the CSS puts it. A native list writes no marker
  // run at all, since Word prints one and both together would double up. A
  // continued item has no marker of either kind: its number printed on the
  // page the item began on.
  const continued = isContinuedItem(li);
  const marker = native || continued ? null : (ctx.listMarkers.get(li) ?? (isOrdered ? nativeOrderedMarker(li, listEl, ctx) : null));
  const glyph  = native || continued ? null : (marker ?? (isOrdered ? null : bulletGlyph(computedStyle(listEl, ctx)['list-style-type'])));
  const markerRuns = glyph ? [makeRun(glyph, ctx, fmt), tabRun(ctx, fmt)] : [];

  // The marker's line: the lead block's content, else the item's own inline
  // content (nested blocks excluded); bookmark if TOC target.
  const lineS = lead ? computedStyle(lead, ctx) : liS;
  const body  = lead
    ? withHeadingBookmark(lead, ctx, withPseudoRuns(lead, ctx, inlineRuns(lead, ctx, seedFmtFromStyle(lineS, ctx))))
    : inlineRunsExcludingBlocks(li, ctx, fmt);
  const inline = withHeadingBookmark(li, ctx, withPseudoRuns(li, ctx, body, { counters: false }));

  // Hanging indent so wrapped text aligns past the marker — Word's own marker
  // hangs like a literal one, so a native item asks for the same gutter. An
  // editor marker keeps the editor's geometry exactly, into the margin included.
  // An outline item takes the geometry its own level declares — the same
  // numbers the numbering definition carries. A paragraph indent overrides the
  // definition in Word, so deriving one from the CSS instead put the whole
  // outline right of where the editor draws it, and gave each level a
  // different gap between its marker and its text.
  const outlineIndent = native && native.outline
    ? (native.indents[Math.min(Math.max(0, depth - native.baseDepth), native.indents.length - 1)] ?? null)
    : null;

  // A continued item is the rest of one begun on an earlier page, so it sits
  // where that item's later paragraphs do (see listItemBlocks), hanging nothing.
  const indent = continued
    ? { left: cssLeftOffset(li, ctx), hanging: 0 }
    : outlineIndent ?? (ctx.editorMarkers?.has(li)
      ? { left: cssLeftOffset(li, ctx), hanging: glyph ? editorMarkerHanging(glyph, fmt, ctx) : 0 }
      : resolveListIndent(listEl, li, ctx, depth, marker, markerRuns.length > 0 || !!native));
  // The lead block's own margin moves its text further in, as in the browser.
  const left = indent.left + (lead ? boxLeftInset(lead, ctx) : 0);

  return new Paragraph({
    ...tocOutlineProps(li, ctx),
    ...(lead ? tocOutlineProps(lead, ctx) : {}),
    ...paginationProps(li, ctx),
    ...(lead ? paginationProps(lead, ctx) : {}),
    ...(native && !continued ? { numbering: {
      reference: native.reference,
      level:     Math.min(Math.max(0, depth - native.baseDepth), LIST_MAX_LEVEL),
      instance:  native.instance,
    } } : {}),
    alignment: resolveAlignment(lineS),
    spacing:   resolveSpacing(lineS, ctx, { applyMinAfter: true, node: lead ?? li }),
    ...authoredMark(lineS, ctx),
    indent:    { left, hanging: indent.hanging },
    border:    resolveBorder(liS) ?? (lead ? resolveBorder(lineS) : undefined),
    shading:   resolveBgShading(liS) ?? (lead ? resolveBgShading(lineS) : undefined),
    tabStops:  [{ type: TabStopType.LEFT, position: left }],
    children:  [...markerRuns, ...inline],
  });
}

// Gutter past an editor marker's estimated width, so a font wider than the
// estimate still leaves the marker's tab a stop to reach.
const EDITOR_MARKER_CLEARANCE = 60;

/**
 * Hanging indent for a marker the editor printed itself. The editor draws it as
 * a browser `outside` marker — flush against the item's text, whatever the
 * list's padding — so the gutter is the marker's own width.
 */
function editorMarkerHanging(glyph, fmt, ctx) {
  return Math.round(approxTextTwips(`${glyph} `, fmt, ctx) * 1.1) + EDITOR_MARKER_CLEARANCE;
}

/** Rough advance width (twips) of `text` in its run's size — enough to size a marker gutter. */
function approxTextTwips(text, fmt, ctx) {
  const pt = (fmt.size ?? ctx.defaultFontSizePt * 2) / 2;
  let em = 0;
  for (const ch of text) {
    if (/[\s.,:;()[\]'"|!ilIjft]/.test(ch)) em += 0.3;
    else if (/[mwMW]/.test(ch))              em += 0.85;
    else if (/[A-Z]/.test(ch))               em += 0.68;
    else                                     em += 0.56;
  }
  return Math.round(em * pt * 20 * (fmt.bold ? 1.08 : 1));
}

/** Collect inline runs of an element, skipping any block-level child subtrees. */
function inlineRunsExcludingBlocks(el, ctx, fmt) {
  const clone = el.cloneNode(true);
  clone.querySelectorAll([...LI_BLOCK_TAGS].join(', ')).forEach(n => n.remove());
  const runs = inlineRuns(clone, ctx, fmt);
  return runs;
}


function nativeOrderedMarker(li, listEl, ctx) {
  const type = computedStyle(listEl, ctx)['list-style-type'] || 'decimal';
  if (type === 'none') return null;

  const items = [...listEl.children].filter(c => c.tagName.toLowerCase() === 'li' && !isContinuedItem(c));
  const idx = items.indexOf(li);
  if (idx < 0) return null;

  // `start` on the list and `value` on the item both move the count, as in HTML.
  const start = parseInt(listEl.getAttribute('start'), 10);
  const own   = parseInt(li.getAttribute('value'), 10);
  const n = !isNaN(own) ? own : (isNaN(start) ? 1 : start) + idx;

  const text = formatCounterValue(n, type);
  return text ? `${text}.` : null;
}

function bulletGlyph(listStyleType) {
  if (listStyleType === 'circle') return '◦';
  if (listStyleType === 'square') return '▪';
  if (listStyleType === 'none')   return '';
  return '•';
}

// A CSS string marker in an element's own inline style — how the advanced
// editor writes the marker it rendered (`list-style-type: "1.1.3 "`).
const CSS_STRING_LIST_STYLE = /(?:^|;)\s*list-style-type\s*:\s*("(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*')/i;

/** The marker text of an editor-numbered <li> (CSS escapes resolved), or null when it carries none. */
function cssStringListMarker(li) {
  const m = CSS_STRING_LIST_STYLE.exec(li.getAttribute('style') || '');
  if (!m) return null;
  return m[1].slice(1, -1)
    .replace(/\\([0-9a-f]{1,6}\s?|[\s\S])/gi, (_, esc) => {
      if (!/^[0-9a-f]/i.test(esc)) return esc;
      const cp = parseInt(esc, 16);
      return cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : '�';
    })
    .trim();
}

// ─── Paragraph property helpers ───────────────────────────────────────────────

function resolveAlignment(s) {
  const v = s['text-align'] || '';
  if (v === 'center')  return AlignmentType.CENTER;
  if (v === 'right')   return AlignmentType.RIGHT;
  if (v === 'justify') return AlignmentType.JUSTIFIED;
  return AlignmentType.LEFT;
}

/** Alignment from own text-align, else a nested <center>/aligned child (e.g. <h1><center>…). */
function resolveAlignmentWithWrapper(node, s, ctx) {
  if (s['text-align'] && s['text-align'] !== 'start' && s['text-align'] !== 'left') {
    return resolveAlignment(s);
  }
  // A single <center> wrapper (possibly nested) forces center alignment.
  if (node.querySelector && node.querySelector('center')) return AlignmentType.CENTER;
  // Otherwise inherit an explicit text-align from a lone element child.
  const elChildren = [...node.children];
  if (elChildren.length === 1) {
    const cs = computedStyle(elChildren[0], ctx);
    const cv = cs['text-align'];
    if (cv === 'center' || cv === 'right' || cv === 'justify') return resolveAlignment(cs);
  }
  return resolveAlignment(s);
}

// Compaction scales for Word export (docx only; editor/Preview/PDF unaffected).
const COMPACT_MARGIN_SCALE = 0.7;  // scale margin/padding
const COMPACT_LINE_SCALE   = 0.9;  // scale line-height
const COMPACT_DEFAULT_LINE = 1.15; // default line multiple


function effectiveMarginBottom(el, ctx) {
  const s = computedStyle(el, ctx);
  const own = cssLengthToTwips(s['margin-bottom'] || s['margin-block-end']) ?? 0;

  const display = s['display'] || '';
  if (/flex|grid|table/.test(display)) return own;
  if ((cssLengthToTwips(s['padding-bottom']) ?? 0) > 0) return own;
  if (s['border-bottom'] || s['border']) return own;

  const kids = [...(el.children || [])].filter(c => computedStyle(c, ctx)['display'] !== 'none');
  const last = kids[kids.length - 1];
  return last ? Math.max(own, effectiveMarginBottom(last, ctx)) : own;
}


function collapsedMarginTop(node, marginTop, ctx) {
  if (!node || marginTop <= 0) return marginTop;
  let prev = node.previousElementSibling;
  while (prev && computedStyle(prev, ctx)['display'] === 'none') prev = prev.previousElementSibling;
  if (!prev) return marginTop;
  return Math.max(0, marginTop - effectiveMarginBottom(prev, ctx));
}

function resolveSpacing(s, ctx, { applyMinAfter = false, node = null } = {}) {
  const sp = {};
  const compact = !!ctx.compact;
  // Fold CSS margin+padding into Word's before/after spacing (Word has no padding).
  const px = ctx.defaultFontSizePt;
  const sum = (...vals) => {
    let total = 0, any = false;
    for (const v of vals) { const t = cssLengthToTwips(v, px); if (t !== null) { total += t; any = true; } }
    return any ? total : null;
  };
  const rawTop = sum(s['margin-top'] || s['margin-block-start']);
  const padTop = sum(s['padding-top']);
  let before = (rawTop === null && padTop === null)
    ? null
    : collapsedMarginTop(node, rawTop ?? 0, ctx) + (padTop ?? 0);
  let after  = sum(s['margin-bottom'] || s['margin-block-end'],   s['padding-bottom']);
  if (compact) {
    if (before !== null) before = Math.round(before * COMPACT_MARGIN_SCALE);
    if (after  !== null) after  = Math.round(after  * COMPACT_MARGIN_SCALE);
  }
  if (before !== null) sp.before = before;
  if (after  !== null) sp.after  = after;

  // Raise a too-tight (or missing) bottom margin to the configured floor.
  const minAfter = applyMinAfter ? (ctx.minParaAfter ?? 0) : 0;
  if (minAfter > 0 && (sp.after ?? 0) < minAfter) sp.after = minAfter;

  // 'atLeast' is a floor Word may grow, moving every page break after it.
  const lineRule = ctx.pageFidelity ? 'exact' : 'atLeast';
  const lh = s['line-height'];
  const own = ctx.pageFidelity ? null : wordLineRule(s);
  if (own) {
    sp.line     = own.line;
    sp.lineRule = own.rule;
  } else if (lh && lh !== 'normal') {
    const num = parseFloat(lh);
    if (!isNaN(num)) {
      if (/px|pt|em|rem|cm|mm|in/.test(lh)) {
        const t = cssLengthToTwips(lh, ctx.defaultFontSizePt);
        if (t) { sp.line = t; sp.lineRule = lineRule; }
      } else {
        const mult    = compact ? Math.max(1, num * COMPACT_LINE_SCALE) : num;
        const halfPt  = cssFontSizeToHalfPt(s['font-size'], ctx.defaultFontSizePt);
        const fontPt  = halfPt ? halfPt / 2 : ctx.defaultFontSizePt;
        sp.line     = Math.round(mult * fontPt * 20);
        sp.lineRule = lineRule;
      }
    }
  } else if (compact) {
    // No line-height in the source: Word would default to single spacing. Set an
    // explicit tight multiple so body paragraphs pack a little more densely.
    sp.line     = Math.round(COMPACT_DEFAULT_LINE * 240);
    sp.lineRule = 'auto';
  }
  return Object.keys(sp).length ? sp : undefined;
}

// A paragraph imported from Word: its own line rule, "<line> <rule> <px>" (see the editor's keepFormat.ts).
const WORD_LINE_VAR = '--kvmb-word-line';
const WORD_LINE_VALUE = /^(\d+)\s+(auto|exact|atLeast)\s+(\S+)$/;

/**
 * Word's own line rule for a paragraph that still has the line-height it was imported with. Word
 * then sizes the line itself, from every font on it, list markers included, as the original did.
 */
function wordLineRule(s) {
  const m = WORD_LINE_VALUE.exec((s[WORD_LINE_VAR] || '').trim());
  if (!m || m[3] !== (s['line-height'] || '').trim()) return null;
  return { line: Number(m[1]), rule: m[2] };
}

const KEEP_ATTR = 'data-kvmb-keep';

/**
 * Word's pagination controls for one block. Widow control is on by default in
 * Word, which repaginates an already-laid-out document, so fidelity mode
 * disables it; the keep rules come from the editor's own layout pass.
 */
function paginationProps(node, ctx) {
  const props = {};
  const keep = node && node.getAttribute ? (node.getAttribute(KEEP_ATTR) || '') : '';

  // Word's default, which the editor lays out by too; a paragraph imported with it off says so.
  if (ctx.pageFidelity) props.widowControl = false;
  else if (ctx.asAuthored) props.widowControl = !keep.includes('nowidow');
  if (keep.includes('next')) props.keepNext = true;
  if (keep.includes('lines')) props.keepLines = true;

  // An author's own break, not one layout produced.
  const s = node ? computedStyle(node, ctx) : null;
  const breakBefore = s && (s['break-before'] || s['page-break-before']);
  if (breakBefore === 'page' || breakBefore === 'always') props.pageBreakBefore = true;

  return props;
}

/** The font of a paragraph's mark, which alone sizes a line holding no text. */
function paragraphMarkRun(s, ctx) {
  const font = s['font-family'] ? pickFont(s['font-family'], ctx) : undefined;
  const size = s['font-size'] ? cssFontSizeToHalfPt(s['font-size'], ctx.defaultFontSizePt) : undefined;
  return font || size ? { ...(font ? { font } : {}), ...(size ? { size } : {}) } : undefined;
}

/** The mark's font, for an authored paragraph only. */
function authoredMark(s, ctx) {
  const run = ctx.asAuthored ? paragraphMarkRun(s, ctx) : undefined;
  return run ? { run } : {};
}

/**
 * An editor paragraph's own geometry, as Word spells it: spacing and line height, indents
 * (Word's negative ones included) and the mark's font.
 */
function authoredParagraphProps(node, s, ctx) {
  const indent = resolveIndent(s, true);
  const run = paragraphMarkRun(s, ctx);
  // The editor pushes text to the margin with a wide word-spacing gap; Word does it with a tab to a right stop.
  const rightTab = [...node.querySelectorAll('[style*="word-spacing"]')].some(el => isTabGap(el, ctx));

  return {
    spacing: resolveSpacing(s, ctx, { node }),
    ...(indent ? { indent } : {}),
    ...(run ? { run } : {}),
    ...(rightTab ? { tabStops: [{ type: TabStopType.RIGHT, position: pageContentWidth(node, ctx) }] } : {}),
  };
}

/** The narrowest `word-spacing` gap (px) the editor draws for a tab: a single space is never wider than a few. */
const TAB_GAP_PX = 40;

/**
 * A gap the editor draws for a Word tab in a header or footer: whitespace only, spread out by a wide
 * `word-spacing`. Word has a real tab for it, which an HTML space of any width cannot be.
 */
function isTabGap(el, ctx) {
  if (!el.closest?.('.header, .footer')) return false;
  if (!el.textContent || /[^\s ]/.test(el.textContent)) return false;

  return parseFloat(computedStyle(el, ctx)['word-spacing']) >= TAB_GAP_PX;
}

function markerIndentProps(node, s, ctx) {
  const indent = resolveIndent(s, ctx.asAuthored);

  // The marker box is either a real child (`<span class="el-no">`) or — as the
  // engagement-letter templates actually write it — an absolutely positioned
  // `::before`. Both are laid out inside the block's own left padding.
  const ps = ctx.engine.getPseudoStyle?.(node, 'before') ?? {};
  const pseudoMarker = ps['position'] === 'absolute' && !!ps['content'];
  const childMarker  = [...(node.children || [])]
    .some(c => computedStyle(c, ctx)['position'] === 'absolute');
  if (!pseudoMarker && !childMarker) return { indent };

  // Text column = margin-left + padding-left; the marker prints at the pseudo's
  // own `left` offset inside that padding box (`.el-sub::before { left: 34px }`
  // hangs only 25px, not the full 59px, so its wrapped lines still line up).
  const marginLeft  = cssLengthToTwips(s['margin-left'])  ?? 0;
  const paddingLeft = cssLengthToTwips(s['padding-left']) ?? 0;
  const left = marginLeft + paddingLeft;
  if (left <= 0) return { indent };

  // `hanging` is the gutter the marker's tab crosses, so it must never be 0 — the
  // tab would overshoot its stop. 0 means the marker overlaps the text: hang it all.
  const markerLeft = pseudoMarker ? (cssLengthToTwips(ps['left']) ?? 0) : 0;
  const hanging = Math.max(0, paddingLeft - markerLeft) || left;

  // `firstLine` and `hanging` are the same OOXML attribute — keeping both would
  // let a stray text-indent cancel the hanging indent.
  const merged = { ...(indent || {}), left, hanging };
  delete merged.firstLine;

  return {
    indent:   merged,
    tabStops: [{ type: TabStopType.LEFT, position: left }],
  };
}

/**
 * Move a block onto the text column of the list item it continues (see
 * listItemBlocks); its own margin then counts from there, as in the browser.
 */
function withListInset(props, inset) {
  if (!inset) return props;
  const indent   = { ...(props.indent ?? {}), left: (props.indent?.left ?? 0) + inset };
  const tabStops = props.tabStops?.map(t => ({ ...t, position: t.position + inset }));
  return { ...props, indent, ...(tabStops ? { tabStops } : {}) };
}

function resolveIndent(s, allowNegative = false) {
  const indent = {};
  const sum = (...vals) => {
    let total = 0, any = false;
    for (const v of vals) { const t = cssLengthToTwips(v); if (t !== null) { total += t; any = true; } }
    return any ? total : null;
  };
  const left  = sum(s['margin-left'],  s['padding-left']);
  const right = sum(s['margin-right'], s['padding-right']);
  const fi    = cssLengthToTwips(s['text-indent']);
  // Word's own negative indents arrive as negative margins; only an authored paragraph keeps them.
  if (left  !== null && (left  > 0 || (allowNegative && left  < 0))) indent.left  = left;
  if (right !== null && (right > 0 || (allowNegative && right < 0))) indent.right = right;
  // A negative text-indent pulls the first line left of the block, which OOXML
  // spells `hanging` — w:firstLine is unsigned and Word's writer rejects a
  // negative outright, taking the whole document down with it.
  if (fi !== null && fi > 0) indent.firstLine = fi;
  if (fi !== null && fi < 0) indent.hanging   = -fi;
  return Object.keys(indent).length ? indent : undefined;
}

function resolveBgShading(s) {
  const bg = s['background-color'] || s['background'];
  if (!bg) return undefined;
  const fill = cssColorToHex(bg);
  return fill ? { type: ShadingType.CLEAR, fill } : undefined;
}

function resolveBorder(s) {
  const border = {};
  ['top','bottom','left','right'].forEach(side => {
    const val = s[`border-${side}`] || s['border'];
    if (val) border[side] = cssBorderToDocx(val);
  });
  return Object.keys(border).length ? border : undefined;
}

// Fallback ladder step (twips ≈ 0.35") for a list the CSS leaves flush against
// the margin — pasted content, or a template that indents lists some other way.
const LIST_STEP = 500;
// How far a real list marker (`list-style: disc outside`) hangs to the left of
// its text. CSS puts it in the list's own padding, which has no Word equivalent;
// 0.25" is what Word itself uses for a bulleted paragraph.
const LIST_MARKER_GUTTER = 360;

/** Left inset (twips) an element's own box contributes: margin-left + padding-left. */
function boxLeftInset(el, ctx) {
  const s = computedStyle(el, ctx);
  return (cssLengthToTwips(s['margin-left']) ?? 0) + (cssLengthToTwips(s['padding-left']) ?? 0);
}

/**
 * Total left inset (twips) of `el` from the text margin it is laid out against.
 * The walk stops at the page — and at a table cell, whose padding Word already
 * applies as a cell margin, so counting it here would indent the text twice.
 */
function cssLeftOffset(el, ctx) {
  let total = 0;
  for (let n = el; n && n.nodeType === 1; n = n.parentElement) {
    if (n.classList?.contains(ctx.pageClass)) break;
    const tag = n.tagName.toLowerCase();
    if (tag === 'td' || tag === 'th' || tag === 'table') break;
    total += boxLeftInset(n, ctx);
  }
  return total;
}

function resolveListIndent(listEl, liEl, ctx, depth, marker, hasMarkerRun) {
  let left = cssLeftOffset(liEl, ctx);

  // An absolutely positioned ::before is laid out inside the <li>'s own left
  // padding (`ol > li::before { left: 0; width: 34px }`), so it hangs by exactly
  // that padding less its own offset — see markerIndentProps, same idiom.
  const ps = ctx.engine.getPseudoStyle?.(liEl, 'before') ?? {};
  const liPad = cssLengthToTwips(computedStyle(liEl, ctx)['padding-left']) ?? 0;
  const pseudoMarker = ps['position'] === 'absolute' && !!ps['content'] && liPad > 0;

  let hanging = pseudoMarker
    ? Math.max(0, liPad - (cssLengthToTwips(ps['left']) ?? 0))
    : (hasMarkerRun ? Math.min(LIST_MARKER_GUTTER, left) : 0);

  if (left <= 0) {
    const isLettered = marker && /^[a-z]+\)/i.test(marker.trim());
    const level = (marker && /^\d/.test(marker.trim()))
      ? marker.replace(/\.+$/, '').split('.').length - 1
      : depth;
    left    = LIST_STEP * (level + 1) + (isLettered ? LIST_STEP : 0);
    hanging = isLettered ? 360 : Math.max(360, Math.min(650, left));
  }

  return { left, hanging };
}

// ─── Blockquote ──────────────────────────────────────────────────────────────

function blockquoteParagraphs(node, ctx, s) {
  const leftBorderVal = s['border-left'] || s['border'];
  const border = leftBorderVal
    ? cssBorderToDocx(leftBorderVal)
    : { style: BorderStyle.SINGLE, size: 6, color: '4472C4' };

  const indent = cssLengthToTwips(s['margin-left'] || s['padding-left']) ?? 720;
  const fg     = cssColorToHex(s['color']) ?? '666666';

  const make = runs => new Paragraph({
    indent: { left: indent },
    border: { left: { ...border, space: 12 } },
    shading: resolveBgShading(s),
    children: runs,
  });

  const blocks = [];
  node.childNodes.forEach(c => {
    if (c.nodeType === 3 && c.textContent.trim()) {
      blocks.push(make([new TextRun({ text: c.textContent.replace(/\s+/g, ' ').trim(), font: ctx.defaultFont, color: fg })]));
    } else if (c.nodeType === 1) {
      blocks.push(make(inlineRuns(c, ctx, { color: fg })));
    }
  });
  return blocks;
}

// ─── Table ────────────────────────────────────────────────────────────────────

/**
 * A letterhead table from a header/footer. Its `<img>` cells have to be fetched
 * and decoded before the table can be built, which the synchronous body-table
 * path can't do, so they are resolved up front and handed to convertTable.
 * Borders are forced off rather than merely defaulted off: a letterhead is a
 * layout grid, not a real table, and drawing a box around the logo and address
 * is never wanted — not even if the page CSS happens to put a border on cells.
 */
async function convertTableWithImages(tableEl, ctx) {
  const imageRuns = new Map();
  for (const img of tableEl.querySelectorAll('img')) {
    const run = await imgToImageRun(img, ctx);
    if (run) imageRuns.set(img, run);
  }
  return convertTable(tableEl, ctx, { imageRuns, forceBorder: { style: BorderStyle.NONE } });
}

function followedByBreak(el) {
  for (let n = el.nextSibling; n; n = n.nextSibling) {
    if (n.nodeType === 3) {
      if (!n.textContent.trim()) continue;   // insignificant whitespace
      return false;
    }
    if (n.nodeType === 1) return n.tagName.toLowerCase() === 'br';
  }
  return false;
}

/**
 * A table plus the empty paragraph that gives it clear space underneath.
 * Doubles as a separator: two adjacent tables with no paragraph between them
 * are merged into one table by Word.
 */
function tableBlocks(tableEl, ctx) {
  const table = convertTable(tableEl, ctx);
  if (!table) return [];
  if (followedByBreak(tableEl)) return [table];
  // Zero-height line + `after` spacing, so the gap is exactly TABLE_AFTER_GAP
  // rather than that plus a full empty text line. An editor document has no such gap.
  return [table, new Paragraph({
    spacing:  { before: 0, after: ctx.asAuthored ? 0 : TABLE_AFTER_GAP, line: 20, lineRule: 'exact' },
    children: [],
  })];
}

/**
 * @param {object} [opts]
 * @param {Map<Element, ImageRun>} [opts.imageRuns]  Pre-resolved runs for `<img>` cells
 * @param {object} [opts.defaultBorder]              Border for cells the CSS leaves unstyled
 * @param {object} [opts.forceBorder]                Border applied regardless of the CSS
 */
/**
 * A table's own rows, those of its head, bodies and foot. `querySelectorAll('tr')` would also return the
 * rows of a table nested in one of its cells, which then count twice: once in the cell that holds them and
 * once as rows of the outer table.
 */
function ownRows(tableEl) {
  const isRow = el => el.tagName.toLowerCase() === 'tr';
  const rows = [];

  for (const child of tableEl.children) {
    const tag = child.tagName.toLowerCase();

    if (tag === 'tr') rows.push(child);
    else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') rows.push(...[...child.children].filter(isRow));
  }

  return rows;
}

/** A row's own cells, not those of a table nested in one of them. */
function ownCells(tr) {
  return [...tr.children].filter(el => /^t[dh]$/i.test(el.tagName));
}

function convertTable(tableEl, ctx, opts = {}) {
  const { imageRuns, forceBorder, defaultBorder = { style: BorderStyle.SINGLE, size: 4, color: 'CCCCCC' } } = opts;
  const ts     = computedStyle(tableEl, ctx);
  const wAttr  = tableEl.getAttribute('width');
  const tablePct = wAttr && wAttr.endsWith('%') ? parseFloat(wAttr) : (ts['width']?.endsWith('%') ? parseFloat(ts['width']) : null);
  const tableW = cssLengthToTwips(ts['width']) ?? null;

  // Printable width of the page this table sits on (portrait vs landscape), so
  // percentage column widths resolve to concrete DXA sizes under FIXED layout.
  const contentW = pageContentWidth(tableEl, ctx);
  const tableTwips = tableW ?? Math.round(contentW * ((tablePct ?? 100) / 100));

  // One consistent DXA width per column (not mixed PERCENTAGE + DXA per cell),
  // which stops Word ballooning unspecified columns and squashing the rest.
  const columnWidths = computeColumnWidths(tableEl, ctx, tableTwips);

  const specs = [];
  // Rows each grid column is still covered for by a rowspan cell above. Such a row's HTML omits
  // that cell, so its own cells start further along the grid than their order says.
  const covered = [];
  ownRows(tableEl).forEach(tr => {
    const trS  = computedStyle(tr, ctx);
    const trBg = cssColorToHex(trS['background-color'] || trS['background']);
    const cells = [];
    const opened = [];
    // The whole box a row is held to (a cover, a divider card), cell margins included.
    let rowTotal = 0;
    let cellMarginsTallest = 0;

    let colIdx = 0;
    ownCells(tr).forEach(td => {
      const isHeader = td.tagName.toLowerCase() === 'th';
      const tdS      = computedStyle(td, ctx);

      while ((covered[colIdx] ?? 0) > 0) colIdx++;
      const colSpanN = parseInt(td.getAttribute('colspan')) || 1;
      // Sum this cell's span across the resolved column-width array (DXA), so
      // every cell uses the SAME width basis — no PERCENTAGE/DXA mixing.
      let cellTwips = 0;
      for (let k = 0; k < colSpanN; k++) cellTwips += columnWidths[colIdx + k] ?? 0;
      const cellW = cellTwips > 0 ? { size: cellTwips, type: WidthType.DXA } : undefined;
      const rowSpanN = parseInt(td.getAttribute('rowspan')) || 1;
      for (let k = 0; k < colSpanN; k++) opened[colIdx + k] = rowSpanN - 1;
      colIdx += colSpanN;

      // Outside the report templates a cell that declares no fill has none, so
      // it shows the page background rather than an opaque white block.
      const bgRaw = tdS['background-color'] || tdS['background'];
      const bgHex = bgRaw     ? cssColorToHex(bgRaw)
                  : isHeader  ? (ctx.templateTheme ? ACCENT_ORANGE : trBg)
                  : trBg      ?? (ctx.templateTheme ? 'FFFFFF' : undefined);

      // An editor cell takes Word's own default margins (Normal Table) wherever it declares none.
      const sideways = side => side === 'left' || side === 'right';
      const pad = side => cssLengthToTwips(tdS[`padding-${side}`] || tdS['padding'])
        ?? (ctx.asAuthored ? (sideways(side) ? WORD_CELL_MARGIN : 0) : sideways(side) ? 120 : 60);
      const margins = { top: pad('top'), bottom: pad('bottom'), left: pad('left'), right: pad('right') };
      // What a share-of-the-cell margin inside it is a share of.
      td.__kvmbTextWidth = Math.max(0, cellTwips - margins.left - margins.right);

      // A cell's height includes its padding only under border-box. A cell that spans rows leaves the rows
      // it covers to their own.
      cellMarginsTallest = Math.max(cellMarginsTallest, margins.top + margins.bottom);
      const declaredH = cssLengthToTwips(tdS['height']);
      if (declaredH && rowSpanN <= 1) {
        rowTotal = Math.max(rowTotal, tdS['box-sizing'] === 'border-box' ? declaredH : declaredH + margins.top + margins.bottom);
      }

      // Borders
      const mkBorder = side => {
        if (forceBorder) return forceBorder;
        const val = tdS[`border-${side}`] || tdS['border'] || longhandBorder(tdS, side)
          || ts[`border-${side}`] || ts['border'] || longhandBorder(ts, side);
        return val ? cssBorderToDocx(val) : defaultBorder;
      };

      // Vertical align. A browser centres a cell that sets none, as the editor shows it.
      const vaMap = { top: 'top', middle: 'center', bottom: 'bottom' };
      const va    = vaMap[tdS['vertical-align']] ?? (ctx.asAuthored ? 'center' : undefined);

      // Colspan / rowspan
      const colSpan = parseInt(td.getAttribute('colspan')) || 1;
      const rowSpan = parseInt(td.getAttribute('rowspan')) || 1;

      const seed = seedFmtFromStyle(tdS, ctx);
      if (isHeader && (ctx.templateTheme || !tdS['font-weight'])) seed.bold = true;

      cells.push(new TableCell({
        width:       cellW,
        margins,
        shading:     bgHex ? { fill: bgHex, type: ShadingType.CLEAR } : undefined,
        borders:     { top: mkBorder('top'), bottom: mkBorder('bottom'), left: mkBorder('left'), right: mkBorder('right') },
        verticalAlign: va,
        columnSpan:  colSpan > 1 ? colSpan : undefined,
        rowSpan:     rowSpan > 1 ? rowSpan : undefined,
        children:    cellParagraphs(td, ctx, tdS, seed, imageRuns),
      }));
    });

    // A row's own height is its whole box too.
    rowTotal = Math.max(rowTotal, cssLengthToTwips(trS['height']) ?? 0);

    // A row whose every cell is covered by a rowspan above is an empty <tr>; it still counts as a row, or the
    // spanning cell stretches over the next real row and that row's cells land beyond the grid.
    const fullyCovered = !cells.length && covered.some(left => left > 0);

    for (let c = 0; c < covered.length; c++) if (covered[c] > 0) covered[c]--;
    opened.forEach((rowsLeft, c) => { if (rowsLeft > 0) covered[c] = rowsLeft; });

    if (cells.length || fullyCovered) {
      specs.push({
        cells,
        header: ownCells(tr).some(cell => cell.tagName.toLowerCase() === 'th'),
        total: rowTotal,
        margins: cellMarginsTallest,
      });
    }
  });

  if (!specs.length) return null;

  // Heights that together fill a page leave Word no room for its own rounding or the two one-point
  // paragraphs after the table, and the last row lands on a page of its own. A table in a page of its own
  // is held a little short of the page; one inside a cell is not measured against it.
  let scale = 1;
  if (!tableEl.closest('td, th')) {
    const total = specs.reduce((sum, spec) => sum + spec.total, 0);
    const budget = pageContentHeight(tableEl, ctx) - TABLE_PAGE_SLACK;
    if (total > budget) scale = budget / total;
  }

  // cantSplit: a row that doesn't fit in the remaining space moves the whole
  // row to the next page. Word adds the tallest cell margin to a row's height, so that comes off here.
  const rows = specs.map(spec => {
    const value = Math.floor(spec.total * scale) - spec.margins;

    return new TableRow({
      tableHeader: spec.header,
      height: value > 0 ? { value, rule: HeightRule.ATLEAST } : undefined,
      cantSplit: true,
      children: spec.cells,
    });
  });

  // FIXED layout + explicit columnWidths makes Word honour the computed widths
  // instead of auto-sizing columns to their content (which balloons long cells).
  return new Table({
    width:  { size: tableTwips, type: WidthType.DXA },
    columnWidths,
    layout: TableLayoutType.FIXED,
    // Center every table horizontally on the page. Tables are sized to a fixed DXA
    // width (often narrower than the printable area), which Word left-aligns by
    // default; CENTER balances the leftover space on both sides.
    alignment: AlignmentType.CENTER,
    rows,
  });
}

/** Pre-resolved ImageRuns for the `<img>`s in a cell, in document order. */
function cellImageRuns(td, imageRuns) {
  if (!imageRuns?.size) return [];
  return [...td.querySelectorAll('img')].map(img => imageRuns.get(img)).filter(Boolean);
}

/**
 * The paragraphs making up one cell. Block children each get their own
 * paragraph — a letterhead's address cell holds one <div> per address line, and
 * folding them into a single paragraph runs the lines together into one wrapped
 * blob. Cells whose content is purely inline stay a single paragraph.
 */
function cellParagraphs(td, ctx, tdS, seed, imageRuns) {
  // A letterhead table pre-resolves its own images and prepends them here. The
  // inline collector now emits images too (see prepareImageRuns), so those
  // elements are marked claimed to stop the picture being drawn twice.
  const images = cellImageRuns(td, imageRuns);
  if (images.length) for (const img of td.querySelectorAll('img')) ctx.imageRuns?.delete(img);
  const para = children => new Paragraph({ alignment: resolveAlignment(tdS), children });

  if (hasBlockChild(td)) {
    const blocks = walkBlock(td, ctx, { atStart: 'drop' });
    if (blocks.length) return images.length ? [para(images), ...blocks] : blocks;
  }
  return [para([...images, ...withPseudoRuns(td, ctx, inlineRuns(td, ctx, seed))])];
}

/**
 * Resolve a table's column widths (twips) from its first row: width-less columns
 * split the leftover percentage evenly, and colspan is expanded to one entry per
 * grid column.
 */
function computeColumnWidths(tableEl, ctx, tableTwips) {
  const firstRow = ownRows(tableEl)[0];
  if (!firstRow) return [tableTwips];

  const cells = ownCells(firstRow);
  // Expand into per-grid-column slots, recording each slot's requested fraction
  // (0..1 of the table) or null when unspecified.
  const slots = [];
  for (const c of cells) {
    const span = parseInt(c.getAttribute('colspan')) || 1;
    const wRaw = computedStyle(c, ctx)['width'];
    let frac = null;
    if (wRaw?.endsWith('%'))      frac = parseFloat(wRaw) / 100;
    else if (wRaw) { const t = cssLengthToTwips(wRaw); if (t) frac = t / tableTwips; }
    // Spread a spanning cell's fraction evenly across the columns it covers.
    for (let k = 0; k < span; k++) slots.push(frac === null ? null : frac / span);
  }

  const specified = slots.filter(f => f !== null).reduce((a, f) => a + f, 0);
  const unspecCount = slots.filter(f => f === null).length;
  const leftover = Math.max(0, 1 - specified);
  const each = unspecCount ? leftover / unspecCount : 0;

  // Normalise so the fractions sum to 1 (guards against widths that over/undershoot).
  const resolved = slots.map(f => (f === null ? each : f));
  const total = resolved.reduce((a, f) => a + f, 0) || 1;
  return resolved.map(f => Math.max(1, Math.round((f / total) * tableTwips)));
}

// ─── CSS value converters ─────────────────────────────────────────────────────

function cssColorToHex(val) {
  if (!val || val === 'transparent' || val === 'inherit' || val === 'initial') return null;

  const h6 = val.match(/^#?([0-9a-f]{6})$/i);
  if (h6) return h6[1].toUpperCase();

  const h3 = val.match(/^#([0-9a-f]{3})$/i);
  if (h3) return h3[1].split('').map(c => c + c).join('').toUpperCase();

  const rgb = val.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:[,/]\s*([\d.]+%?)\s*)?\)/);
  if (rgb) {
    // A fully transparent colour has no Word equivalent and must read as "no
    // colour", not as black. The browser build got this from the canvas probe
    // (alpha 0 returned null); the table path has to check it explicitly.
    if (rgb[4] !== undefined) {
      const raw = rgb[4];
      const alpha = raw.endsWith('%') ? parseFloat(raw) / 100 : parseFloat(raw);
      if (!isNaN(alpha) && alpha === 0) return null;
    }
    return [rgb[1],rgb[2],rgb[3]].map(n=>parseInt(n).toString(16).padStart(2,'0')).join('').toUpperCase();
  }

  // Named colour lookup. The browser build probed a canvas here, which jsdom
  // does not implement — without this table every named colour resolves to null
  // and is silently dropped.
  const named = NAMED_COLORS[String(val).trim().toLowerCase()];
  if (named) return named;

  return null;
}

function cssFontSizeToHalfPt(val, inheritedPt = 12) {
  if (!val) return null;
  const num = parseFloat(val);
  if (isNaN(num)) return null;
  if (val.endsWith('pt'))  return Math.round(num * 2);
  if (val.endsWith('px'))  return Math.round(num * 0.75 * 2);
  if (val.endsWith('em'))  return Math.round(num * inheritedPt * 2);
  if (val.endsWith('rem')) return Math.round(num * 16 * 0.75 * 2);
  if (val.endsWith('%'))   return Math.round((num / 100) * inheritedPt * 2);
  return null;
}

function cssLengthToTwips(val, inheritedPt = 12) {
  if (!val) return null;
  const num = parseFloat(val);
  if (isNaN(num) || num === 0) return num === 0 ? 0 : null;
  if (val.endsWith('in'))  return Math.round(num * 1440);
  if (val.endsWith('cm'))  return Math.round(num * 567);
  if (val.endsWith('mm'))  return Math.round(convertMillimetersToTwip(num));
  if (val.endsWith('pt'))  return Math.round(num * 20);
  if (val.endsWith('px'))  return Math.round(num * 0.75 * 20);
  if (val.endsWith('em'))  return Math.round(num * inheritedPt * 20);
  if (val.endsWith('rem')) return Math.round(num * 12 * 20);
  return null;
}

/** One side's value of a 1-4 value box property ("1px 0 2px"), colours with spaces kept whole. */
function boxSide(value, side) {
  const parts = (value || '').match(/[a-z-]+\([^)]*\)|[^\s]+/gi) || [];
  if (!parts.length) return null;
  const at = { top: 0, right: 1, bottom: 2, left: 3 }[side];
  const pick = [[0, 0, 0, 0], [0, 1, 0, 1], [0, 1, 2, 1], [0, 1, 2, 3]][Math.min(parts.length, 4) - 1];
  return parts[pick[at]];
}

/** A side's border written as longhands (`border-width`, `border-top-style` …), as a shorthand. */
function longhandBorder(s, side) {
  const part = kind => s[`border-${side}-${kind}`] || boxSide(s[`border-${kind}`], side);
  const style = part('style');
  if (!style) return null;
  if (style === 'none' || style === 'hidden') return 'none';
  return `${part('width') || '1px'} ${style} ${part('color') || ''}`.trim();
}

function cssBorderToDocx(val) {
  if (!val || val === 'none' || val === '0') return { style: BorderStyle.NONE };
  const styleMap = {
    solid: BorderStyle.SINGLE, dashed: BorderStyle.DASHED,
    dotted: BorderStyle.DOTTED, double: BorderStyle.DOUBLE,
    groove: BorderStyle.THREE_D_ENGRAVE, ridge: BorderStyle.THREE_D_EMBOSS,
  };
  let bStyle = BorderStyle.SINGLE;
  Object.keys(styleMap).forEach(k => { if (val.includes(k)) bStyle = styleMap[k]; });

  const px  = val.match(/(\d+(?:\.\d+)?)px/);
  const pt  = val.match(/(\d+(?:\.\d+)?)pt/);
  const sizePt = px ? parseFloat(px[1]) * 0.75 : pt ? parseFloat(pt[1]) : 1;
  const size   = Math.max(1, Math.round(sizePt * 8));

  const colorMatch = val.match(/#[0-9a-f]{3,6}/i) || val.match(/rgb[a]?\([^)]+\)/i);
  const color = colorMatch ? cssColorToHex(colorMatch[0]) ?? 'auto' : 'auto';

  return { style: bStyle, size, color };
}

function resolveUnderlineStyle(tdStyle, tdColor) {
  const styleMap = {
    solid: UnderlineType.SINGLE, double: UnderlineType.DOUBLE,
    dotted: UnderlineType.DOTTED, dashed: UnderlineType.DASH,
    wavy: UnderlineType.WAVE,
  };
  const type  = styleMap[tdStyle] ?? UnderlineType.SINGLE;
  const color = tdColor ? cssColorToHex(tdColor) : undefined;
  return { type, ...(color ? { color } : {}) };
}
export { exportDocxNode, renderDocx, parseHtml, cssColorToHex, cssFontSizeToHalfPt, cssLengthToTwips, CSSEngine, computeListNumbering, computeCounterState, formatCounterValue, renderContentValue };
