/**
 * Floating objects → real Word drawings.
 *
 * The editor sends a floating text box as a marker element carrying its own
 * record:
 *
 *   <div data-kvmb-floating="{ id, x, y, width, height, ... }" style="...">
 *
 * The inline style is how a browser draws it; this file ignores it completely
 * and reads the record, because a converter that inferred a Word anchor from
 * CSS would be guessing at the author's intent. Geometry arrives in EMU, which
 * is what DrawingML stores, so there is no conversion to get wrong.
 *
 * What comes out is a `w:drawing/wp:anchor` holding a `wps:wsp` text-box shape
 * — the thing Word opens as a movable text box. Emphatically NOT a `w:tbl`: a
 * table is flow content, and Word would lay it out where the text put it rather
 * than where the author placed it.
 *
 * @module
 */
import {
  Paragraph,
  WpsShapeRun,
  HorizontalPositionRelativeFrom,
  VerticalPositionRelativeFrom,
  TextWrappingType,
} from 'docx';

/** Marks a floating object and carries its record. Matches the editor's contract. */
const FLOATING_ATTR = 'data-kvmb-floating';

const EMU_PER_PX = 9525;
const EMU_PER_PT = 12700;

/**
 * A paragraph that holds anchors and nothing else.
 *
 * An anchored drawing has to hang off some paragraph, but a floating object is
 * not flow content and must not push the header's text down a line. One twip of
 * exact line height is the same trick the letterhead logo uses — see
 * LETTERHEAD_FLOAT in html-to-docx.js.
 */
const ANCHOR_PARAGRAPH_SPACING = { before: 0, after: 0, line: 20, lineRule: 'exact' };

/** What the model's `relativeTo` means to `wp:positionH` / `wp:positionV`. */
const HORIZONTAL_RELATIVE = {
  page: HorizontalPositionRelativeFrom.PAGE,
  margin: HorizontalPositionRelativeFrom.MARGIN,
  paragraph: HorizontalPositionRelativeFrom.COLUMN,
};

const VERTICAL_RELATIVE = {
  page: VerticalPositionRelativeFrom.PAGE,
  margin: VerticalPositionRelativeFrom.MARGIN,
  paragraph: VerticalPositionRelativeFrom.PARAGRAPH,
};

/**
 * Wrapping. Only `none` is authored in the editor, but an imported document may
 * carry any of these and they survive the round trip.
 *
 * `behind` and `inFront` are not wrap types in OOXML — both are `wrapNone`, told
 * apart by the anchor's `behindDoc` flag.
 */
const WRAP_TYPE = {
  none: TextWrappingType.NONE,
  square: TextWrappingType.SQUARE,
  topAndBottom: TextWrappingType.TOP_AND_BOTTOM,
  behind: TextWrappingType.NONE,
  inFront: TextWrappingType.NONE,
};

/** The record one marker element carries, or null if it is not a marker. */
function readFloatingRecord(el) {
  if (!el || el.nodeType !== 1 || !el.getAttribute) return null;

  const raw = el.getAttribute(FLOATING_ATTR);
  if (!raw) return null;

  try {
    const record = JSON.parse(raw);
    return record && typeof record === 'object' ? record : null;
  } catch {
    // A marker whose record will not parse is still the author's text; the
    // caller falls back to converting it as ordinary content rather than
    // dropping it on the floor.
    return null;
  }
}

/** Every floating marker inside `root`, outermost first. */
function findFloatingMarkers(root) {
  if (!root || !root.querySelectorAll) return [];
  return [...root.querySelectorAll(`[${FLOATING_ATTR}]`)];
}

const hexOf = (color) => {
  const value = String(color || '').trim().replace(/^#/, '');
  return /^[0-9a-fA-F]{6}$/.test(value) ? value.toUpperCase() : null;
};

/**
 * Word's own clamp on a shape outline: thinner than a quarter point does not
 * print, thicker than six points is rejected by the UI.
 */
function outlineWidthEmu(points) {
  const width = Number.isFinite(points) ? points : 0;
  return Math.round(Math.min(6, Math.max(0.25, width)) * EMU_PER_PT);
}

/**
 * Correct the shape's fill, which the docx library gets wrong.
 *
 * `ShapeProperties` pushes an `<a:noFill/>` whenever an outline is present —
 * the element belongs inside the outline, not beside it — and then appends any
 * `<a:solidFill>` *after* `<a:ln>`. That leaves two fill choices in a slot that
 * allows one, in an order `CT_ShapeProperties` does not permit. Word resolves
 * it by taking the first and silently dropping the author's fill, so a box with
 * both a background and a border comes out transparent. Verified in Word (COM):
 * `Shape.Fill.Visible` reads false.
 *
 * So the children are put back in schema order: xfrm, prstGeom, one fill, ln.
 */
function correctShapeFill(shapeRun) {
  const spPr = findComponent(shapeRun, 'wps:spPr');
  if (!spPr || !Array.isArray(spPr.root)) return shapeRun;

  const keyOf = (child) => (child && child.rootKey) || '';
  const noFill = spPr.root.find((child) => keyOf(child) === 'a:noFill');
  const solidFill = spPr.root.find((child) => keyOf(child) === 'a:solidFill');
  const line = spPr.root.find((child) => keyOf(child) === 'a:ln');

  // Nothing to reorder unless the library emitted the spurious pair.
  if (!noFill || !solidFill) return shapeRun;

  const rest = spPr.root.filter(
    (child) => child !== noFill && child !== solidFill && child !== line,
  );

  spPr.root = line ? [...rest, solidFill, line] : [...rest, solidFill];

  return shapeRun;
}

/** Depth-first search of a docx component tree for one element name. */
function findComponent(node, rootKey) {
  if (!node || typeof node !== 'object') return null;
  if (node.rootKey === rootKey) return node;
  if (!Array.isArray(node.root)) return null;

  for (const child of node.root) {
    const found = findComponent(child, rootKey);
    if (found) return found;
  }

  return null;
}

/**
 * One floating record as a Word drawing.
 *
 * `children` are the paragraphs the caller built from the marker's own HTML, so
 * the box's rich text is converted by exactly the same code as the rest of the
 * document.
 */
function floatingShapeRun(record, children) {
  const style = record.style || {};
  const border = style.border || {};
  const insets = style.insets || {};

  const fill = hexOf(style.fill);
  const outlineColor = hexOf(border.color);
  const wrapMode = record.wrapMode || 'none';

  const shape = new WpsShapeRun({
    type: 'wps',
    // Divided back out of EMU because the library multiplies by 9525 and
    // rounds; an integer EMU therefore arrives as itself.
    transformation: {
      width: (record.width || 0) / EMU_PER_PX,
      height: (record.height || 0) / EMU_PER_PX,
      ...(record.rotation ? { rotation: record.rotation / 60000 } : {}),
    },
    floating: {
      horizontalPosition: {
        relative: HORIZONTAL_RELATIVE[record.relativeTo] || HorizontalPositionRelativeFrom.PAGE,
        offset: Math.round(record.x || 0),
      },
      verticalPosition: {
        relative: VERTICAL_RELATIVE[record.relativeTo] || VerticalPositionRelativeFrom.PAGE,
        offset: Math.round(record.y || 0),
      },
      wrap: { type: WRAP_TYPE[wrapMode] ?? TextWrappingType.NONE },
      behindDocument: wrapMode === 'behind',
      allowOverlap: true,
      layoutInCell: true,
      lockAnchor: record.locked === true,
      ...(Number.isFinite(record.zIndex) && record.zIndex > 0
        ? { zIndex: record.zIndex }
        : {}),
    },
    children: children.length ? children : [new Paragraph({})],
    // What makes Word treat the shape as a text box rather than a drawing.
    nonVisualProperties: { txBox: '1' },
    bodyProperties: {
      // The box is the size the author dragged it to; Word must not resize it
      // to fit the text, which would move the bottom edge away from the model.
      noAutoFit: true,
      verticalAnchor: style.verticalAlign === 'center' ? 'ctr' : style.verticalAlign === 'bottom' ? 'b' : 't',
      margins: {
        top: Math.round(insets.top || 0),
        bottom: Math.round(insets.bottom || 0),
        left: Math.round(insets.left || 0),
        right: Math.round(insets.right || 0),
      },
    },
    ...(outlineColor
      ? {
          outline: {
            type: 'solidFill',
            solidFillType: 'rgb',
            value: outlineColor,
            width: outlineWidthEmu(border.width),
          },
        }
      : {}),
    ...(fill ? { solidFill: { type: 'rgb', value: fill } } : {}),
  });

  return correctShapeFill(shape);
}

/**
 * The anchors for one region, and the paragraph that carries them.
 *
 * `convertChildren` turns a marker's inner HTML into docx paragraphs; it is
 * injected so this module never has to know how the rest of the document is
 * converted. Every marker is flagged `__wordSkip` so the ordinary walk cannot
 * also emit it as a div — which is what would put a floating box back into the
 * flow it was placed out of.
 */
function floatingParagraphs(container, convertChildren) {
  const runs = floatingRuns(container, convertChildren);
  if (!runs.length) return [];

  return [new Paragraph({ spacing: ANCHOR_PARAGRAPH_SPACING, children: runs })];
}

/** The anchors alone, for a caller that hangs them on a paragraph of its own. */
function floatingRuns(container, convertChildren) {
  const runs = [];

  for (const marker of findFloatingMarkers(container)) {
    const record = readFloatingRecord(marker);
    if (!record) continue;

    marker.__wordSkip = true;
    runs.push(floatingShapeRun(record, convertChildren(marker)));
  }

  return runs;
}

export {
  FLOATING_ATTR,
  ANCHOR_PARAGRAPH_SPACING,
  readFloatingRecord,
  findFloatingMarkers,
  floatingShapeRun,
  floatingParagraphs,
  floatingRuns,
  correctShapeFill,
  outlineWidthEmu,
};
