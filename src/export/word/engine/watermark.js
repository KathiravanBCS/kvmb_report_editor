/**
 * The page watermark as Word's own VML header shape (PowerPlusWaterMarkObject /
 * WordPictureWatermark), so Word's Watermark menu can edit or remove it.
 */
import { ImportedXmlComponent, Paragraph, hashedId } from 'docx';
import { ANCHOR_PARAGRAPH_SPACING } from './floating-objects.js';

/** Word's own values for Semitransparent and Washout. */
const SEMITRANSPARENT_OPACITY = '.5';
const WASHOUT = 'gain="19661f" blacklevel="22938f"';
const DIAGONAL_ROTATION = 315;
const DEFAULT_COLOR = 'C0C0C0';
/** Word's largest shape: 22 inches a side. */
const MAX_SHAPE_PT = 1584;

const TEXT_SHAPETYPE =
  '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">' +
  '<v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/>' +
  '<v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/>' +
  '<v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/>' +
  '<v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas>' +
  '<v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>' +
  '<v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>' +
  '<o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';

const PICTURE_SHAPETYPE =
  '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">' +
  '<v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>' +
  '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>' +
  '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>' +
  '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>' +
  '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>';

const escapeXml = (value) =>
  String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const positive = (value) => {
  const number = Number(value);
  return Number.isFinite(number) && number > 0 ? number : null;
};

/** Shrunk as a whole to Word's largest shape, so the text keeps its proportions. */
function fitBox(width, height) {
  const scale = Math.min(1, MAX_SHAPE_PT / Math.max(width, height));
  return { width: width * scale, height: height * scale };
}

/** A family name safe inside the textpath's quoted `font-family`. */
const fontName = (family) => String(family || '').replace(/["';\\]/g, '').trim() || 'Calibri';

/**
 * The watermark spec, with its picture loaded, or null when there is nothing
 * Word can draw. `loadPicture(src)` resolves to `{ data, type, natural }` or
 * null; `toHex` turns a CSS colour into hex.
 */
async function resolveWatermark(spec, { loadPicture, toHex }) {
  if (!spec) return null;

  const width = positive(spec.widthPt);
  if (!width) return null;

  if (spec.kind === 'image') {
    if (!spec.imageUrl) return null;

    const picture = await loadPicture(spec.imageUrl);
    if (!picture) return null;

    const { natural } = picture;
    const height = natural?.width > 0 ? (width * natural.height) / natural.width : positive(spec.heightPt);
    if (!height) return null;

    return { kind: 'image', ...fitBox(width, height), washout: spec.washout !== false, picture };
  }

  const text = String(spec.text || '').trim();
  const height = positive(spec.heightPt);
  if (!text || !height) return null;

  return {
    kind: 'text',
    text,
    ...fitBox(width, height),
    font: fontName(spec.fontFamily),
    color: (spec.color ? toHex(spec.color) : null) ?? DEFAULT_COLOR,
    semitransparent: spec.semitransparent !== false,
    rotation: spec.layout === 'horizontal' ? 0 : DIAGONAL_ROTATION,
  };
}

/** Centred on the page, behind the text — where the editor draws it. */
function shapeStyle(mark) {
  return [
    'position:absolute',
    'margin-left:0',
    'margin-top:0',
    `width:${mark.width.toFixed(2)}pt`,
    `height:${mark.height.toFixed(2)}pt`,
    ...(mark.rotation ? [`rotation:${mark.rotation}`] : []),
    'z-index:-251658752',
    'mso-position-horizontal:center',
    'mso-position-horizontal-relative:page',
    'mso-position-vertical:center',
    'mso-position-vertical-relative:page',
  ].join(';');
}

function textShapeXml(mark, seq) {
  const fill = mark.semitransparent ? `<v:fill opacity="${SEMITRANSPARENT_OPACITY}"/>` : '';
  const textStyle = `font-family:&quot;${escapeXml(mark.font)}&quot;;font-weight:bold;font-size:1pt`;

  return (
    TEXT_SHAPETYPE +
    `<v:shape id="PowerPlusWaterMarkObject${seq + 1}" o:spid="_x0000_s${2049 + seq}" type="#_x0000_t136" ` +
    `style="${shapeStyle(mark)}" o:allowincell="f" fillcolor="#${mark.color}" stroked="f">` +
    `${fill}<v:textpath style="${textStyle}" string="${escapeXml(mark.text)}"/>` +
    '<w10:wrap anchorx="page" anchory="page"/></v:shape>'
  );
}

/**
 * `rId{fileName}` is the placeholder docx itself writes for an image: at pack
 * time it gives the header a relationship to the picture and swaps in its id.
 */
function pictureShapeXml(mark, seq, fileName) {
  return (
    PICTURE_SHAPETYPE +
    `<v:shape id="WordPictureWatermark${seq + 1}" o:spid="_x0000_s${2049 + seq}" type="#_x0000_t75" ` +
    `style="${shapeStyle(mark)}" o:allowincell="f">` +
    `<v:imagedata r:id="rId{${fileName}}" o:title=""${mark.washout ? ` ${WASHOUT}` : ''}/>` +
    '<w10:wrap anchorx="page" anchory="page"/></v:shape>'
  );
}

/**
 * The watermark's zero-height header paragraph. `seq` keeps each section's
 * shape id unique, since every section's header carries its own copy.
 */
function watermarkParagraph(mark, seq) {
  const media =
    mark.kind === 'image'
      ? { type: mark.picture.type, fileName: `${hashedId(mark.picture.data)}.${mark.picture.type}`, data: mark.picture.data }
      : null;

  const shape = media ? pictureShapeXml(mark, seq, media.fileName) : textShapeXml(mark, seq);
  const run = ImportedXmlComponent.fromXmlString(`<w:r><w:rPr><w:noProof/></w:rPr><w:pict>${shape}</w:pict></w:r>`).root[0];

  if (media) {
    // What ImageRun does: the picture has to be in the package for the id to resolve.
    const prepForXml = run.prepForXml.bind(run);
    run.prepForXml = (context) => {
      context.file.Media.addImage(media.fileName, media);
      return prepForXml(context);
    };
  }

  return new Paragraph({ spacing: ANCHOR_PARAGRAPH_SPACING, children: [run] });
}

export { resolveWatermark, watermarkParagraph };
