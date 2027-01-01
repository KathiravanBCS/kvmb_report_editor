// Imports .docx content into the editor and reports unsupported Word features.
// This keeps the conversion pipeline focused on the final HTML, page layout, and warnings.

import { zipSync } from 'fflate';

import { convertDocxToHtml } from '../../export/word/importFromWord';

import type { HeaderFooterState } from '../header-footer/headerFooter';
import type { WatermarkSet } from '../page-design/pageDesign';
import type { FloatingObject } from '../floating/model';
import type { PageSetup } from '../pagination/pageGeometry';

import { applyFrontPictures, readFrontPictures, TWIPS_PER_PX } from './anchoredPictures';
import { convertBitmapMetafiles } from './metafilePictures';
import { importRunningRegions } from './wordDocument';
import { reviveLiteralNumbering } from './wordDocument';
import { applyHardBreaks } from './paginationRules';
import { applyPaginationRules } from './paginationRules';
import { withDocumentMarks } from './documentMarks';
import { hasRunSpacing, resolveRunSpacing } from './runSpacing';
import { tagSectionStarts } from './sectionBreaks';
import { fitSectionsToPage } from './sectionFit';
import { reviveLists } from './wordDocument';
import { readWordNumbering } from './wordDocument';
import { readDocxLayout, readDocxPackage } from './wordDocument';
import { adoptChainedLevelZero } from './wordDocument';
import { chainOutlineLists, lastOutlineChain } from './outlineChain';
import { restoreTableHeaders } from './tableHeaders';
import { floatingImportWarnings } from './floatingObjects';
import { stripWordToc } from './tableOfContents';
import type { StrippedToc } from './tableOfContents';
import { readWordReferences, resolveReferenceAnchors, withReferenceAnchors } from './wordReferences';
import type { DocxPackage, DocxSection } from './wordDocument';
import type { PendingSectionRunning } from './sectionRunning';

interface DocxImportResult {
    html: string;
    pageSetup: PageSetup;
    headerFooter: HeaderFooterState;
    /** Word's floating text boxes, as the editor's own floating layer. */
    floatingObjects: FloatingObject[];
    /** Word's page background colour, or '' when the document paints none. */
    background: string;
    watermarks: WatermarkSet;
    /** The headers and footers of Word's sections, waiting for the pages each covers. */
    sectionRunning?: PendingSectionRunning;
    warnings: string[];
    sections: DocxSection[];
    /** Where Word's contents page was, once removed. Null when it had none. */
    toc: StrippedToc | null;
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const fieldNames = (doc: Document): Set<string> => {
    const names = new Set<string>();

    const add = (instruction: string | null) => {
        const name = instruction?.trim().split(/\s+/)[0];
        if (name) names.add(name.toUpperCase());
    };

    for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, 'instrText'))) {
        add(el.textContent);
    }
    for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, 'fldSimple'))) {
        add(el.getAttributeNS(W_NS, 'instr'));
    }

    return names;
};

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

const scanForLosses = (
    pkg: DocxPackage,
    tocRemoved: boolean,
    floatingImported: number
): string[] => {
    const doc = pkg.xml('word/document.xml');
    if (!doc) return [];

    const warnings: string[] = [];
    const count = (ns: string, name: string) => doc.getElementsByTagNameNS(ns, name).length;

    const fields = fieldNames(doc);

    // Only a TOC the strip left behind is a loss worth naming.
    if (fields.has('TOC') && !tocRemoved) {
        warnings.push(
            'The table of contents was imported as plain text. Its page numbers are the ones ' +
                'Word calculated and will not follow the editor’s own pagination. Delete those ' +
                'lines and insert a contents page from the Insert tab instead.'
        );
    }

    if (count(W_NS, 'ins') + count(W_NS, 'del') > 0) {
        warnings.push(
            'This document has tracked changes. Accept or reject them in Word before importing — ' +
                'the imported text shows the current state only.'
        );
    }

    /*
     * Only the body's text boxes are still flattened. The running regions'
     * are imported as real floating objects — see import/floatingObjects.ts —
     * and are already out of the part by the time this counts what is left.
     */
    const flattened = count(W_NS, 'txbxContent');

    if (flattened > 0) {
        warnings.push(
            'Text boxes in the body of the document were imported as ordinary paragraphs in the ' +
                'flow of the page. Text boxes in the header and footer keep their position.'
        );
    }

    if (floatingImported > 0) {
        warnings.push(
            `${floatingImported} floating text box${floatingImported == 1 ? '' : 'es'} in the ` +
                `header or footer ${floatingImported == 1 ? 'was' : 'were'} imported with ` +
                `${floatingImported == 1 ? 'its' : 'their'} position and size. Double-click the ` +
                'header to move or edit them.'
        );
    }

    if (count(W_NS, 'tblpPr') > 0) {
        warnings.push('Floating tables were imported inline, in the position they appear in the text.');
    }

    if (count(A_NS, 'srcRect') > 0) {
        warnings.push(
            'Some pictures were cropped in Word. The full picture was imported — re-crop it in ' +
                'the editor if you need the trimmed version.'
        );
    }

    const metafileInHeader = Object.keys(pkg.parts).some(
        (path) => /^word\/media\//.test(path) && /\.(emf|wmf)$/i.test(path)
    );

    if (metafileInHeader) {
        warnings.push(
            'This document uses Windows metafile pictures (EMF/WMF) — often a logo in the ' +
                'header. Browsers cannot display them, so each is kept as a blank area of the ' +
                'same size, holding the page layout. Re-insert them as PNG or JPEG.'
        );
    }

    return warnings;
};

interface DocxImportOptions {
    /** False leaves the file's comments out; its footnotes still come across. */
    comments?: boolean;
}

export const importDocx = async (
    file: Blob,
    { comments = true }: DocxImportOptions = {}
): Promise<DocxImportResult> => {
    const pkg = await readDocxPackage(file);

    // A logo kept as a bitmap inside an EMF becomes a PNG before anything renders the package. The body
    // is rendered from the file, so the file is rebuilt from the package when one was converted.
    const convertedMetafiles = await convertBitmapMetafiles(pkg);
    const source = convertedMetafiles ? new Blob([zipSync(pkg.parts, { level: 0 })]) : file;

    const layout = readDocxLayout(pkg);

    // Footnote and comment bodies are read from their own parts, and anchors
    // for them planted in the text, before the render — docx-preview keeps
    // neither in a form that survives the flatten. See wordReferences.ts.
    const read = readWordReferences(pkg);
    const references = comments ? read : { ...read, comments: [] };

    const { html: flattened, warnings: bodyWarnings } = await convertDocxToHtml(
        await withDocumentMarks(await withReferenceAnchors(source, references), {
            sections: layout.sections.length > 1,
            runSpacing: hasRunSpacing(pkg.text('word/document.xml')),
        }),
        { layoutWidthPx: Math.round(layout.contentWidthPx) }
    );

    // Before anything else reads the HTML, or the heading walk offers Word's
    // stale rows back to the editor's own TOC as entries.
    const stripped = stripWordToc(tagSectionStarts(applyHardBreaks(resolveRunSpacing(flattened))), pkg);

    const numbering = readWordNumbering(pkg);

    // An outline Word split across two numbering definitions is rejoined first,
    // so reviveLists sees one list and numbers "2." and "2.1" from the same
    // counter. Reads the list attributes only, so it has to run after the
    // flatten and before anything consumes them.
    const chained = chainOutlineLists(
        // Word's repeat-header flag, which docx-preview drops, put back as a
        // real <thead> so it survives the round trip out to .docx again.
        // Matched by table position, so it goes before any step that could
        // add or drop one.
        restoreTableHeaders(applyPaginationRules(stripped.html, pkg), pkg)
    );

    // The headings moved onto the sub-list's level 0; the definition they were
    // numbered by has to move with them, or they show a default-sized number in
    // the placeholder's column instead of their own.
    adoptChainedLevelZero(numbering, lastOutlineChain());

    // Real Word lists first, so paragraphs that already number themselves are
    // never mistaken for typed-in numbering.
    const revived = reviveLists(chained, numbering.byNumId, numbering.restartsByNumId);
    const literal = reviveLiteralNumbering(revived);

    // Only the document's own page breaks are kept: with Word's geometry reproduced (paragraphGeometry.ts)
    // the layout finds Word's other boundaries itself, and they stay free to move as the text is edited.

    // Last, on the finished markup: the comment markers are placed by splitting
    // text nodes, so every rewrite that reshapes runs has to be behind us.
    const holder = document.createElement('div');
    holder.innerHTML = literal.html;

    // Pictures Word anchors in front of the text go back out of the line, before a section fit measures it.
    const front = readFrontPictures(pkg, {
        leftMarginPx: layout.pageSetup.margins.left / TWIPS_PER_PX,
        contentWidthPx: layout.contentWidthPx,
    });
    applyFrontPictures(holder, front.pictures);

    const fitted = fitSectionsToPage(holder, layout.sections, layout.governing);
    const resolved = resolveReferenceAnchors(holder, references);
    const html = holder.innerHTML;

    const running = await importRunningRegions(
        pkg,
        layout.sections,
        Math.round(layout.contentWidthPx)
    );

    const warnings = [
        ...(read.comments.length > references.comments.length
            ? ['Comments in the Word file were removed from the imported document.']
            : []),
        ...layout.warnings,
        ...(fitted
            ? [
                  `${fitted} table${fitted == 1 ? '' : 's'} from sections with smaller margins ` +
                      `${fitted == 1 ? 'was' : 'were'} scaled to fit inside the main section’s margins.`,
              ]
            : []),
        ...(front.unplaced
            ? [
                  `${front.unplaced} picture${front.unplaced == 1 ? ' was' : 's were'} positioned in Word ` +
                      'relative to the page or its top margin. The editor cannot place that, so ' +
                      `${front.unplaced == 1 ? 'it was' : 'they were'} imported in the line of text.`,
              ]
            : []),
        ...scanForLosses(pkg, !!stripped.toc, running.floatingObjects.length),
        ...floatingImportWarnings(running.floatingObjects),
        ...(stripped.toc
            ? [
                  'Word’s table of contents was left out — its page numbers were the ones Word ' +
                      'calculated. A contents page has been placed where it sat, which fills ' +
                      'itself in from the document’s own headings and pagination.',
              ]
            : []),
        ...bodyWarnings,
        ...running.warnings,
        ...resolved.warnings,
        ...(literal.converted
            ? [
                  `${literal.converted} run${literal.converted == 1 ? '' : 's'} of numbering had ` +
                      'been typed into the text rather than applied by Word. They are real lists ' +
                      'now, so they renumber as you edit.',
              ]
            : []),
    ];

    return {
        html,
        // The running regions are placed by the section that declared them, which
        // is not always the one that governs the page size.
        pageSetup: {
            ...layout.pageSetup,
            ...(running.headerDistance == undefined
                ? {}
                : { headerDistance: running.headerDistance }),
            ...(running.footerDistance == undefined
                ? {}
                : { footerDistance: running.footerDistance }),
        },
        headerFooter: running.headerFooter,
        floatingObjects: running.floatingObjects,
        background: running.background,
        watermarks: running.watermarks,
        sectionRunning: running.sectionRunning,
        sections: layout.sections,
        toc: stripped.toc,
        warnings: Array.from(new Set(warnings)),
    };
};
