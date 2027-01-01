/*
 * The markers planted in `word/document.xml` before the render, for what docx-preview does not carry:
 * where Word's sections end (sectionBreaks.ts) and which runs are letter-spaced (runSpacing.ts).
 */
import { plantRunSpacing } from './runSpacing';
import { plantSectionMarks } from './sectionBreaks';

/**
 * The document with the markers it needs, in one rewrite of the package. Returned as it came when it
 * needs none or is not a readable zip.
 */
export const withDocumentMarks = async (
    file: Blob,
    needs: { sections: boolean; runSpacing: boolean }
): Promise<Blob> => {
    if (!needs.sections && !needs.runSpacing) return file;

    try {
        const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');

        const parts = unzipSync(new Uint8Array(await file.arrayBuffer()));
        const document = parts['word/document.xml'];
        if (!document) return file;

        let xml = strFromU8(document);
        let planted = false;

        for (const plant of [needs.sections && plantSectionMarks, needs.runSpacing && plantRunSpacing]) {
            const next = plant ? plant(xml) : null;

            if (next) {
                xml = next;
                planted = true;
            }
        }

        if (!planted) return file;

        // Stored, not deflated: read once by the render that follows.
        return new Blob([zipSync({ ...parts, 'word/document.xml': strToU8(xml) }, { level: 0 })]);
    } catch {
        return file;
    }
};
