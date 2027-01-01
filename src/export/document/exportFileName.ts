/*
 * The name a generated document downloads as.
 *
 * Both exports take the document's own name — the report's, the template's —
 * rather than a generic one, so a folder of downloads says which report each
 * file is. PDF and Word share this one definition: they travel back over the
 * same HTTP route and land in the same downloads folder, so a name that is legal
 * for one has to be legal for the other.
 */

/**
 * A document name is free text, and one is routinely called something like
 * "Master : with background". Characters that are legal there are not legal in a
 * file name: Windows rejects them outright, and a colon or a quote in the
 * `Content-Disposition` header the file travels back in makes the header
 * unparseable — which the renderer reports only as a failure to convert.
 */
// The space and the trailing hyphen are deliberate members of the set, not a
// range: both are collapsed into single spaces so a name like "Draft - client memo"
// comes out as one readable run of words.
const ILLEGAL_IN_FILE_NAME = /[<>:"/\\|?* -]/g;

/**
 * `name` as a download file name with `extension`, or `fallback` when nothing
 * usable is left of it — an untitled document still has to download as
 * something.
 */
export const exportFileName = (
    name: string | undefined,
    extension: string,
    fallback: string
): string => {
    const cleaned = (name ?? '')
        .replace(ILLEGAL_IN_FILE_NAME, ' ')
        .replace(/\s+/g, ' ')
        // Windows also refuses a name that ends in a dot or a space.
        .replace(/^[\s.]+|[\s.]+$/g, '');

    return `${cleaned || fallback}.${extension}`;
};
