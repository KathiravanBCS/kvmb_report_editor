/** The caret position under a viewport point, from whichever API the browser has. */
export const caretRangeAt = (x: number, y: number, doc: Document = document): Range | null => {
    const source = doc as Document & {
        caretPositionFromPoint?(x: number, y: number): { offsetNode: Node; offset: number } | null;
        caretRangeFromPoint?(x: number, y: number): Range | null;
    };

    if (source.caretPositionFromPoint) {
        const position = source.caretPositionFromPoint(x, y);
        if (!position) return null;

        const range = doc.createRange();
        range.setStart(position.offsetNode, position.offset);
        range.collapse(true);
        return range;
    }

    return source.caretRangeFromPoint?.(x, y) ?? null;
};
