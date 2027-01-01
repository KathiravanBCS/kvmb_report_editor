/*
 * Word footnotes and comments, carried into the editor's own reference markup.
 *
 * docx-preview gives neither back in a usable shape: a footnote reference is a
 * bare `<sup>N</sup>` with nothing tying it to its note, the notes themselves
 * land in an anonymous `<ol>` at the end of the page, and comments render as
 * HTML comment nodes that the flatten pipeline drops. So the anchors are
 * planted before the render instead — sentinel runs written straight into
 * `word/document.xml`, which survive as ordinary spans wherever Word put them —
 * and swapped for real markers once the HTML comes back.
 *
 * Read `references/model.ts` for the markup the editor expects on the other end.
 */

import { footnoteMarkerHtml, newCommentId, newFootnoteId } from '../references/model';
import type { EditorComment, Footnote } from '../references/model';

import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';

/**
 * Text the sentinel runs carry. Private-use code points, so no real document
 * contains one and nothing in the render pipeline mistakes an anchor for
 * content: they are matched and removed by exact string, never by markup.
 *
 * Each anchor reads `\uE000<kind>:<id>\uE001`. Word keeps it as an ordinary run
 * of text, and docx-preview hands it back sitting in the text flow at precisely
 * the spot the reference or range boundary occupied — which is the whole point:
 * the position survives every reflow, split and style flatten on the way.
 */
const ANCHOR_OPEN = '\uE000';
const ANCHOR_CLOSE = '\uE001';
const ANCHOR_PATTERN = /\uE000([a-z]+):([^\uE001]*)\uE001/g;

/**
 * The same text with every unresolved anchor taken out.
 *
 * An anchor is scaffolding, not content: it sits in the text flow between
 * `withReferenceAnchors` and `resolveReferenceAnchors`, and anything reading
 * the text in that window — the list revivals run there — would otherwise see
 * `cs:3` as this paragraph's first word.
 */
export const withoutAnchors = (text: string): string => text.replace(ANCHOR_PATTERN, '');

/** `fn` a footnote reference, `cs`/`ce` a comment range's two ends. */
type AnchorKind = 'fn' | 'cs' | 'ce';

/** What a comment marker holds, so it occupies a position without showing. */
const ZERO_WIDTH = '\u200B';

/**
 * A run of literal text Word round-trips untouched. `w:noProof` keeps the
 * spell-checker off it; the run carries no other formatting, so it inherits
 * whatever the surrounding text has and never splits a run in a way the
 * flattener would treat as a style boundary.
 */
const anchorRun = (kind: AnchorKind, id: string) =>
    '<w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">' +
    `${ANCHOR_OPEN}${kind}:${id}${ANCHOR_CLOSE}` +
    '</w:t></w:r>';

export interface WordFootnote {
    /** Word's own note id, the one `w:footnoteReference` points at. */
    wordId: string;
    /** The id the editor will know it by. */
    id: string;
    text: string;
}

export interface WordComment {
    wordId: string;
    id: string;
    author: string;
    authorName: string;
    timestamp: string;
    text: string;
    /** Word's paragraph id for this comment, used to thread replies. */
    paraId: string;
    /** The paraId of the comment this one answers, when it is a reply. */
    parentParaId: string | null;
}

export interface WordReferences {
    footnotes: WordFootnote[];
    comments: WordComment[];
}

/** Word's separator notes, which are chrome rather than content. */
const SEPARATOR_TYPES = new Set(['separator', 'continuationSeparator', 'continuationNotice']);

/**
 * A note or comment body flattened to a single line. Word allows full block
 * content in both; the editor stores each as text, so paragraphs become spaces
 * rather than disappearing into a run-on.
 */
const noteText = (element: Element): string => {
    const paragraphs = Array.from(element.getElementsByTagNameNS(W_NS, 'p'));
    const lines = (paragraphs.length ? paragraphs : [element]).map((paragraph) =>
        Array.from(paragraph.getElementsByTagNameNS(W_NS, 't'))
            .map((t) => t.textContent ?? '')
            .join('')
            .replace(/\s+/g, ' ')
            .trim()
    );

    return lines.filter(Boolean).join(' ');
};

const readFootnoteBodies = (pkg: DocxPackage): WordFootnote[] => {
    const doc = pkg.xml('word/footnotes.xml');
    if (!doc) return [];

    const notes: WordFootnote[] = [];

    for (const note of Array.from(doc.getElementsByTagNameNS(W_NS, 'footnote'))) {
        const wordId = note.getAttributeNS(W_NS, 'id');
        const type = note.getAttributeNS(W_NS, 'type');

        if (!wordId || (type && SEPARATOR_TYPES.has(type))) continue;

        const text = noteText(note);
        if (!text) continue;

        notes.push({ wordId, id: newFootnoteId(), text });
    }

    return notes;
};

interface ReplyLinks {
    /** A comment's own paraId to the paraId of the comment it answers. */
    parents: Map<string, string>;
    /** Every paraId commentsExtended names, whether as a child or a parent. */
    known: Set<string>;
}

/**
 * Word's reply threading, which lives in a separate part keyed by paragraph id.
 * Absent in documents written by older Word versions — then every comment is
 * simply a top-level one.
 */
const readReplyLinks = (pkg: DocxPackage): ReplyLinks => {
    const doc = pkg.xml('word/commentsExtended.xml');
    const links: ReplyLinks = { parents: new Map(), known: new Set() };
    if (!doc) return links;

    for (const entry of Array.from(doc.getElementsByTagNameNS(W15_NS, 'commentEx'))) {
        const paraId = entry.getAttributeNS(W15_NS, 'paraId');
        const parentParaId = entry.getAttributeNS(W15_NS, 'paraIdParent');

        if (paraId) links.known.add(paraId);
        if (parentParaId) links.known.add(parentParaId);
        if (paraId && parentParaId) links.parents.set(paraId, parentParaId);
    }

    return links;
};

const readCommentBodies = (pkg: DocxPackage): WordComment[] => {
    const doc = pkg.xml('word/comments.xml');
    if (!doc) return [];

    const replyLinks = readReplyLinks(pkg);
    const comments: WordComment[] = [];

    for (const comment of Array.from(doc.getElementsByTagNameNS(W_NS, 'comment'))) {
        const wordId = comment.getAttributeNS(W_NS, 'id');
        if (!wordId) continue;

        const text = noteText(comment);
        if (!text) continue;

        // commentsExtended threads on one of the body's paragraph ids — Word
        // writes the id of the paragraph the body ends with. A reply that Word
        // closed with an empty trailing paragraph therefore has two candidates,
        // so the one commentsExtended actually names is preferred and the last
        // stands in only when the part says nothing about either.
        const paraIds = Array.from(comment.getElementsByTagNameNS(W_NS, 'p'))
            .map((paragraph) => paragraph.getAttributeNS(W14_NS, 'paraId') ?? '')
            .filter(Boolean);
        const paraId =
            paraIds.find((id) => replyLinks.known.has(id)) ??
            paraIds[paraIds.length - 1] ??
            '';

        const author = comment.getAttributeNS(W_NS, 'author') ?? '';
        const initials = comment.getAttributeNS(W_NS, 'initials') ?? '';

        comments.push({
            wordId,
            id: newCommentId(),
            // Word records a display name, not an address; the editor's author
            // field is an email it has no way to know, so the name stands in
            // for both and the balloon shows something recognisable.
            author: author || initials,
            authorName: author || initials,
            timestamp: comment.getAttributeNS(W_NS, 'date') ?? '',
            text,
            paraId,
            parentParaId: paraId ? replyLinks.parents.get(paraId) ?? null : null,
        });
    }

    return comments;
};

export const readWordReferences = (pkg: DocxPackage): WordReferences => ({
    footnotes: readFootnoteBodies(pkg),
    comments: readCommentBodies(pkg),
});

/**
 * `word/document.xml` with an anchor planted at every footnote reference and
 * comment range boundary. Returns null when the document references neither.
 *
 * A comment's range boundaries are left in place; a footnote's reference is not,
 * because docx-preview draws Word's own frozen number from it and the editor's
 * marker would then land beside it — see the footnote pass below.
 *
 * Done as a string rewrite rather than through the DOM because the part is
 * re-zipped immediately afterwards, and serialising a parsed OOXML document
 * loses namespace prefixes that docx-preview matches on.
 */
/**
 * A `w:footnoteReference`, self-closing or paired.
 *
 * Word writes it empty, except when `w:customMarkFollows` is set and the custom
 * mark's runs sit inside it — which is why the paired form has to be matched
 * whole rather than as a lone tag.
 */
const FOOTNOTE_REFERENCE = /<w:footnoteReference\b[^>]*?(?:\/>|>[\s\S]*?<\/w:footnoteReference>)/;

/**
 * A reference whose mark Word wrote out itself — a `*` or `†` rather than a
 * number — which then sits as ordinary text in the same run, after the
 * reference element.
 *
 * Cutting the element alone would leave that text behind to be doubled by the
 * editor's own marker, so these runs go whole: the run exists to carry the
 * mark and holds nothing else.
 */
const CUSTOM_MARK_FOLLOWS = /<w:footnoteReference\b[^>]*?\bw:customMarkFollows="(?:1|true|on)"/;

const plantAnchors = (source: string, references: WordReferences): string | null => {
    const footnoteIds = new Map(references.footnotes.map((note) => [note.wordId, note.id]));
    const commentIds = new Map(references.comments.map((comment) => [comment.wordId, comment.id]));

    let planted = 0;

    // A comment range boundary is a sibling of the runs it spans, so the anchor
    // follows it directly. `w:id` is matched loosely because Word writes the
    // attribute in no fixed position, and the element may carry others.
    const withCommentAnchors = source.replace(
        /<w:(commentRangeStart|commentRangeEnd)\b[^>]*?\bw:id="([^"]+)"[^>]*?(?:\/>|>)/g,
        (match, tag: string, wordId: string) => {
            const id = commentIds.get(wordId);
            if (!id) return match;

            planted += 1;
            return `${match}${anchorRun(tag == 'commentRangeStart' ? 'cs' : 'ce', id)}`;
        }
    );

    // A footnote reference, by contrast, lives *inside* a run — so the anchor
    // has to clear that run's closing tag. Putting it directly after the
    // reference would nest one `w:r` inside another, which is not valid OOXML
    // and which docx-preview drops on the floor. The run is matched from its
    // own opening tag so a reference carrying `w:customMarkFollows` (which has
    // a closing tag, and children) is covered by the same pass.
    const rewritten = withCommentAnchors.replace(
        /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<w:footnoteReference\b[^>]*?\bw:id="([^"]+)"[\s\S]*?<\/w:r>/g,
        (match, wordId: string) => {
            const id = footnoteIds.get(wordId);
            if (!id) return match;

            planted += 1;

            /*
             * Word's own reference goes, and the anchor takes its place after
             * the run.
             *
             * `w:footnoteReference` is what docx-preview draws Word's frozen
             * number from, and the editor's marker — which numbers itself from
             * document order — then lands beside it: "ACME TRADING" came in
             * with both, reading "STONES11". Nothing downstream needs the
             * element once the anchor carries the note's id.
             *
             * Only the reference is cut, not the run holding it: the run's own
             * `w:rPr` is what Word sized and coloured the marker with, and the
             * run may legitimately carry text of its own alongside it. The one
             * exception is a custom mark, which IS that text — see
             * CUSTOM_MARK_FOLLOWS.
             */
            const kept = CUSTOM_MARK_FOLLOWS.test(match)
                ? ''
                : match.replace(FOOTNOTE_REFERENCE, '');

            return `${kept}${anchorRun('fn', id)}`;
        }
    );

    return planted > 0 ? rewritten : null;
};

/**
 * The document with reference anchors planted, ready for `convertDocxToHtml`.
 * Returns the file unchanged when it has no footnotes or comments to carry, or
 * when it is not a readable zip — reporting that is the renderer's job.
 */
export const withReferenceAnchors = async (
    file: Blob,
    references: WordReferences
): Promise<Blob> => {
    if (references.footnotes.length == 0 && references.comments.length == 0) return file;

    try {
        const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');

        const parts = unzipSync(new Uint8Array(await file.arrayBuffer()));
        const document = parts['word/document.xml'];
        if (!document) return file;

        const planted = plantAnchors(strFromU8(document), references);
        if (!planted) return file;

        // Stored, not deflated: read once by the render that follows.
        return new Blob([
            zipSync({ ...parts, 'word/document.xml': strToU8(planted) }, { level: 0 }),
        ]);
    } catch {
        return file;
    }
};

/**
 * docx-preview's own footnote rendering: an untitled `<ol>` of note bodies
 * appended after the articles, which the flattener lifts into the page as an
 * ordinary numbered list. The editor draws its own footnote band from the
 * markers instead, so these are removed once their text has been claimed.
 *
 * Identified structurally — the list is anonymous — as a top-level `<ol>` whose
 * every item's text matches a note body we read out of `word/footnotes.xml`.
 */
const dropRenderedNoteLists = (root: HTMLElement, references: WordReferences): void => {
    if (references.footnotes.length == 0) return;

    const bodies = new Set(references.footnotes.map((note) => note.text));

    for (const list of Array.from(root.querySelectorAll('ol'))) {
        // A list sitting inside the text flow is the document's own content.
        if (list.closest('li, table')) continue;

        const items = Array.from(list.children).filter(
            (child) => child.tagName.toLowerCase() == 'li'
        );
        if (items.length == 0) continue;

        const matches = items.every((item) => {
            const text = (item.textContent ?? '').replace(/\s+/g, ' ').trim();
            return !!text && bodies.has(text);
        });

        if (matches) list.remove();
    }
};

/** Anchors whose reference never resolved, scrubbed from the text they sit in. */
const stripLeftoverAnchors = (root: HTMLElement): void => {
    const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT);

    let node: Node | null;
    while ((node = walker.nextNode())) {
        const text = node as Text;
        if (!text.data.includes(ANCHOR_OPEN)) continue;

        ANCHOR_PATTERN.lastIndex = 0;
        text.data = text.data.replace(ANCHOR_PATTERN, '');
    }
};

/**
 * The hidden list the editor pairs markers with. `renumberFootnotes` treats a
 * marker without an item here as orphaned and deletes it, so this has to exist
 * before the content reaches the editor — the band drawn at the foot of each
 * page is rendered from it.
 */
const appendFootnoteList = (root: HTMLElement, footnotes: Footnote[]): void => {
    const doc = root.ownerDocument;
    const section = doc.createElement('section');

    section.className = 'footnotes';
    section.setAttribute('data-footnotes', '');
    section.setAttribute('contenteditable', 'false');

    const list = doc.createElement('ol');
    list.className = 'footnotes-list';

    for (const footnote of footnotes) {
        const item = doc.createElement('li');
        item.className = 'footnote-item';
        item.setAttribute('data-footnote-id', footnote.id);

        const text = doc.createElement('span');
        text.className = 'footnote-item-text';
        text.textContent = footnote.text;

        item.appendChild(text);
        list.appendChild(item);
    }

    section.appendChild(list);
    root.appendChild(section);
};

/**
 * Word stores a reply as a comment in its own right, tied to the one it answers
 * by paragraph id. The editor holds a thread as one comment carrying its
 * replies, so the chain is folded here — and only comments whose range actually
 * landed in the text are kept, since a thread with no highlight has nothing to
 * anchor its balloon to.
 */
const threadComments = (
    all: WordComment[],
    placedStarts: Set<string>,
    placedEnds: Set<string>
): EditorComment[] => {
    const placed = (comment: WordComment) =>
        placedStarts.has(comment.id) && placedEnds.has(comment.id);

    const byParaId = new Map(all.filter((comment) => comment.paraId).map((c) => [c.paraId, c]));

    /** Walks up the reply chain to the comment that opened the thread. */
    const rootOf = (comment: WordComment): WordComment => {
        const seen = new Set<string>();
        let current = comment;

        while (current.parentParaId && !seen.has(current.paraId)) {
            seen.add(current.paraId);
            const parent = byParaId.get(current.parentParaId);
            if (!parent) break;
            current = parent;
        }

        return current;
    };

    const threads = new Map<string, EditorComment>();

    // Roots first, in document order, so a reply always finds its thread open.
    for (const comment of all) {
        if (comment.parentParaId || !placed(comment)) continue;

        threads.set(comment.id, {
            id: comment.id,
            author: comment.author,
            authorName: comment.authorName,
            timestamp: comment.timestamp,
            text: comment.text,
            replies: [],
        });
    }

    for (const comment of all) {
        if (!comment.parentParaId) continue;

        const thread = threads.get(rootOf(comment).id);
        // A reply whose own range was never placed still belongs to the thread:
        // Word anchors replies to the same text, and the balloon shows them all.
        if (!thread || thread.id == comment.id) continue;

        thread.replies.push({
            id: comment.id,
            author: comment.author,
            authorName: comment.authorName,
            timestamp: comment.timestamp,
            text: comment.text,
        });
    }

    return Array.from(threads.values());
};

const countThreadedComments = (comments: EditorComment[]): number =>
    comments.reduce((total, comment) => total + 1 + comment.replies.length, 0);

/**
 * Replies live on the start marker as JSON, the same shape `addReply` writes,
 * so the margin reads an imported thread exactly as it reads a native one.
 */
const writeReplies = (root: HTMLElement, comments: EditorComment[]): void => {
    for (const comment of comments) {
        if (comment.replies.length == 0) continue;

        const marker = root.querySelector<HTMLElement>(
            `.kvmb-comment-start[data-comment-id="${CSS.escape(comment.id)}"]`
        );

        marker?.setAttribute('data-comment-replies', JSON.stringify(comment.replies));
    }
};

/**
 * The markers a reply planted, taken back out again.
 *
 * Word gives every comment in a thread its own `commentRangeStart`/`End` over
 * the same text, so `plantAnchors` places a marker pair for a reply just as it
 * does for the comment that opened the thread. `threadComments` has folded the
 * reply into its root by now, and `readComments` rebuilds the margin from the
 * start markers alone — so a reply left with a marker of its own comes back as
 * a second, top-level balloon carrying the same text.
 */
const dropReplyMarkers = (root: HTMLElement, comments: EditorComment[]): void => {
    const replyIds = new Set(
        comments.flatMap((comment) => comment.replies.map((reply) => reply.id))
    );

    for (const id of replyIds) {
        root
            .querySelectorAll(`.kvmb-comment-marker[data-comment-id="${CSS.escape(id)}"]`)
            .forEach((marker) => marker.remove());
    }
};

/**
 * The text nodes carrying anchors, in document order. Only the nodes are
 * collected, not the individual anchors: replacing one splits its node in two,
 * so any position recorded for a later anchor in the same node would already be
 * stale by the time it came to be used. `takeAnchor` re-reads instead.
 */
const anchoredNodes = (root: HTMLElement): Text[] => {
    const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const found: Text[] = [];

    let node: Node | null;
    while ((node = walker.nextNode())) {
        const text = node as Text;
        if (text.data.includes(ANCHOR_OPEN)) found.push(text);
    }

    return found;
};

interface TakenAnchor {
    kind: string;
    id: string;
    /** The anchor's own characters, cut out and ready to be replaced. */
    node: Text;
    /** What is left after it, where the next anchor in this run will be found. */
    rest: Text;
}

/**
 * Cuts the first anchor out of `text` into a node of its own, so the caller can
 * swap a marker in for it. Returns null once the node holds no more anchors.
 */
const takeAnchor = (text: Text): TakenAnchor | null => {
    ANCHOR_PATTERN.lastIndex = 0;
    const match = ANCHOR_PATTERN.exec(text.data);
    if (!match) return null;

    // `splitText` leaves the text before the anchor in `text` and returns the
    // rest; splitting that again isolates the anchor from what follows it.
    const node = text.splitText(match.index);
    const rest = node.splitText(match[0].length);

    return { kind: match[1], id: match[2], node, rest };
};

export interface ResolvedReferences {
    /** Footnotes carried across, in document order. */
    footnotes: Footnote[];
    /** Comment threads carried across, replies already folded into their parent. */
    comments: EditorComment[];
    warnings: string[];
}

/**
 * Turns the planted anchors in freshly imported HTML into the editor's own
 * footnote markers and comment range markers, and appends the footnote list the
 * editor pairs those markers with.
 *
 * Operates on a live element rather than an HTML string because the comment
 * markers have to be placed by splitting text nodes at exact offsets, which no
 * string rewrite can do safely once the flattener has wrapped runs in spans.
 */
export const resolveReferenceAnchors = (
    root: HTMLElement,
    references: WordReferences
): ResolvedReferences => {
    const warnings: string[] = [];

    dropRenderedNoteLists(root, references);

    const footnoteById = new Map(references.footnotes.map((note) => [note.id, note]));
    const commentById = new Map(references.comments.map((comment) => [comment.id, comment]));

    const placedFootnotes: Footnote[] = [];
    const placedCommentEnds = new Set<string>();
    const placedCommentStarts = new Set<string>();

    const doc = root.ownerDocument;

    const footnoteMarker = (note: WordFootnote): HTMLElement | null => {
        const holder = doc.createElement('span');
        holder.innerHTML = footnoteMarkerHtml({
            id: note.id,
            // The title is what the editor shows on hover and what
            // `renumberFootnotes` falls back to for the note's text.
            text: note.text,
            // Word records who wrote a footnote nowhere — unlike a comment,
            // it is part of the document rather than an annotation on it.
            author: '',
            authorName: '',
        });

        return holder.firstElementChild as HTMLElement | null;
    };

    const commentMarker = (comment: WordComment, isStart: boolean): HTMLElement => {
        const marker = doc.createElement('span');

        marker.className = `${'kvmb-comment-marker'} ${
            isStart ? 'kvmb-comment-start' : 'kvmb-comment-end'
        }`;
        marker.setAttribute('contenteditable', 'false');
        marker.setAttribute('data-comment-id', comment.id);
        marker.textContent = ZERO_WIDTH;

        // Only the start marker carries the thread; the end one just closes the
        // range. This is the shape `readComments` expects.
        if (isStart) {
            marker.setAttribute('data-comment-author', comment.author);
            marker.setAttribute('data-comment-author-name', comment.authorName);
            marker.setAttribute('data-comment-text', comment.text);
            marker.setAttribute('data-comment-time', comment.timestamp);
        }

        return marker;
    };

    for (const anchored of anchoredNodes(root)) {
        // One node can hold several anchors — a comment that opens and closes
        // inside a single run, say — and each swap splits it, so the remainder
        // is walked rather than the original node re-searched.
        let cursor: Text | null = anchored;

        while (cursor) {
            const anchor: TakenAnchor | null = takeAnchor(cursor);
            if (!anchor) break;

            cursor = anchor.rest;

            if (anchor.kind == 'fn') {
                const note = footnoteById.get(anchor.id);
                const marker = note ? footnoteMarker(note) : null;
                if (!note || !marker) continue;

                anchor.node.replaceWith(marker);

                placedFootnotes.push({
                    id: note.id,
                    sequence: placedFootnotes.length + 1,
                    text: note.text,
                    author: '',
                    authorName: '',
                });
                continue;
            }

            const comment = commentById.get(anchor.id);
            if (!comment) continue;

            const isStart = anchor.kind == 'cs';
            anchor.node.replaceWith(commentMarker(comment, isStart));
            (isStart ? placedCommentStarts : placedCommentEnds).add(comment.id);
        }
    }

    // Any anchor whose id never resolved (a reference into a part we could not
    // read) would otherwise show as a stray private-use glyph.
    stripLeftoverAnchors(root);

    const footnotes = placedFootnotes;
    if (footnotes.length > 0) appendFootnoteList(root, footnotes);

    const comments = threadComments(references.comments, placedCommentStarts, placedCommentEnds);
    writeReplies(root, comments);
    dropReplyMarkers(root, comments);

    const droppedNotes = references.footnotes.length - footnotes.length;
    if (droppedNotes > 0) {
        warnings.push(
            `${droppedNotes} footnote${droppedNotes == 1 ? '' : 's'} could not be placed and ${
                droppedNotes == 1 ? 'was' : 'were'
            } left out. ${droppedNotes == 1 ? 'It was' : 'They were'} most likely anchored in a ` +
                'header, footer or text box, which the editor keeps separately from the text.'
        );
    }

    const droppedComments = references.comments.length - countThreadedComments(comments);
    if (droppedComments > 0) {
        warnings.push(
            `${droppedComments} comment${droppedComments == 1 ? '' : 's'} could not be placed and ${
                droppedComments == 1 ? 'was' : 'were'
            } left out — the commented text was in a part of the document the editor holds ` +
                'differently, such as a header or a text box.'
        );
    }

    return { footnotes, comments, warnings };
};
