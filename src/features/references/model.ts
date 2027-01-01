/*
 * Footnote and comment models, and the DOM helpers that read and write their
 * markers. Both are consumed only by useReferences and CommentMargin.
 */
import { protectModelCacheAround } from '../content-model/modelCache';

export interface Footnote {
    id: string;
    sequence: number;
    text: string;
    author: string;
    authorName: string;
}

const FOOTNOTE_REF_CLASS = 'footnote-ref';
const FOOTNOTES_SECTION_CLASS = 'footnotes';
const FOOTNOTE_ITEM_CLASS = 'footnote-item';

const escapeHtml = (value: string) =>
    value
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

export const newFootnoteId = () =>
    `fn_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;

export const footnoteMarkerHtml = (footnote: {
    id: string;
    text: string;
    author: string;
    authorName: string;
}) =>
    `<sup class="${FOOTNOTE_REF_CLASS}" contenteditable="false" data-footnote-id="${footnote.id}" ` +
    `data-footnote-author="${escapeHtml(footnote.author)}" ` +
    `data-footnote-author-name="${escapeHtml(footnote.authorName)}" ` +
    `title="${escapeHtml(footnote.text)}">1</sup>`;

const footnoteItemHtml = (footnote: { id: string; text: string }) =>
    `<li class="${FOOTNOTE_ITEM_CLASS}" data-footnote-id="${footnote.id}">` +
    `<span class="footnote-item-text">${escapeHtml(footnote.text)}</span></li>`;

const ensureFootnotesSection = (body: HTMLElement): HTMLElement => {
    let section = body.querySelector<HTMLElement>(`.${FOOTNOTES_SECTION_CLASS}`);

    if (!section) {
        section = body.ownerDocument.createElement('section');
        section.className = FOOTNOTES_SECTION_CLASS;
        section.setAttribute('data-footnotes', '');
        section.setAttribute('contenteditable', 'false');
        section.innerHTML = '<ol class="footnotes-list"></ol>';
        body.appendChild(section);
    }

    return section;
};

export const appendFootnoteItem = (
    body: HTMLElement,
    footnote: { id: string; text: string }
): void => {
    const list = ensureFootnotesSection(body).querySelector('.footnotes-list');
    if (list && !list.querySelector(`.${FOOTNOTE_ITEM_CLASS}[data-footnote-id="${footnote.id}"]`)) {
        list.insertAdjacentHTML('beforeend', footnoteItemHtml(footnote));
    }
};

/** Sets an attribute only when it would change. A no-op write is still a mutation. */
const setAttr = (element: HTMLElement, name: string, value: string): void => {
    if (element.getAttribute(name) != value) element.setAttribute(name, value);
};

export const renumberFootnotes = (body: HTMLElement): Footnote[] => {
    const markers = Array.from(
        body.querySelectorAll<HTMLElement>(`.${FOOTNOTE_REF_CLASS}[data-footnote-id]`)
    );
    const section = body.querySelector<HTMLElement>(`.${FOOTNOTES_SECTION_CLASS}`);
    const list = section?.querySelector<HTMLElement>('.footnotes-list') ?? null;

    const itemById = new Map<string, HTMLElement>();
    list?.querySelectorAll<HTMLElement>(`.${FOOTNOTE_ITEM_CLASS}[data-footnote-id]`).forEach(
        (item) => {
            const id = item.getAttribute('data-footnote-id') || '';
            if (id) itemById.set(id, item);
        }
    );

    const paired = markers.filter((marker) => {
        const id = marker.getAttribute('data-footnote-id') || '';
        if (itemById.has(id)) return true;
        marker.remove();
        return false;
    });

    const pairedIds = new Set(paired.map((marker) => marker.getAttribute('data-footnote-id')));

    itemById.forEach((item, id) => {
        if (!pairedIds.has(id)) {
            item.remove();
            itemById.delete(id);
        }
    });

    const footnotes: Footnote[] = [];

    paired.forEach((marker, index) => {
        const sequence = index + 1;
        const id = marker.getAttribute('data-footnote-id') || '';
        const label = String(sequence);

        /*
         * Every write below is guarded on the value already being different.
         *
         * This runs on the debounce after every edit, and on a document whose
         * footnotes have not moved the answer is always the one already in the
         * DOM — but writing it anyway is still a mutation, and RoosterJS's cache
         * observer reads an attribute or a re-appended child as a change it
         * cannot account for, so it drops the content model. The next
         * structural edit then re-parses the document and rewrites every block.
         * Writing nothing when nothing changed keeps the cache, and is what the
         * function meant in the first place.
         */
        setAttr(marker, 'data-footnote-sequence', label);

        const textNode = Array.from(marker.childNodes).find(
            (node): node is Text => node.nodeType === Node.TEXT_NODE
        );
        if (!textNode) {
            marker.insertBefore(body.ownerDocument.createTextNode(label), marker.firstChild);
        } else if (textNode.data != label) {
            textNode.data = label;
        }

        const item = itemById.get(id);
        if (item && list) {
            setAttr(item, 'data-footnote-sequence', label);
            setAttr(item, 'data-footnote-number', label);
            // Ordering the list is a move; only move one that is out of place.
            if (list.children[index] != item) list.appendChild(item);
        }

        footnotes.push({
            id,
            sequence,
            text: marker.getAttribute('title') || item?.textContent?.trim() || '',
            author: marker.getAttribute('data-footnote-author') || '',
            authorName: marker.getAttribute('data-footnote-author-name') || '',
        });
    });

    if (footnotes.length === 0) section?.remove();

    return footnotes;
};

export const readFootnotes = (body: HTMLElement): Footnote[] =>
    Array.from(body.querySelectorAll<HTMLElement>(`.${FOOTNOTE_REF_CLASS}[data-footnote-id]`)).map(
        (marker, index) => ({
            id: marker.getAttribute('data-footnote-id') || '',
            sequence: Number(marker.getAttribute('data-footnote-sequence')) || index + 1,
            text: marker.getAttribute('title') || '',
            author: marker.getAttribute('data-footnote-author') || '',
            authorName: marker.getAttribute('data-footnote-author-name') || '',
        })
    );

interface CommentReply {
    id: string;
    author: string;
    authorName: string;
    timestamp: string;
    text: string;
}

export interface EditorComment {
    id: string;
    author: string;
    authorName: string;
    timestamp: string;
    text: string;
    replies: CommentReply[];
}

const MARKER_CLASS = 'kvmb-comment-marker';
const START_CLASS = 'kvmb-comment-start';
const END_CLASS = 'kvmb-comment-end';
const COMMENT_HIGHLIGHT_CLASS = 'rte-comment-highlight';
const COMMENT_HOVER_CLASS = 'rte-comment-highlight-hovered';
/** Marks a span made only to carry a highlight over part of a longer run of text. */
const WRAPPER_ATTR = 'data-comment-wrap';

const START_SELECTOR = `.${MARKER_CLASS}.${START_CLASS}[data-comment-id]`;
const ZERO_WIDTH = '\u200B';

export const newCommentId = () =>
    `comment-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;

const readRepliesAttr = (marker: HTMLElement): CommentReply[] => {
    const raw = marker.getAttribute('data-comment-replies');
    if (!raw) return [];

    try {
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) ? (parsed as CommentReply[]) : [];
    } catch {
        return [];
    }
};

const writeRepliesAttr = (marker: HTMLElement, replies: CommentReply[]): void => {
    if (replies.length === 0) marker.removeAttribute('data-comment-replies');
    else marker.setAttribute('data-comment-replies', JSON.stringify(replies));
};

const startMarker = (root: ParentNode, id: string) =>
    root.querySelector<HTMLElement>(`.${START_CLASS}[data-comment-id="${CSS.escape(id)}"]`);
const endMarker = (root: ParentNode, id: string) =>
    root.querySelector<HTMLElement>(`.${END_CLASS}[data-comment-id="${CSS.escape(id)}"]`);

const createMarker = (doc: Document, kind: 'start' | 'end', comment: EditorComment): HTMLElement => {
    const marker = doc.createElement('span');
    marker.className = `${MARKER_CLASS} ${kind == 'start' ? START_CLASS : END_CLASS}`;
    marker.setAttribute('contenteditable', 'false');
    marker.setAttribute('data-comment-id', comment.id);
    marker.textContent = ZERO_WIDTH;

    if (kind == 'start') {
        marker.setAttribute('data-comment-author', comment.author);
        marker.setAttribute('data-comment-author-name', comment.authorName);
        marker.setAttribute('data-comment-text', comment.text);
        marker.setAttribute('data-comment-time', comment.timestamp);
        writeRepliesAttr(marker, comment.replies);
    }

    return marker;
};

export const wrapRangeWithComment = (range: Range, comment: EditorComment): void => {
    const doc = range.startContainer.ownerDocument!;

    const end = range.cloneRange();
    end.collapse(false);
    end.insertNode(createMarker(doc, 'end', comment));

    const start = range.cloneRange();
    start.collapse(true);
    start.insertNode(createMarker(doc, 'start', comment));
};

export const rangeOverlapsComment = (root: HTMLElement, range: Range): boolean => {
    const markers = root.querySelectorAll<HTMLElement>(`.${MARKER_CLASS}`);
    for (const marker of markers) {
        if (range.intersectsNode(marker)) return true;
    }
    return false;
};

export const addReply = (root: HTMLElement, commentId: string, reply: CommentReply): void => {
    const marker = startMarker(root, commentId);
    if (!marker) return;

    writeRepliesAttr(marker, [...readRepliesAttr(marker), reply]);
};

export const removeComment = (root: HTMLElement, commentId: string): void => {
    startMarker(root, commentId)?.remove();
    endMarker(root, commentId)?.remove();
    clearHighlight(root, commentId);
};

export const readComments = (root: HTMLElement): EditorComment[] =>
    Array.from(root.querySelectorAll<HTMLElement>(START_SELECTOR))
        .map((marker) => ({
            id: marker.getAttribute('data-comment-id') || '',
            author: marker.getAttribute('data-comment-author') || '',
            authorName: marker.getAttribute('data-comment-author-name') || '',
            timestamp: marker.getAttribute('data-comment-time') || '',
            text: marker.getAttribute('data-comment-text') || '',
            replies: readRepliesAttr(marker),
        }))
        // An end marker with no matching start (or vice versa) means the user
        // deleted one side by hand; treat the thread as gone rather than paint
        // a highlight with an open end.
        .filter((comment) => comment.id && comment.text && endMarker(root, comment.id));

const clearHighlight = (root: ParentNode, commentId: string): void => {
    root
        .querySelectorAll<HTMLElement>(
            `[data-comment-highlight="${CSS.escape(commentId)}"]`
        )
        .forEach((el) => {
            el.classList.remove(COMMENT_HIGHLIGHT_CLASS, COMMENT_HOVER_CLASS);
            el.removeAttribute('data-comment-highlight');
        });
};

export const paintHighlights = (root: HTMLElement, comments: EditorComment[]): void =>
    /*
     * Hidden from the content-model cache, for the same reason the pagination
     * spacers are: a highlight is derived decoration, recomputed here from the
     * comment markers whenever the content changes, and absent from the model.
     * RoosterJS drops the marks on any paragraph it rewrites and this puts them
     * back; letting its cache observer see that would cost the model, and the
     * edit after it would rewrite the document rather than one paragraph.
     */
    protectModelCacheAround(root, () => paintHighlightsNow(root, comments));

const paintHighlightsNow = (root: HTMLElement, comments: EditorComment[]): void => {
    /*
     * The elements carrying a highlight now, so the pass can leave the ones
     * that are still right alone.
     *
     * Stripping every highlight and repainting it was two mutations per element
     * on a document whose comments had not moved, which is what this runs on
     * after every edit — and each one costs RoosterJS its content model cache,
     * so the next Enter re-parses and rewrites the whole document. Only
     * elements that enter or leave a comment's range are written now.
     */
    const previous = new Map<HTMLElement, string>();
    for (const el of Array.from(root.querySelectorAll<HTMLElement>('[data-comment-highlight]'))) {
        previous.set(el, el.getAttribute('data-comment-highlight') ?? '');
    }

    const painted = new Set<HTMLElement>();

    for (const comment of comments) {
        const start = startMarker(root, comment.id);
        const end = endMarker(root, comment.id);
        if (!start || !end) continue;

        const range = root.ownerDocument.createRange();
        range.setStartAfter(start);
        range.setEndBefore(end);

        /*
         * The text between the markers, and the elements that carry it. An element is painted whole only when
         * ALL of its text is inside the range; one that runs on past a marker (a paragraph's single run, say)
         * would colour text the comment never covered, so only the covered text node is wrapped instead.
         */
        const doc = root.ownerDocument;
        const inRange: Text[] = [];
        const texts = doc.createTreeWalker(range.commonAncestorContainer, NodeFilter.SHOW_TEXT);

        for (let text = texts.nextNode() as Text | null; text; text = texts.nextNode() as Text | null) {
            if (!text.data.trim() || text.parentElement?.closest(`.${MARKER_CLASS}`)) continue;
            if (range.intersectsNode(text)) inRange.push(text);
        }

        const covered = new Set(inRange);
        const reaches = (el: HTMLElement): boolean => {
            const own = doc.createTreeWalker(el, NodeFilter.SHOW_TEXT);

            for (let text = own.nextNode() as Text | null; text; text = own.nextNode() as Text | null) {
                if (!text.data.trim() || text.parentElement?.closest(`.${MARKER_CLASS}`)) continue;
                if (!covered.has(text)) return false;
            }

            return true;
        };

        const parents = new Set<HTMLElement>();

        for (const text of inRange) {
            let el = text.parentElement;
            if (!el) continue;

            // Climb while the parent is still entirely inside the range, to paint the outermost such element.
            while (el.parentElement && el.parentElement != root && reaches(el.parentElement) && el.parentElement.textContent?.trim()) {
                el = el.parentElement;
            }

            if (reaches(el)) {
                parents.add(el);
                continue;
            }

            const wrapper = doc.createElement('span');
            wrapper.setAttribute(WRAPPER_ATTR, '');
            text.replaceWith(wrapper);
            wrapper.appendChild(text);
            parents.add(wrapper);
        }

        parents.forEach((el) => {
            const hasHighlightedChild = Array.from(parents).some(
                (other) => other !== el && el.contains(other)
            );
            if (hasHighlightedChild) return;

            painted.add(el);

            if (previous.get(el) == comment.id && el.classList.contains(COMMENT_HIGHLIGHT_CLASS)) {
                return;
            }

            el.classList.add(COMMENT_HIGHLIGHT_CLASS);
            el.setAttribute('data-comment-highlight', comment.id);
        });

        if (parents.size === 0 && !range.collapsed) {
            const wrapper = root.ownerDocument.createElement('span');
            wrapper.className = COMMENT_HIGHLIGHT_CLASS;
            wrapper.setAttribute('data-comment-highlight', comment.id);
            painted.add(wrapper);
            try {
                range.surroundContents(wrapper);
            } catch {
                wrapper.appendChild(range.extractContents());
                range.insertNode(wrapper);
            }
        }
    }

    // Whatever was highlighted before and is not part of any comment's range
    // now: the text moved out from between the markers, or the comment is gone.
    for (const el of previous.keys()) {
        if (painted.has(el)) continue;

        el.classList.remove(COMMENT_HIGHLIGHT_CLASS, COMMENT_HOVER_CLASS);
        el.removeAttribute('data-comment-highlight');

        // A wrapper made only to carry a highlight goes when the highlight does.
        if (el.hasAttribute(WRAPPER_ATTR)) el.replaceWith(...Array.from(el.childNodes));
    }
};

/**
 * Takes the painted highlights off a detached copy of the document, leaving the comment markers.
 * For comparing two states of the content; never for the live DOM, where the highlights are
 * the editor's to repaint.
 */
export const removeHighlights = (scope: ParentNode): void => {
    for (const el of Array.from(scope.querySelectorAll<HTMLElement>('[data-comment-highlight]'))) {
        el.classList.remove(COMMENT_HIGHLIGHT_CLASS, COMMENT_HOVER_CLASS);
        el.removeAttribute('data-comment-highlight');

        if (el.hasAttribute(WRAPPER_ATTR)) el.replaceWith(...Array.from(el.childNodes));
        else if (!el.getAttribute('class')) el.removeAttribute('class');
    }
};

export const revealComment = (root: HTMLElement, commentId: string): void => {
    const start = startMarker(root, commentId);
    const target =
        root.querySelector<HTMLElement>(`[data-comment-highlight="${CSS.escape(commentId)}"]`) ?? start;
    if (!target) return;

    target.scrollIntoView({ behavior: 'smooth', block: 'center' });

    root
        .querySelectorAll<HTMLElement>(`[data-comment-highlight="${CSS.escape(commentId)}"]`)
        .forEach((el) => el.classList.add(COMMENT_HOVER_CLASS));
    window.setTimeout(() => {
        root
            .querySelectorAll<HTMLElement>(`[data-comment-highlight="${CSS.escape(commentId)}"]`)
            .forEach((el) => el.classList.remove(COMMENT_HOVER_CLASS));
    }, 1500);
};
