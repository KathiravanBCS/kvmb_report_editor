import { useCallback, useEffect, useRef, useState } from 'react';
import { createModelFromHtml } from 'roosterjs-content-model-core';
import { mergeModel } from 'roosterjs-content-model-dom';
import type { IEditor } from 'roosterjs-content-model-types';

import {
    appendFootnoteItem,
    footnoteMarkerHtml,
    newFootnoteId,
    readFootnotes,
    renumberFootnotes,
} from './model';
import type { Footnote } from './model';
import {
    addReply as addReplyToSpan,
    newCommentId,
    paintHighlights,
    rangeOverlapsComment,
    readComments,
    removeComment as removeCommentMarkers,
    revealComment,
    wrapRangeWithComment,
} from './model';
import type { EditorComment } from './model';
import { asUndoStep } from '../history/undoHistory';

interface ReferencesAuthor {
    email: string;
    name: string;
}

export interface References {
    footnotes: Footnote[];
    comments: EditorComment[];
    insertFootnote(text: string): void;
    revealFootnote(id: string): void;
    gotoPreviousFootnote(): void;
    gotoNextFootnote(): void;
    addComment(text: string): { id: string; error: null } | { id: null; error: string };
    addReply(commentId: string, text: string): void;
    removeComment(id: string): void;
    revealComment(id: string): void;
    /** Reveals the comment before the last one visited, wrapping; returns its id. */
    gotoPreviousComment(): string | null;
    gotoNextComment(): string | null;
    hasSelection: boolean;
    syncFromContent(): void;
}

interface UseReferencesOptions {
    editor: IEditor | null | undefined;
    getBody(): HTMLElement | null;
    author: ReferencesAuthor;
}

const isLive = (editor: IEditor | null | undefined): editor is IEditor =>
    !!editor && !editor.isDisposed();

const syncComments = (body: HTMLElement): EditorComment[] => {
    const comments = readComments(body);
    paintHighlights(body, comments);
    return comments;
};

export const useReferences = ({ editor, getBody, author }: UseReferencesOptions): References => {
    const [footnotes, setFootnotes] = useState<Footnote[]>([]);
    const [comments, setComments] = useState<EditorComment[]>([]);
    const [hasSelection, setHasSelection] = useState(false);

    const authorRef = useRef(author);
    const getBodyRef = useRef(getBody);
    useEffect(() => {
        authorRef.current = author;
        getBodyRef.current = getBody;
    }, [author, getBody]);
    useEffect(() => {
        footnotesRef.current = footnotes;
        commentsRef.current = comments;
    }, [footnotes, comments]);

    const activeFootnoteRef = useRef<string | null>(null);
    const footnotesRef = useRef<Footnote[]>([]);
    const activeCommentRef = useRef<string | null>(null);
    const commentsRef = useRef<EditorComment[]>([]);

    const syncFromContent = useCallback(() => {
        const body = getBodyRef.current();
        if (!body) return;

        setFootnotes(renumberFootnotes(body));
        setComments(syncComments(body));
    }, []);

    useEffect(() => {
        const body = getBodyRef.current();
        if (!isLive(editor) || !body) return;

        setFootnotes(readFootnotes(body));
        setComments(syncComments(body));
    }, [editor]);

    useEffect(() => {
        if (!isLive(editor)) return;

        const doc = editor.getDocument();
        const update = () => {
            if (!editor.getDOMHelper().hasFocus()) {
                setHasSelection(false);
                return;
            }

            const range = editor.getDOMHelper().getSelectionRange();
            setHasSelection(!!range && !range.collapsed);
        };

        update();
        doc.addEventListener('selectionchange', update);
        doc.addEventListener('focusin', update);
        doc.addEventListener('focusout', update);
        return () => {
            doc.removeEventListener('selectionchange', update);
            doc.removeEventListener('focusin', update);
            doc.removeEventListener('focusout', update);
        };
    }, [editor]);

    const insertFootnote = useCallback(
        (text: string) => {
            const trimmed = text.trim();
            if (!isLive(editor) || !trimmed) return;

            const footnote = {
                id: newFootnoteId(),
                text: trimmed,
                author: authorRef.current.email,
                authorName: authorRef.current.name,
            };

            editor.focus();

            // The marker and its body in one step: a snapshot with a marker and no body has the
            // marker swept away by the next renumber.
            asUndoStep(editor, () => {
                editor.formatContentModel(
                    (model, context) => {
                        context.skipUndoSnapshot = true;

                        const marker = createModelFromHtml(footnoteMarkerHtml(footnote));
                        return !!mergeModel(model, marker, context, { mergeFormat: 'none' });
                    },
                    { apiName: 'insertFootnote' }
                );

                const body = getBodyRef.current();
                if (body) {
                    appendFootnoteItem(body, footnote);
                    setFootnotes(renumberFootnotes(body));
                }
            });
        },
        [editor]
    );

    const revealFootnote = useCallback((id: string) => {
        const marker = getBodyRef.current()?.querySelector<HTMLElement>(
            `.footnote-ref[data-footnote-id="${CSS.escape(id)}"]`
        );
        if (!marker) return;

        activeFootnoteRef.current = id;
        marker.scrollIntoView({ behavior: 'smooth', block: 'center' });
        marker.classList.add('kvmb-ae-footnote-flash');
        window.setTimeout(() => marker.classList.remove('kvmb-ae-footnote-flash'), 1500);
    }, []);

    const gotoRelativeFootnote = useCallback((delta: 1 | -1) => {
        const list = footnotesRef.current;
        if (list.length === 0) return;

        const currentIndex = list.findIndex((f) => f.id === activeFootnoteRef.current);
        const nextIndex =
            currentIndex === -1 ? 0 : (currentIndex + delta + list.length) % list.length;

        revealFootnote(list[nextIndex].id);
    }, [revealFootnote]);

    const gotoPreviousFootnote = useCallback(() => gotoRelativeFootnote(-1), [gotoRelativeFootnote]);
    const gotoNextFootnote = useCallback(() => gotoRelativeFootnote(1), [gotoRelativeFootnote]);

    const addComment = useCallback(
        (text: string): { id: string; error: null } | { id: null; error: string } => {
            const trimmed = text.trim();
            if (!isLive(editor) || !trimmed) return { id: null, error: 'Enter a comment.' };

            const body = getBodyRef.current();
            // By the time this runs — New Comment click, then dialog submit —
            // the editor has lost focus, so fall back to the cached selection.
            const selection = editor.getDOMSelection();
            const range = selection?.type == 'range' ? selection.range : null;

            if (!body || !range || range.collapsed) {
                return { id: null, error: 'Select some text first to add a comment.' };
            }
            if (!body.contains(range.commonAncestorContainer)) {
                return { id: null, error: 'Select some text inside the document.' };
            }
            if (rangeOverlapsComment(body, range)) {
                return {
                    id: null,
                    error: 'That text already has a comment. Select text without one.',
                };
            }

            const comment: EditorComment = {
                id: newCommentId(),
                author: authorRef.current.email,
                authorName: authorRef.current.name,
                timestamp: new Date().toISOString(),
                text: trimmed,
                replies: [],
            };

            asUndoStep(editor, () => wrapRangeWithComment(range, comment));
            editor.focus();
            setComments(syncComments(body));
            return { id: comment.id, error: null };
        },
        [editor]
    );

    const addReply = useCallback(
        (commentId: string, text: string) => {
            const trimmed = text.trim();
            const body = getBodyRef.current();
            if (!body || !trimmed) return;

            const reply = {
                id: newCommentId(),
                author: authorRef.current.email,
                authorName: authorRef.current.name,
                timestamp: new Date().toISOString(),
                text: trimmed,
            };

            if (isLive(editor)) asUndoStep(editor, () => addReplyToSpan(body, commentId, reply));
            else addReplyToSpan(body, commentId, reply);

            setComments(syncComments(body));
        },
        [editor]
    );

    const removeComment = useCallback(
        (id: string) => {
            const body = getBodyRef.current();
            if (!body) return;

            if (isLive(editor)) {
                asUndoStep(editor, () => removeCommentMarkers(body, id));
                editor.focus();
            } else {
                removeCommentMarkers(body, id);
            }

            setComments(syncComments(body));
        },
        [editor]
    );

    const reveal = useCallback((id: string) => {
        const body = getBodyRef.current();
        if (!body) return;

        activeCommentRef.current = id;
        revealComment(body, id);
    }, []);

    // Document order, the order the margin lists them in, so stepping through
    // reads down the page rather than by when each comment was written.
    const gotoRelativeComment = useCallback(
        (delta: 1 | -1): string | null => {
            const list = commentsRef.current;
            if (list.length === 0) return null;

            const currentIndex = list.findIndex((c) => c.id === activeCommentRef.current);
            const nextIndex =
                currentIndex === -1 ? 0 : (currentIndex + delta + list.length) % list.length;

            reveal(list[nextIndex].id);
            return list[nextIndex].id;
        },
        [reveal]
    );

    const gotoPreviousComment = useCallback(() => gotoRelativeComment(-1), [gotoRelativeComment]);
    const gotoNextComment = useCallback(() => gotoRelativeComment(1), [gotoRelativeComment]);

    return {
        footnotes,
        comments,
        insertFootnote,
        revealFootnote,
        gotoPreviousFootnote,
        gotoNextFootnote,
        addComment,
        addReply,
        removeComment,
        revealComment: reveal,
        gotoPreviousComment,
        gotoNextComment,
        hasSelection,
        syncFromContent,
    };
};
