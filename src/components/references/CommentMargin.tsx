/*
 * Floating comment balloons for the editor margin.
 */
import { useCallback, useLayoutEffect, useMemo, useState } from 'react';
import { ActionIcon, Avatar, Textarea, Tooltip } from '@mantine/core';
import { IconCaretDownFilled, IconCaretUpFilled, IconCheck, IconSend, IconX } from '@tabler/icons-react';

import { authorColorFrom, authorColorMap } from '../../features/references/authorColor';
import type { AuthorColor } from '../../features/references/authorColor';
import type { EditorComment } from '../../features/references/model';

interface CommentMarginProps {
    comments: EditorComment[];
    anchorRef: React.RefObject<HTMLElement | null>;
    left: number;
    activeCommentId: string | null;
    onActivate(id: string | null): void;
    onReply(commentId: string, text: string): void;
    onResolve(id: string): void;
    onReveal(id: string): void;
    currentUserEmail: string;
    /** Bumped whenever the document reflows, so positions are remeasured. */
    layoutVersion: number;
}

const BALLOON_WIDTH = 260;
const BALLOON_GAP = 14;
const BALLOON_MIN_HEIGHT = 90;

/*
 * Joins the author names into one memo key. A character no display name can
 * contain, so that two different casts cannot produce the same key and share
 * a colour assignment by accident.
 */
const AUTHOR_SEPARATOR = '\u001f';

const formatTime = (iso: string) => {
    if (!iso) return '';
    const date = new Date(iso);
    return Number.isNaN(date.getTime())
        ? ''
        : `${date.toLocaleDateString()} ${date.toLocaleTimeString([], {
              hour: '2-digit',
              minute: '2-digit',
          })}`;
};

const initialsOf = (name: string) =>
    name
        .split(/\s+/)
        .filter(Boolean)
        .slice(0, 2)
        .map((part) => part[0]?.toUpperCase())
        .join('') || '?';

const ReplyRow = ({
    reply,
    colors,
}: {
    reply: EditorComment['replies'][number];
    colors: Map<string, AuthorColor>;
}) => {
    const name = reply.authorName || reply.author;
    const color = authorColorFrom(colors, name);

    return (
        <div className="kvmb-ae-comment-reply">
            <Avatar size={20} radius="xl" color={color}>
                {initialsOf(name)}
            </Avatar>
            <div className="kvmb-ae-comment-reply-body">
                <div className="kvmb-ae-comment-reply-head">
                    <span className="kvmb-ae-comment-author" data-author-color={color}>
                        {name}
                    </span>
                    <span className="kvmb-ae-comment-time">{formatTime(reply.timestamp)}</span>
                </div>
                <div className="kvmb-ae-comment-text">{reply.text}</div>
            </div>
        </div>
    );
};

const Balloon = ({
    comment,
    colors,
    top,
    active,
    onActivate,
    onReply,
    onResolve,
    onReveal,
    currentUserEmail,
    goPrev,
    goNext,
}: {
    comment: EditorComment;
    colors: Map<string, AuthorColor>;
    top: number;
    active: boolean;
    onActivate(id: string | null): void;
    onReply(commentId: string, text: string): void;
    onResolve(id: string): void;
    onReveal(id: string): void;
    currentUserEmail: string;
    goPrev(): void;
    goNext(): void;
}) => {
    const [draft, setDraft] = useState('');

    const authorName = comment.authorName || comment.author;
    const authorTint = authorColorFrom(colors, authorName);

    const submitReply = () => {
        if (!draft.trim()) return;
        onReply(comment.id, draft);
        setDraft('');
    };

    return (
        <div
            className={`kvmb-ae-comment-balloon${active ? ' kvmb-ae-comment-balloon-active' : ''}`}
            style={{ top }}
            onClick={() => {
                onActivate(comment.id);
                onReveal(comment.id);
            }}
        >
            <div className="kvmb-ae-comment-thread">
                <div className="kvmb-ae-comment-root">
                    <Avatar size={24} radius="xl" color={authorTint}>
                        {initialsOf(authorName)}
                    </Avatar>
                    <div className="kvmb-ae-comment-reply-body">
                        <div className="kvmb-ae-comment-reply-head">
                            <span className="kvmb-ae-comment-author" data-author-color={authorTint}>
                                {authorName}
                            </span>
                            <span className="kvmb-ae-comment-time">{formatTime(comment.timestamp)}</span>
                        </div>
                        <div className="kvmb-ae-comment-text">{comment.text}</div>
                    </div>
                </div>

                {comment.replies.map((reply) => (
                    <ReplyRow key={reply.id} reply={reply} colors={colors} />
                ))}

                <div className="kvmb-ae-comment-reply-box">
                    <Textarea
                        size="xs"
                        placeholder="Reply"
                        autosize
                        minRows={1}
                        maxRows={4}
                        value={draft}
                        onChange={(event) => setDraft(event.currentTarget.value)}
                        onClick={(event) => event.stopPropagation()}
                        onKeyDown={(event) => {
                            if (event.key == 'Enter' && (event.ctrlKey || event.metaKey)) {
                                event.preventDefault();
                                submitReply();
                            }
                        }}
                    />
                    <Tooltip label="Send reply" withArrow openDelay={400}>
                        <ActionIcon
                            variant="subtle"
                            color="blue"
                            size="sm"
                            disabled={!draft.trim()}
                            aria-label="Send reply"
                            onMouseDown={(event) => event.preventDefault()}
                            onClick={(event) => {
                                event.stopPropagation();
                                submitReply();
                            }}
                        >
                            <IconSend size={14} />
                        </ActionIcon>
                    </Tooltip>
                </div>
            </div>

            <div className="kvmb-ae-comment-actions">
                {comment.author == currentUserEmail ? (
                    <Tooltip label="Delete comment" withArrow openDelay={400}>
                        <ActionIcon
                            variant="subtle"
                            color="red"
                            size="sm"
                            aria-label="Delete comment"
                            onMouseDown={(event) => event.preventDefault()}
                            onClick={(event) => {
                                event.stopPropagation();
                                onResolve(comment.id);
                            }}
                        >
                            <IconX size={14} />
                        </ActionIcon>
                    </Tooltip>
                ) : (
                    <Tooltip label="Resolve comment" withArrow openDelay={400}>
                        <ActionIcon
                            variant="subtle"
                            color="green"
                            size="sm"
                            aria-label="Resolve comment"
                            onMouseDown={(event) => event.preventDefault()}
                            onClick={(event) => {
                                event.stopPropagation();
                                onResolve(comment.id);
                            }}
                        >
                            <IconCheck size={14} />
                        </ActionIcon>
                    </Tooltip>
                )}

                <div className="kvmb-ae-comment-nav">
                    <ActionIcon
                        variant="subtle"
                        color="gray"
                        size="sm"
                        aria-label="Previous comment"
                        title="Previous comment"
                        onMouseDown={(event) => event.preventDefault()}
                        onClick={(event) => {
                            event.stopPropagation();
                            goPrev();
                        }}
                    >
                        <IconCaretUpFilled size={14} />
                    </ActionIcon>
                    <ActionIcon
                        variant="subtle"
                        color="gray"
                        size="sm"
                        aria-label="Next comment"
                        title="Next comment"
                        onMouseDown={(event) => event.preventDefault()}
                        onClick={(event) => {
                            event.stopPropagation();
                            goNext();
                        }}
                    >
                        <IconCaretDownFilled size={14} />
                    </ActionIcon>
                </div>
            </div>
        </div>
    );
};

export const CommentMargin = ({
    comments,
    anchorRef,
    left,
    activeCommentId,
    onActivate,
    onReply,
    onResolve,
    onReveal,
    currentUserEmail,
    layoutVersion,
}: CommentMarginProps) => {
    const [positions, setPositions] = useState<Record<string, number>>({});

    /*
     * Where each balloon sits, measured from the highlight it belongs to.
     *
     * A callback rather than an inline effect body because the measurement has
     * to be repeatable: the first pass runs before the document's embedded
     * serif fonts have loaded, and every line it measured moves once they do.
     */
    const measure = useCallback(() => {
        const anchor = anchorRef.current;
        if (!anchor || comments.length === 0) {
            setPositions({});
            return;
        }

        const entries: { id: string; top: number }[] = [];

        /*
         * The document's own box and the factor it is drawn at, read once: the
         * sheet is scaled by the zoom, and the margin this positions is scaled
         * by the same factor, so the rects have to be divided back down to the
         * document's unscaled coordinates.
         */
        const anchorBox = anchor.getBoundingClientRect();
        const scale = anchorBox.height / (anchor.offsetHeight || 1) || 1;

        for (const comment of comments) {
            /*
             * Every element the highlight covers, not just the first in
             * document order. A range spanning more than one paragraph gets
             * the enclosing block tagged as well as the text inside it, and
             * that block starts at the top of the whole passage — so taking
             * the first match put the balloon level with the paragraph rather
             * than with the sentence that was actually commented on.
             */
            const painted = Array.from(
                anchor.querySelectorAll<HTMLElement>(
                    `[data-comment-highlight="${CSS.escape(comment.id)}"]`
                )
            );

            const marker = anchor.querySelector<HTMLElement>(
                `.kvmb-comment-start[data-comment-id="${CSS.escape(comment.id)}"]`
            );

            /*
             * Measured from client rects rather than walked through offsetTop:
             * a highlight can be split across pages, sit inside a table cell or
             * a transformed sheet, and only its rect reflects where the reader
             * actually sees it. The topmost rect with real height wins, so a
             * zero-height wrapper around the text is skipped in favour of the
             * text itself.
             */
            const tops = [...painted, ...(marker ? [marker] : [])]
                .flatMap((el) => Array.from(el.getClientRects()))
                .filter((rect) => rect.height > 0)
                .map((rect) => rect.top);

            if (tops.length == 0) continue;

            entries.push({
                id: comment.id,
                top: (Math.min(...tops) - anchorBox.top) / scale,
            });
        }

        entries.sort((a, b) => a.top - b.top);

        const next: Record<string, number> = {};
        entries.forEach((entry, index) => {
            let top = entry.top;
            if (index > 0) {
                const prevBottom = next[entries[index - 1].id] + BALLOON_MIN_HEIGHT;
                top = Math.max(top, prevBottom);
            }
            next[entry.id] = top;
        });

        setPositions(next);
         
    }, [anchorRef, comments]);

    useLayoutEffect(() => {
        measure();
    }, [measure, layoutVersion]);

    /*
     * The document's own fonts are embedded and load after first paint. Text
     * measured under the fallback face sits at a different height, so every
     * balloon anchored to it is off until the real face arrives — which is what
     * made comments look displaced on a freshly opened document.
     */
    useLayoutEffect(() => {
        const fonts = document.fonts;
        if (!fonts) return;

        let cancelled = false;
        fonts.ready.then(() => {
            if (!cancelled) measure();
        });

        return () => {
            cancelled = true;
        };
    }, [measure]);

    /*
     * Reflow that no edit reports: images decoding to their natural size, a
     * table settling, the window resizing. Each changes where the commented
     * text sits without changing the comments themselves.
     */
    useLayoutEffect(() => {
        const anchor = anchorRef.current;
        if (!anchor || typeof ResizeObserver == 'undefined') return;

        const observer = new ResizeObserver(() => measure());
        observer.observe(anchor);

        return () => observer.disconnect();
    }, [anchorRef, measure]);

    const orderedIds = useMemo(() => comments.map((c) => c.id), [comments]);

    /*
     * Dealt once for the whole margin rather than per balloon, so every author
     * is weighed against every other one: two people can only be given the
     * same tint when the palette has genuinely run out. Recomputed only when
     * the cast changes — a name arriving or leaving — and not when a comment's
     * text or position does, so nobody is recoloured mid-edit.
     */
    const authorKey = comments
        .flatMap((comment) => [
            comment.authorName || comment.author,
            ...comment.replies.map((reply) => reply.authorName || reply.author),
        ])
        .join(AUTHOR_SEPARATOR);

    const colors = useMemo(
        () => authorColorMap(authorKey.split(AUTHOR_SEPARATOR)),
        [authorKey]);

    const gotoRelative = (id: string, delta: 1 | -1) => {
        const index = orderedIds.indexOf(id);
        if (index === -1) return;

        const next = orderedIds[(index + delta + orderedIds.length) % orderedIds.length];
        onActivate(next);
        onReveal(next);
    };

    if (comments.length === 0) return null;

    return (
        <div
            className="kvmb-ae-comment-margin"
            style={{ left, width: BALLOON_WIDTH + BALLOON_GAP }}
        >
            {comments.map((comment) => (
                <Balloon
                    key={comment.id}
                    comment={comment}
                    colors={colors}
                    top={positions[comment.id] ?? 0}
                    active={activeCommentId == comment.id}
                    onActivate={onActivate}
                    onReply={onReply}
                    onResolve={onResolve}
                    onReveal={onReveal}
                    currentUserEmail={currentUserEmail}
                    goPrev={() => gotoRelative(comment.id, -1)}
                    goNext={() => gotoRelative(comment.id, 1)}
                />
            ))}
        </div>
    );
};

export default CommentMargin;
