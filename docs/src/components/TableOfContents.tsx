import { useEffect, useRef, useState } from 'react';
import { Box, Button, Group, Text, UnstyledButton } from '@mantine/core';
import { IconArrowUp, IconList } from '@tabler/icons-react';

interface TocItem {
    id: string;
    label: string;
}

/** Height of the sticky header plus breathing room, used for scroll offsets. */
const HEADER_OFFSET = 84;

/**
 * Sticky "On this page" column like mantine.dev and MUI X: lists section headings
 * (`data-toc`), highlights the active section, and offers a quick back-to-top button.
 */
export function TableOfContents({ pageKey }: { pageKey: string }) {
    const [items, setItems] = useState<TocItem[]>([]);
    const [active, setActive] = useState<string | null>(null);
    const [showTop, setShowTop] = useState(false);
    /** Heading the reader clicked; it stays highlighted until they scroll by themselves. */
    const pinned = useRef<string | null>(null);

    useEffect(() => {
        const headings = Array.from(document.querySelectorAll<HTMLElement>('main [data-toc]'));
        setItems(headings.map((h) => ({ id: h.id, label: h.dataset.toc ?? h.textContent ?? '' })));

        const update = () => {
            setShowTop(window.scrollY > 360);
            if (pinned.current) {
                setActive(pinned.current);
                return;
            }
            // A section is active once its heading passes a line just under the sticky header.
            // The last few headings of a page often can never scroll up to that line, which used
            // to make the highlight jump straight to the final item. So over the last half screen
            // of scrolling, the sections still below the line share that distance evenly: each
            // short closing section gets its turn, in order, and the final one lights up at the
            // very bottom of the page.
            const line = HEADER_OFFSET + 8;
            const y = window.scrollY;
            const maxScroll = Math.max(0, document.documentElement.scrollHeight - window.innerHeight);
            const reachAt = headings.map((h) => h.getBoundingClientRect().top + y - line);
            const indexAt = (pos: number) => {
                let index = 0;
                reachAt.forEach((at, i) => {
                    if (at <= pos) index = i;
                });
                return index;
            };

            let index = indexAt(y);
            const tailStart = Math.max(0, maxScroll - window.innerHeight / 2);
            if (headings.length && reachAt[reachAt.length - 1] > maxScroll && y > tailStart) {
                const first = indexAt(tailStart);
                const share = headings.length - first;
                const span = maxScroll - tailStart;
                const step = span > 0 ? Math.floor(((y - tailStart) / span) * share) : share;
                index = Math.max(index, Math.min(headings.length - 1, first + step));
            }
            const current = headings[index]?.id ?? null;
            setActive(current);
        };

        // A click pins its heading. Only the reader's own scrolling (wheel, touch, keys,
        // dragging the scrollbar) releases it, not the smooth scroll the click started.
        const release = () => {
            if (pinned.current) {
                pinned.current = null;
                update();
            }
        };
        const onKey = (e: KeyboardEvent) => {
            if (['ArrowUp', 'ArrowDown', 'PageUp', 'PageDown', 'Home', 'End', ' '].includes(e.key)) release();
        };
        const onPointer = (e: PointerEvent) => {
            // A press on the page scrollbar lands on the root element.
            if (e.target === document.documentElement) release();
        };

        pinned.current = null;
        update();
        window.addEventListener('scroll', update, { passive: true });
        window.addEventListener('resize', update);
        window.addEventListener('wheel', release, { passive: true });
        window.addEventListener('touchstart', release, { passive: true });
        window.addEventListener('keydown', onKey);
        window.addEventListener('pointerdown', onPointer);
        return () => {
            window.removeEventListener('scroll', update);
            window.removeEventListener('resize', update);
            window.removeEventListener('wheel', release);
            window.removeEventListener('touchstart', release);
            window.removeEventListener('keydown', onKey);
            window.removeEventListener('pointerdown', onPointer);
        };
    }, [pageKey]);

    if (items.length < 2) return null;

    const scrollTo = (id: string) => {
        const el = document.getElementById(id);
        if (!el) return;
        pinned.current = id;
        setActive(id);
        const reduce = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
        window.scrollTo({
            top: el.getBoundingClientRect().top + window.scrollY - HEADER_OFFSET + 8,
            behavior: reduce ? 'auto' : 'smooth',
        });
        el.focus({ preventScroll: true });
    };

    const scrollTop = () => {
        pinned.current = null;
        const reduce = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
        window.scrollTo({ top: 0, behavior: reduce ? 'auto' : 'smooth' });
    };

    return (
        <Box component="nav" className="docs-toc" aria-label="Table of contents">
            <Group gap={7} mb="sm">
                <IconList size={15} stroke={1.8} style={{ color: 'var(--docs-text-muted)' }} aria-hidden />
                <Text fw={600} size="xs" c="dimmed">
                    On this page
                </Text>
            </Group>

            <div className="docs-toc-list">
                {items.map((item) => (
                    <UnstyledButton
                        key={item.id}
                        className="docs-toc-link"
                        data-active={item.id === active || undefined}
                        aria-current={item.id === active ? 'location' : undefined}
                        onClick={() => scrollTo(item.id)}
                    >
                        {item.label}
                    </UnstyledButton>
                ))}
            </div>

            {showTop && (
                <Button variant="subtle" color="gray" size="xs" mt="md" leftSection={<IconArrowUp size={13} />} onClick={scrollTop} px={6}>
                    Back to top
                </Button>
            )}
        </Box>
    );
}
