import { useEffect, useMemo, useRef, useState } from 'react';
import { Group, Modal, ScrollArea, Stack, Text, TextInput, UnstyledButton } from '@mantine/core';
import { IconArrowRight, IconCornerDownLeft, IconSearch } from '@tabler/icons-react';
import { searchEntries, type SearchEntry } from '../docsConfig';

interface DocsSearchModalProps {
    opened: boolean;
    onClose: () => void;
    onNavigate: (slug: string) => void;
}

export function DocsSearchModal({ opened, onClose, onNavigate }: DocsSearchModalProps) {
    const [query, setQuery] = useState('');
    const [selectedIndex, setSelectedIndex] = useState(0);
    const inputRef = useRef<HTMLInputElement>(null);

    useEffect(() => {
        if (opened) {
            setQuery('');
            setSelectedIndex(0);
            requestAnimationFrame(() => inputRef.current?.focus());
        }
    }, [opened]);

    const results = useMemo(() => {
        const q = query.trim().toLowerCase();
        if (!q) return searchEntries.slice(0, 10);
        return searchEntries.filter((entry) => {
            const hay = `${entry.title} ${entry.subtitle} ${entry.group} ${entry.keywords.join(' ')}`.toLowerCase();
            return q.split(/\s+/).every((part) => hay.includes(part));
        });
    }, [query]);

    useEffect(() => {
        setSelectedIndex(0);
    }, [query]);

    const grouped = useMemo(() => {
        const map = new Map<string, SearchEntry[]>();
        for (const item of results) {
            const list = map.get(item.group) ?? [];
            list.push(item);
            map.set(item.group, list);
        }
        return Array.from(map.entries());
    }, [results]);

    const handleSelect = (slug: string) => {
        onNavigate(slug);
        onClose();
    };

    const handleKeyDown = (event: React.KeyboardEvent) => {
        if (event.key === 'ArrowDown') {
            event.preventDefault();
            if (results.length) setSelectedIndex((i) => (i + 1) % results.length);
        } else if (event.key === 'ArrowUp') {
            event.preventDefault();
            if (results.length) setSelectedIndex((i) => (i - 1 + results.length) % results.length);
        } else if (event.key === 'Enter' && results[selectedIndex]) {
            event.preventDefault();
            handleSelect(results[selectedIndex].slug);
        }
    };

    let flatCursor = 0;

    return (
        <Modal
            opened={opened}
            onClose={onClose}
            withCloseButton={false}
            size="lg"
            padding={0}
            radius="md"
            centered={false}
            yOffset="10vh"
            aria-label="Search documentation"
            styles={{
                content: {
                    overflow: 'hidden',
                    border: '1px solid var(--docs-border)',
                    background: 'var(--docs-bg)',
                },
            }}
        >
            <div style={{ padding: '12px 14px', borderBottom: '1px solid var(--docs-border)' }}>
                <TextInput
                    ref={inputRef}
                    value={query}
                    onChange={(e) => setQuery(e.currentTarget.value)}
                    onKeyDown={handleKeyDown}
                    placeholder="Search pages, props, features, or API methods…"
                    leftSection={<IconSearch size={17} stroke={1.7} />}
                    rightSection={<span className="docs-kbd">Esc</span>}
                    rightSectionWidth={48}
                    variant="unstyled"
                    size="md"
                    aria-label="Search documentation"
                />
            </div>

            <ScrollArea.Autosize mah={400} px={8} py={8}>
                {results.length === 0 ? (
                    <Stack align="center" gap={6} py="xl">
                        <Text size="sm" fw={600}>
                            No matching documentation found
                        </Text>
                        <Text size="xs" c="dimmed">
                            Try searching for Word, PDF, Excel, variables or getDocument.
                        </Text>
                    </Stack>
                ) : (
                    <Stack gap="sm">
                        {grouped.map(([group, items]) => (
                            <div key={group}>
                                <Text size="xs" fw={600} c="dimmed" px={12} pb={4}>
                                    {group}
                                </Text>
                                <Stack gap={2}>
                                    {items.map((item) => {
                                        const idx = flatCursor++;
                                        const isSelected = idx === selectedIndex;
                                        return (
                                            <UnstyledButton
                                                key={item.id}
                                                className="docs-search-result"
                                                data-selected={isSelected || undefined}
                                                onMouseEnter={() => setSelectedIndex(idx)}
                                                onClick={() => handleSelect(item.slug)}
                                            >
                                                <div style={{ minWidth: 0 }}>
                                                    <Text size="sm" fw={600} className="docs-search-title" truncate>
                                                        {item.title}
                                                    </Text>
                                                    <Text size="xs" c="dimmed" lineClamp={1}>
                                                        {item.subtitle}
                                                    </Text>
                                                </div>
                                                {isSelected ? (
                                                    <IconCornerDownLeft
                                                        size={15}
                                                        style={{ flexShrink: 0, marginTop: 4, color: 'var(--docs-accent-text)' }}
                                                    />
                                                ) : (
                                                    <IconArrowRight size={15} style={{ flexShrink: 0, marginTop: 4, opacity: 0.35 }} />
                                                )}
                                            </UnstyledButton>
                                        );
                                    })}
                                </Stack>
                            </div>
                        ))}
                    </Stack>
                )}
            </ScrollArea.Autosize>

            <Group
                justify="space-between"
                px="md"
                py={8}
                style={{ borderTop: '1px solid var(--docs-border)', background: 'var(--docs-surface)' }}
            >
                <Group gap="md">
                    <Group gap={6}>
                        <span className="docs-kbd">↑</span>
                        <span className="docs-kbd">↓</span>
                        <Text size="xs" c="dimmed">
                            Navigate
                        </Text>
                    </Group>
                    <Group gap={6}>
                        <span className="docs-kbd">Enter</span>
                        <Text size="xs" c="dimmed">
                            Open
                        </Text>
                    </Group>
                </Group>
                <Text size="xs" c="dimmed">
                    {results.length} {results.length === 1 ? 'result' : 'results'}
                </Text>
            </Group>
        </Modal>
    );
}
