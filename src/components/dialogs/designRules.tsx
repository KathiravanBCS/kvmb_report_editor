// Shared by the Page background and Watermark dialogs: a list of rules, each printed on its own
// pages, where later rules win on the pages they share.
import { useState } from 'react';
import type { ReactNode } from 'react';
import { ActionIcon, Alert, Group, Select, Stack, Text, TextInput } from '@mantine/core';
import { IconAlertTriangle, IconArrowDown, IconArrowUp, IconTrash } from '@tabler/icons-react';

import {
    LAST_PAGE_SPAN,
    describePageSpans,
    firstCoveredPage,
    formatPageSpans,
    parsePageSpans,
} from '../../features/page-design/pageDesign';
import type { PageSpan } from '../../features/page-design/pageDesign';

interface PageRule {
    id: string;
    spans: PageSpan[];
}

/** Word's "Apply to" list, widened to the targets a rule can carry. */
type TargetKind = 'current' | 'range' | 'selected' | 'last' | 'document';

const TARGET_OPTIONS: { value: TargetKind; label: string }[] = [
    { value: 'current', label: 'Current page' },
    { value: 'range', label: 'Page range' },
    { value: 'selected', label: 'Selected pages' },
    { value: 'last', label: 'Last page' },
    { value: 'document', label: 'Whole document' },
];

const targetKindOf = (spans: PageSpan[]): TargetKind => {
    if (!spans.length) return 'document';

    const [span] = spans;

    if (spans.length == 1) {
        if (span.from == -1 && span.to == -1) return 'last';
        if (span.from > 0 && (span.to == null || span.to > 0)) return 'range';
    }

    return 'selected';
};

/** The "Apply to" choice for one rule, with its page inputs and hints. */
export const PageTargetFields = ({
    spans,
    pageCount,
    currentPage,
    noun,
    onChange,
    onTargetError,
}: {
    spans: PageSpan[];
    pageCount: number;
    currentPage: number;
    noun: string;
    onChange(spans: PageSpan[]): void;
    onTargetError(message: string): void;
}) => {
    const [kind, setKind] = useState<TargetKind>(() => targetKindOf(spans));
    const [fromText, setFromText] = useState(() => {
        const [span] = spans;
        return span && span.from > 0 ? String(span.from) : String(currentPage);
    });
    const [toText, setToText] = useState(() => {
        const [span] = spans;
        return span && span.to != null && span.to > 0 ? String(span.to) : '';
    });
    const [listText, setListText] = useState(() => {
        const plain = spans.filter((span) => span.from > 0);

        return plain.length ? formatPageSpans(plain) : String(currentPage);
    });
    const [targetError, setTargetError] = useState('');

    const fail = (message: string) => {
        setTargetError(message);
        onTargetError(message);
    };

    const commit = (next: PageSpan[]) => {
        setTargetError('');
        onTargetError('');
        onChange(next);
    };

    const commitTarget = (next: TargetKind, from: string, to: string, list: string) => {
        if (next == 'document') return commit([]);
        if (next == 'last') return commit([{ ...LAST_PAGE_SPAN }]);
        if (next == 'current') return commit([{ from: currentPage, to: currentPage }]);

        if (next == 'range') {
            const start = Number.parseInt(from, 10);
            if (!Number.isFinite(start) || start < 1) {
                return fail('Enter a page number of 1 or more.');
            }

            const hasEnd = !!to.trim();
            const end = hasEnd ? Number.parseInt(to, 10) : null;

            if (hasEnd && (!Number.isFinite(end as number) || (end as number) < 1)) {
                return fail('Enter a page number of 1 or more.');
            }

            if (end != null && end < start) {
                return fail('"From page" must not be after "To page".');
            }

            return commit([{ from: start, to: end }]);
        }

        const parsed = parsePageSpans(list);
        if (!parsed) return fail('Use page numbers and ranges, e.g. 1, 3, 5-7.');

        return commit(parsed);
    };

    const covered = firstCoveredPage({ spans }, pageCount);

    return (
        <Stack gap="sm">
            <Select
                size="xs"
                label="Apply to"
                allowDeselect={false}
                comboboxProps={{ withinPortal: true, zIndex: 10010 }}
                data={TARGET_OPTIONS}
                value={kind}
                onChange={(value) => {
                    if (!value) return;

                    const next = value as TargetKind;

                    setKind(next);
                    commitTarget(next, fromText, toText, listText);
                }}
            />

            {kind == 'range' && (
                <Group gap="xs" grow align="flex-start">
                    <TextInput
                        size="xs"
                        label="From page"
                        inputMode="numeric"
                        value={fromText}
                        error={targetError || undefined}
                        onChange={(event) => {
                            const next = event.currentTarget.value;
                            setFromText(next);
                            commitTarget('range', next, toText, listText);
                        }}
                    />
                    <TextInput
                        size="xs"
                        label="To page"
                        inputMode="numeric"
                        placeholder="End of document"
                        value={toText}
                        onChange={(event) => {
                            const next = event.currentTarget.value;
                            setToText(next);
                            commitTarget('range', fromText, next, listText);
                        }}
                    />
                </Group>
            )}

            {kind == 'range' && (
                <Text size="xs" c="dimmed" mt={-4}>
                    Leave “To page” empty to run to the end of the document.
                </Text>
            )}

            {kind == 'selected' && (
                <TextInput
                    size="xs"
                    label="Pages"
                    placeholder="e.g. 1, 3, 5-7"
                    value={listText}
                    error={targetError || undefined}
                    onChange={(event) => {
                        const next = event.currentTarget.value;
                        setListText(next);
                        commitTarget('selected', fromText, toText, next);
                    }}
                />
            )}

            {kind == 'current' && (
                <Text size="xs" c="dimmed" mt={-4}>
                    Page {currentPage} — the page in view when this dialog opened.
                </Text>
            )}

            {kind == 'last' && (
                <Text size="xs" c="dimmed" mt={-4}>
                    Always the closing page, whatever the document grows to.
                </Text>
            )}

            {!targetError && covered == null && (
                <Alert color="orange" icon={<IconAlertTriangle size={16} />} p="xs">
                    <Text size="xs">
                        The document has {pageCount} page{pageCount == 1 ? '' : 's'}, so this {noun}{' '}
                        is not painted yet. It is kept, and appears once the document reaches those
                        pages.
                    </Text>
                </Alert>
            )}
        </Stack>
    );
};

/** The rules in paint order, each with move and delete buttons. */
export const RuleList = <T extends PageRule>({
    rules,
    selectedId,
    pageCount,
    label,
    noun,
    thumbnail,
    summary,
    onSelect,
    onMove,
    onRemove,
}: {
    rules: T[];
    selectedId: string;
    pageCount: number;
    label: string;
    noun: string;
    thumbnail(rule: T): ReactNode;
    summary(rule: T): string;
    onSelect(id: string): void;
    onMove(index: number, delta: number): void;
    onRemove(id: string): void;
}) => (
    <Stack gap={6} role="listbox" aria-label={label}>
        {rules.map((rule, index) => (
            <div
                key={rule.id}
                role="option"
                tabIndex={0}
                aria-selected={rule.id == selectedId}
                className="kvmb-ae-bg-rule"
                onClick={() => onSelect(rule.id)}
                onKeyDown={(event) => {
                    if (event.key == 'Enter' || event.key == ' ') {
                        event.preventDefault();
                        onSelect(rule.id);
                    }
                }}
            >
                {thumbnail(rule)}

                <div className="kvmb-ae-bg-rule-text">
                    <Text size="xs" fw={600} truncate>
                        {describePageSpans(rule.spans, pageCount)}
                    </Text>
                    <Text size="xs" c="dimmed" truncate>
                        {summary(rule)}
                    </Text>
                </div>

                <Group gap={2} wrap="nowrap">
                    <ActionIcon
                        variant="subtle"
                        color="gray"
                        size="sm"
                        aria-label="Move down in paint order"
                        disabled={index == rules.length - 1}
                        onClick={(event) => {
                            event.stopPropagation();
                            onMove(index, 1);
                        }}
                    >
                        <IconArrowDown size={14} />
                    </ActionIcon>
                    <ActionIcon
                        variant="subtle"
                        color="gray"
                        size="sm"
                        aria-label="Move up in paint order"
                        disabled={index == 0}
                        onClick={(event) => {
                            event.stopPropagation();
                            onMove(index, -1);
                        }}
                    >
                        <IconArrowUp size={14} />
                    </ActionIcon>
                    <ActionIcon
                        variant="subtle"
                        color="red"
                        size="sm"
                        aria-label={`Delete this ${noun}`}
                        onClick={(event) => {
                            event.stopPropagation();
                            onRemove(rule.id);
                        }}
                    >
                        <IconTrash size={14} />
                    </ActionIcon>
                </Group>
            </div>
        ))}
    </Stack>
);
