// "Map with variable": turns a run of selected text into a {{variable}} tag.
import { useEffect, useMemo, useRef, useState } from 'react';
import {
    ActionIcon,
    Alert,
    Button,
    Group,
    Loader,
    Modal,
    ScrollArea,
    Stack,
    Text,
    TextInput,
    Tooltip,
    UnstyledButton,
} from '@mantine/core';
import {
    IconAlertCircle,
    IconArrowNarrowDown,
    IconArrowNarrowUp,
    IconCheck,
    IconGripVertical,
    IconPlus,
    IconTransitionBottom,
    IconX,
} from '@tabler/icons-react';

import type { Variable } from '../../features/variables/variables';

import { NewVariablePanel } from './NewVariablePanel';
import type { VariablesSource } from './VariablesPanel';
import type { VariableBlockReason } from '../../features/variables/variablePlacement';

/** One place the text was found. */
export interface MapVariableMatch {
    page: number;
}

/** What is left to map once one occurrence has been replaced, and which one the dialog is on next. */
export interface MapVariableStep {
    remaining: number;
    next: number;
}

interface MapVariableDialogProps {
    opened: boolean;
    onClose(): void;
    selectedText: string;
    matches: MapVariableMatch[];
    onGoToMatch(index: number): void;
    /** Replaces the occurrence at `index` (the selection when null); null when nothing was replaced. */
    onApply(variable: Variable, index: number | null): MapVariableStep | null;
    onApplyAll(variable: Variable): void;
    /** Why a variable cannot replace the selection; its row is then greyed and says so. */
    blockReason?: VariableBlockReason;
    /** A host that scopes the variables (a template's own) lists those, and is told of a new one. */
    source?: VariablesSource;
}

/** How much of the dialog must stay on screen, so it can always be dragged back. */
const HANDLE_MARGIN = 80;

/** The import list is a little taller than the variable list: it carries a count and Select all above its rows. */
const IMPORT_LIST_HEIGHT = 230;

/** How much of a long selection to show before trailing off. */
const PREVIEW_LIMIT = 400;

export const MapVariableDialog = ({
    opened,
    onClose,
    selectedText,
    matches,
    onGoToMatch,
    onApply,
    onApplyAll,
    blockReason,
    source,
}: MapVariableDialogProps) => {
    const occurrences = matches.length;
    const [visited, setVisited] = useState<number | null>(null);

    const step = (direction: 1 | -1) => {
        if (occurrences == 0) return;

        const from = visited ?? (direction == 1 ? -1 : 0);
        const next = (from + direction + occurrences) % occurrences;

        setVisited(next);
        onGoToMatch(next);
    };
    const [offset, setOffset] = useState({ x: 0, y: 0 });
    const drag = useRef<{
        pointerX: number;
        pointerY: number;
        homeX: number;
        homeY: number;
        width: number;
    } | null>(null);
    const data = source?.variables;
    const isLoading = !!source?.isLoading;
    const error = !!source?.error;
    const [search, setSearch] = useState('');
    const [chosen, setChosen] = useState<number | null>(null);
    const [adding, setAdding] = useState(false);
    // The host's import list shown in place of this dialog's own, when the host has one.
    const [importing, setImporting] = useState(false);
    // Where the import list puts its buttons while it is open; null until that row has mounted.
    const [footerSlot, setFooterSlot] = useState<HTMLElement | null>(null);
    // The variable just created: scrolled into view once the refetched list has it.
    const [revealId, setRevealId] = useState<number | null>(null);
    const revealed = useRef<number | null>(null);
    const listRef = useRef<HTMLDivElement>(null);

    const onCreated = (created: Variable) => {
        setSearch('');
        setChosen(created.variable_id);
        setRevealId(created.variable_id);
    };

    // After an import the list shows what came in; a single variable is also picked, ready to replace with.
    const onImported = (imported: Variable[]) => {
        if (imported.length == 0) return;

        setSearch('');
        setRevealId(imported[0].variable_id);
        if (imported.length == 1) setChosen(imported[0].variable_id);
    };

    // Focus is not inside the dialog once the import list replaces the button that opened it, so Escape is read on the window.
    useEffect(() => {
        if (!importing) return;

        const back = (event: KeyboardEvent) => {
            if (event.key != 'Escape') return;

            event.stopPropagation();
            setImporting(false);
        };

        window.addEventListener('keydown', back, true);
        return () => window.removeEventListener('keydown', back, true);
    }, [importing]);

    useEffect(() => {
        if (revealId == null || revealed.current == revealId) return;

        const row = listRef.current?.querySelector(`[data-variable-id="${revealId}"]`);
        if (!row) return;

        revealed.current = revealId;
        row.scrollIntoView({ block: 'nearest' });
    });

    const filtered = useMemo(() => {
        const all = data ?? [];
        const term = search.trim().toLowerCase();
        const matching = term
            ? all.filter((variable) =>
                  `${variable.variable_name} ${variable.variable_desc ?? ''}`
                      .toLowerCase()
                      .includes(term)
              )
            : all;

        return [...matching].sort((a, b) => a.variable_name.localeCompare(b.variable_name));
    }, [data, search]);

    const selected = (data ?? []).find((variable) => variable.variable_id == chosen) ?? null;

    const close = () => {
        revealed.current = null;
        setRevealId(null);
        setChosen(null);
        setSearch('');
        setAdding(false);
        setImporting(false);
        setVisited(null);
        setOffset({ x: 0, y: 0 });
        onClose();
    };

    const startDrag = (event: React.PointerEvent<HTMLDivElement>) => {
        if ((event.target as HTMLElement).closest('button')) return;

        const box = event.currentTarget.getBoundingClientRect();

        event.preventDefault();
        event.currentTarget.setPointerCapture(event.pointerId);
        drag.current = {
            pointerX: event.clientX,
            pointerY: event.clientY,
            homeX: box.left - offset.x,
            homeY: box.top - offset.y,
            width: box.width,
        };
    };

    const onDrag = (event: React.PointerEvent<HTMLDivElement>) => {
        const from = drag.current;
        if (!from) return;

        const left = from.homeX + event.clientX - from.pointerX;
        const top = from.homeY + event.clientY - from.pointerY;

        const clampedLeft = Math.min(
            Math.max(left, HANDLE_MARGIN - from.width),
            window.innerWidth - HANDLE_MARGIN
        );
        const clampedTop = Math.min(Math.max(top, 0), window.innerHeight - HANDLE_MARGIN);

        setOffset({ x: clampedLeft - from.homeX, y: clampedTop - from.homeY });
    };

    const endDrag = (event: React.PointerEvent<HTMLDivElement>) => {
        drag.current = null;
        event.currentTarget.releasePointerCapture?.(event.pointerId);
    };

    // The dialog stays for the next occurrence and closes when none is left.
    const apply = () => {
        if (!selected) return;

        const step = onApply(selected, visited);
        if (!step) return;

        if (step.remaining == 0) close();
        else setVisited(step.next);
    };

    const applyAll = () => {
        if (!selected) return;
        onApplyAll(selected);
        close();
    };

    // An Array variable repeats table rows, so it replaces the selection only, never every match in the text.
    const isArray = selected?.variable_type == 'Array';
    const canReplaceAll = occurrences > 1 && !isArray;

    const preview =
        selectedText.length > PREVIEW_LIMIT
            ? `${selectedText.slice(0, PREVIEW_LIMIT)}…`
            : selectedText;

    return (
        <Modal
            opened={opened}
            onClose={close}
            title={
                <Tooltip label="Drag to move" position="bottom" openDelay={300} withinPortal>
                    <div
                        className="kvmb-ae-mapvar-handle"
                        onPointerDown={startDrag}
                        onPointerMove={onDrag}
                        onPointerUp={endDrag}
                        onPointerCancel={endDrag}
                    >
                        <IconGripVertical
                            size={14}
                            className="kvmb-ae-mapvar-grip"
                            aria-hidden="true"
                        />
                        Map with variable
                    </div>
                </Tooltip>
            }
            size="md"
            centered
            withOverlay={false}
            // Escape belongs to the new-variable card, and to the import list, while one is open.
            closeOnEscape={!adding && !importing}
            styles={{
                content: { position: 'relative', left: offset.x, top: offset.y },
            }}
            classNames={{ content: 'kvmb-ae-mapvar' }}
        >
            <Stack gap="xs">
                <div>
                    <Text size="xs" fw={500} mb={4}>
                        Selected text
                    </Text>
                    <Text
                        size="xs"
                        c="dimmed"
                        style={{
                            whiteSpace: 'pre-wrap',
                            wordBreak: 'break-word',
                            maxHeight: 64,
                            overflowY: 'auto',
                            padding: '6px 8px',
                            borderRadius: 6,
                            border: '1px solid var(--mantine-color-gray-3)',
                            background: 'var(--mantine-color-gray-0)',
                        }}
                    >
                        {preview}
                    </Text>

                    <Group gap={6} mt={4} wrap="nowrap">
                        <Text size="xs" c="dimmed">
                            {occurrences <= 1
                                ? 'Appears once in this document'
                                : `Appears ${occurrences} times in this document (whole word, any case)`}
                        </Text>

                        {occurrences > 1 && (
                            <Group gap={4} wrap="nowrap" ml="auto">
                                <Tooltip label="Previous occurrence" withArrow openDelay={400}>
                                    <ActionIcon
                                        size="xs"
                                        variant="default"
                                        aria-label="Previous occurrence"
                                        onClick={() => step(-1)}
                                    >
                                        <IconArrowNarrowUp size={12} />
                                    </ActionIcon>
                                </Tooltip>

                                <Text size="xs" c="dimmed" style={{ whiteSpace: 'nowrap' }}>
                                    {visited == null
                                        ? `–/${occurrences}`
                                        : `${visited + 1}/${occurrences}${
                                              matches[visited]?.page
                                                  ? ` · p.${matches[visited].page}`
                                                  : ''
                                          }`}
                                </Text>

                                <Tooltip label="Next occurrence" withArrow openDelay={400}>
                                    <ActionIcon
                                        size="xs"
                                        variant="default"
                                        aria-label="Next occurrence"
                                        onClick={() => step(1)}
                                    >
                                        <IconArrowNarrowDown size={12} />
                                    </ActionIcon>
                                </Tooltip>
                            </Group>
                        )}
                    </Group>
                </div>

                <div
                    onKeyDown={(event) => {
                        if (event.key == 'Escape' && adding) setAdding(false);
                    }}
                >
                    <Text size="xs" fw={500} mb={4}>
                        Variable
                    </Text>

                    <Group gap={6} mb={8} wrap="nowrap" align="center">
                        <TextInput
                            size="xs"
                            style={{ flex: 1 }}
                            placeholder="Search variables..."
                            aria-label="Search variables"
                            value={search}
                            onChange={(event) => setSearch(event.currentTarget.value)}
                            rightSection={
                                search ? (
                                    <ActionIcon
                                        size="xs"
                                        variant="subtle"
                                        color="gray"
                                        aria-label="Clear search"
                                        onClick={() => setSearch('')}
                                    >
                                        <IconX size={12} />
                                    </ActionIcon>
                                ) : null
                            }
                            data-autofocus
                        />

                        {source?.onCreateVariable && <Tooltip
                            label={adding ? 'Close new variable' : 'Add a new variable'}
                            withArrow
                            openDelay={400}
                            withinPortal
                        >
                            <ActionIcon
                                size={30}
                                variant={adding ? 'filled' : 'default'}
                                aria-label={adding ? 'Close new variable' : 'Add a new variable'}
                                aria-expanded={adding}
                                onClick={() => {
                                    setImporting(false);
                                    setAdding((open) => !open);
                                }}
                            >
                                {adding ? <IconX size={16} /> : <IconPlus size={16} />}
                            </ActionIcon>
                        </Tooltip>}

                        {source?.renderImport && (
                            <Tooltip
                                label={importing ? 'Close import' : 'Import variables'}
                                withArrow
                                openDelay={400}
                                withinPortal
                            >
                                <ActionIcon
                                    size={30}
                                    variant={importing ? 'filled' : 'default'}
                                    aria-label={importing ? 'Close import' : 'Import variables'}
                                    aria-expanded={importing}
                                    onClick={() => {
                                        setAdding(false);
                                        setImporting((open) => !open);
                                    }}
                                >
                                    {importing ? <IconX size={16} /> : <IconTransitionBottom size={16} />}
                                </ActionIcon>
                            </Tooltip>
                        )}
                    </Group>

                    {adding && (
                        <NewVariablePanel
                            onCreated={onCreated}
                            onClose={() => setAdding(false)}
                            source={source}
                        />
                    )}

                    {importing && source?.renderImport ? (
                        // The host's import list takes the list's place; the search box above filters it, and its
                        // buttons go in the footer below.
                        <div className="kvmb-ae-var-well" style={{ height: IMPORT_LIST_HEIGHT }}>
                            {source.renderImport({
                                onBack: () => setImporting(false),
                                onImported,
                                search,
                                footer: footerSlot,
                            })}
                        </div>
                    ) : error ? (
                        <Alert icon={<IconAlertCircle size={16} />} color="red">
                            Variables could not be loaded.
                        </Alert>
                    ) : (
                        <ScrollArea
                            h={190}
                            viewportRef={listRef}
                            type="auto"
                            scrollbarSize={8}
                            offsetScrollbars="present"
                            className="kvmb-ae-var-well"
                        >
                            {isLoading ? (
                                <Group justify="center" py="md">
                                    <Loader size="xs" />
                                </Group>
                            ) : filtered.length == 0 ? (
                                <Text c="dimmed" size="xs" ta="center" py="md">
                                    {(data?.length ?? 0) == 0
                                        ? 'No variables available'
                                        : 'No matching variables'}
                                </Text>
                            ) : (
                                filtered.map((variable) => {
                                    const picked = variable.variable_id == chosen;
                                    const blocked = blockReason?.(variable) ?? null;

                                    return (
                                        <Tooltip
                                            key={variable.variable_id}
                                            label={blocked}
                                            disabled={!blocked}
                                            withArrow
                                            multiline
                                            w={240}
                                            openDelay={200}
                                            withinPortal
                                        >
                                        <UnstyledButton
                                            data-variable-id={variable.variable_id}
                                            onClick={() => {
                                                if (!blocked) setChosen(picked ? null : variable.variable_id);
                                            }}
                                            aria-pressed={picked}
                                            aria-disabled={!!blocked}
                                            className={`kvmb-ae-var-row${
                                                picked ? ' kvmb-ae-var-row-on' : ''
                                            }${blocked ? ' kvmb-ae-var-row-disabled' : ''}`}
                                        >
                                            <Stack gap={0} className="kvmb-ae-var-text">
                                                <Text fw={700} size="xs" className="kvmb-ae-var-name">
                                                    {variable.variable_name}
                                                </Text>
                                                <Text c="dimmed" className="kvmb-ae-var-desc">
                                                    {variable.variable_desc}
                                                </Text>
                                            </Stack>

                                            <span className="kvmb-ae-var-check">
                                                {picked && <IconCheck size={16} />}
                                            </span>
                                        </UnstyledButton>
                                        </Tooltip>
                                    );
                                })
                            )}
                        </ScrollArea>
                    )}
                </div>

                {selected && !importing && (
                    <Text size="xs" c="dimmed">
                        The selected text will be replaced with{' '}
                        <Text span className="kvmb-ae-var-chosen">
                            {`{{${selected.variable_name}}}`}
                        </Text>
                    </Text>
                )}

                {/* The import list puts its Cancel and Import buttons here, in place of the three below. */}
                {importing && <Group justify="flex-end" gap="xs" ref={setFooterSlot} />}

                <Group justify="flex-end" gap="xs" style={importing ? { display: 'none' } : undefined}>
                    <Button size="xs" variant="default" onClick={close}>
                        Cancel
                    </Button>
                    <Button size="xs" variant="light" onClick={apply} disabled={!selected}>
                        Replace
                    </Button>
                    <Tooltip
                        label={
                            isArray
                                ? 'An Array variable repeats a table row, so it replaces the selected text only'
                                : 'This text appears only once'
                        }
                        multiline
                        w={isArray ? 240 : undefined}
                        disabled={!isArray && occurrences > 1}
                        withinPortal
                    >
                        <span style={{ display: 'inline-flex' }}>
                            <Button
                                size="xs"
                                onClick={applyAll}
                                disabled={!selected || !canReplaceAll}
                            >
                                {canReplaceAll ? `Replace all (${occurrences})` : 'Replace all'}
                            </Button>
                        </span>
                    </Tooltip>
                </Group>
            </Stack>
        </Modal>
    );
};
