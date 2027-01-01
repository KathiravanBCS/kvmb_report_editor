// Side panel listing variables; author drops {{variable}} tags; self-contained data/search
import { useEffect, useMemo, useRef, useState } from 'react';
import type { ReactNode } from 'react';
import { ActionIcon, Badge, Loader, Paper, ScrollArea, Stack, Text, TextInput, Tooltip } from '@mantine/core';
import { IconChevronRight, IconPlus, IconX } from '@tabler/icons-react';

import type { CreateVariableRequest, Variable } from '../../features/variables/variables';

import { NewVariablePanel } from './NewVariablePanel';
import type { VariableBlockReason } from '../../features/variables/variablePlacement';
import { NO_VARIABLE_COUNTS } from '../../features/variables/variableCounts';
import type { VariableCounts } from '../../features/variables/variableCounts';

/**
 * What a host that scopes the panel (e.g. to one template's variables) supplies in place of the
 * global list: the rows, their loading state, and an optional action beside the close button. The
 * Map-with-variable dialog uses the same list.
 */
export interface VariablesSource {
    variables: Variable[];
    isLoading?: boolean;
    error?: boolean;
    /** Shown when there are no variables at all. */
    emptyText?: string;
    headerActions?: ReactNode;
    /**
     * Gives the panel and Map with variable their new-variable card. Save the variable and resolve with the
     * stored record (with its id); reject to keep the card open and show the message.
     */
    onCreateVariable?(request: CreateVariableRequest): Promise<Variable> | Variable;
    /** Choices for the new variable's entity type; the field is hidden without any. */
    entityTypes?: readonly string[];
    /** Entity type a new variable is created under; none makes it a common variable. */
    newVariableEntityType?: string | null;
    /**
     * The host's import list, drawn inside Map with variable in place of its own list. `onBack` returns to
     * the list, `onImported` tells the dialog what was taken so it can show it. The dialog's search box
     * filters it (`search`), and its Cancel and Import buttons are put in `footer`, the dialog's button
     * row (null until the row has mounted).
     */
    renderImport?(actions: {
        onBack(): void;
        onImported(variables: Variable[]): void;
        search: string;
        footer: HTMLElement | null;
    }): ReactNode;
}

interface VariablesPanelViewProps extends VariablesSource {
    /** How many places the document tags each variable; a badge on its row. */
    counts?: VariableCounts;
    /** Called with the variable the author picked. */
    onInsert(variable: Variable): void;
    /** Why a variable cannot be inserted where the caret is now; its row is then greyed and says so. */
    blockReason?: VariableBlockReason;
    onClose(): void;
}

const usageLabel = (count: number) =>
    count == 0 ? 'Not used in this document' : count == 1 ? 'Used in 1 place' : `Used in ${count} places`;

/** Empty-state message for the current data / filter combination. */
const emptyMessage = (total: number, search: string, emptyText?: string) =>
    total == 0 ? emptyText ?? 'No variables available' : search ? 'No matching variables' : 'No variables available';

export const VariablesPanelView = ({
    variables,
    isLoading = false,
    error = false,
    emptyText,
    headerActions,
    onCreateVariable,
    entityTypes,
    newVariableEntityType,
    counts = NO_VARIABLE_COUNTS,
    onInsert,
    blockReason,
    onClose,
}: VariablesPanelViewProps) => {
    const [search, setSearch] = useState('');
    // The new-variable card above the list, as in Map with variable; only a host that takes new variables has it.
    const [adding, setAdding] = useState(false);
    // The variable just made: scrolled into view once the list has it.
    const [revealId, setRevealId] = useState<number | null>(null);
    const revealed = useRef<number | null>(null);
    const listRef = useRef<HTMLDivElement>(null);

    useEffect(() => {
        if (revealId == null || revealed.current == revealId) return;

        const row = listRef.current?.querySelector(`[data-variable-id="${revealId}"]`);
        if (!row) return;

        revealed.current = revealId;
        row.scrollIntoView({ block: 'nearest' });
    });

    const filtered = useMemo(() => {
        const term = search.trim().toLowerCase();
        const matching = term
            ? variables.filter((variable) =>
                  `${variable.variable_name} ${variable.variable_desc ?? ''}`
                      .toLowerCase()
                      .includes(term)
              )
            : variables;

        return [...matching].sort((a, b) => a.variable_name.localeCompare(b.variable_name));
    }, [variables, search]);

    return (
        <aside className="kvmb-ae-vars" aria-label="Variables">
            <button
                type="button"
                className="kvmb-ae-panel-collapse-bar"
                aria-label="Hide variables"
                title="Hide variables"
                onClick={onClose}
            >
                <IconChevronRight size={9} />
            </button>

            <div className="kvmb-ae-vars-head">
                <div className="kvmb-ae-vars-title-row">
                    <Text className="kvmb-ae-vars-title">Variables</Text>
                    <div className="kvmb-ae-vars-actions">
                        {headerActions}
                        {onCreateVariable && (
                            <Tooltip
                                label={adding ? 'Close new variable' : 'New variable'}
                                withArrow
                                openDelay={400}
                            >
                                <ActionIcon
                                    variant={adding ? 'filled' : 'light'}
                                    size="sm"
                                    aria-label={adding ? 'Close new variable' : 'New variable'}
                                    aria-expanded={adding}
                                    onClick={() => setAdding((open) => !open)}
                                >
                                    {adding ? <IconX size={14} /> : <IconPlus size={14} />}
                                </ActionIcon>
                            </Tooltip>
                        )}
                        <Tooltip label="Hide variables" withArrow openDelay={400}>
                            <ActionIcon
                                variant="subtle"
                                color="gray"
                                size="sm"
                                aria-label="Hide variables"
                                onClick={onClose}
                            >
                                <IconX size={14} />
                            </ActionIcon>
                        </Tooltip>
                    </div>
                </div>

                <TextInput
                    size="xs"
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
                />
            </div>

            {adding && onCreateVariable && (
                <div className="kvmb-ae-vars-new">
                    <NewVariablePanel
                        source={{ onCreateVariable, entityTypes, newVariableEntityType }}
                        onCreated={(created) => {
                            setSearch('');
                            setRevealId(created.variable_id);
                        }}
                        onClose={() => setAdding(false)}
                    />
                </div>
            )}

            <ScrollArea className="kvmb-ae-vars-list" p={8} viewportRef={listRef}>
                {isLoading ? (
                    <div className="kvmb-ae-vars-empty">
                        <Loader size="xs" />
                    </div>
                ) : error ? (
                    <Text className="kvmb-ae-vars-empty" c="red" size="xs">
                        Variables could not be loaded.
                    </Text>
                ) : filtered.length == 0 ? (
                    <Text className="kvmb-ae-vars-empty" c="dimmed" size="xs">
                        {emptyMessage(variables.length, search.trim(), emptyText)}
                    </Text>
                ) : (
                    filtered.map((variable) => {
                        const blocked = blockReason?.(variable) ?? null;

                        return (
                        <Paper
                            key={variable.variable_id}
                            data-variable-id={variable.variable_id}
                            withBorder
                            radius="sm"
                            p={8}
                            mb={4}
                            className="kvmb-ae-var"
                        >
                            <Tooltip label={blocked} disabled={!blocked} withArrow multiline w={220} openDelay={200}>
                                {/* A disabled button swallows hover; the wrapper receives it. */}
                                <span className="kvmb-ae-var-add-wrap">
                                    <ActionIcon
                                        variant="filled"
                                        color="blue"
                                        title={blocked ? undefined : `Insert ${variable.variable_name}`}
                                        aria-label={`Insert ${variable.variable_name}`}
                                        className="kvmb-ae-var-add"
                                        disabled={!!blocked}
                                        // Prevent blur; plain click would blur editor before insert runs
                                        onMouseDown={(event) => event.preventDefault()}
                                        onClick={() => onInsert(variable)}
                                    >
                                        +
                                    </ActionIcon>
                                </span>
                            </Tooltip>
                            <Stack gap={0} className="kvmb-ae-var-text">
                                <div className="kvmb-ae-var-title">
                                    <Text fw={700} size="xs" className="kvmb-ae-var-name">
                                        {variable.variable_name}
                                    </Text>
                                    <Tooltip
                                        label={usageLabel(counts[variable.variable_id] ?? 0)}
                                        withArrow
                                        openDelay={300}
                                    >
                                        <Badge
                                            size="sm"
                                            variant="light"
                                            color={counts[variable.variable_id] ? 'blue' : 'gray'}
                                            className="kvmb-ae-var-count"
                                            aria-label={usageLabel(counts[variable.variable_id] ?? 0)}
                                        >
                                            {counts[variable.variable_id] ?? 0}
                                        </Badge>
                                    </Tooltip>
                                </div>
                                <Text c="dimmed" className="kvmb-ae-var-desc">
                                    {variable.variable_desc}
                                </Text>
                            </Stack>
                        </Paper>
                        );
                    })
                )}
            </ScrollArea>
        </aside>
    );
};

