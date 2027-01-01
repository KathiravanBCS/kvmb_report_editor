
import { Fragment, useState } from 'react';
import {
    ActionIcon,
    Alert,
    Button,
    Checkbox,
    Code,
    FileInput,
    Group,
    Input,
    Modal,
    NumberInput,
    Radio,
    ScrollArea,
    Select,
    SimpleGrid,
    Slider,
    Stack,
    Text,
    TextInput,
    Textarea,
    Tooltip,
    UnstyledButton,
} from '@mantine/core';
import {
    IconAlertTriangle,
    IconCheck,
    IconChevronDown,
    IconChevronLeft,
    IconChevronRight,
    IconChevronUp,
    IconPhoto,
    IconPlus,
    IconSearch,
    IconX,
} from '@tabler/icons-react';

import { LoadingButton } from '../buttons/LoadingButton';
import { withMinDuration } from '../../utils/withMinDuration';

import { AnchoredColorField } from '../color/AnchoredColorField';
import { ColorPickerPanel } from '../color/ColorPickerPanel';
import { BorderPictogram, BorderStyleSample, PagePictogram, PageSizePictogram } from '../diagrams';
import type { BorderOperationKey } from '../diagrams';
import { BORDER_STYLES, COLOR_PALETTES, FONTS, TABLE_BORDER_WIDTHS } from '../../core/editor.constants';
import { MAX_PAGE_PICTURE_EDGE, compressImage } from '../../features/images/compressImage';
import { DIALOG_SHORTCUTS } from '../../features/keyboard/dialogShortcuts';
import { WORD_SHORTCUTS } from '../../features/keyboard/wordShortcuts';
import type { TableBorderState } from '../../core/editor.types';
import type { ListStartInfo } from '../../features/numbering/listContinuation';
import {
    MARGIN_PRESETS,
    MARGIN_PRESET_LABELS,
    MAX_PAGE_TWIPS,
    LONGEST_PAPER_SIDE,
    MIN_PAGE_TWIPS,
    PAGE_SIZES,
    cmToTwips,
    describePageSize,
    findMarginPreset,
    getPageSizeDef,
    inchToTwips,
    runningDistances,
    twipsToCm,
    twipsToInch,
} from '../../features/pagination/pageGeometry';
import type { MeasurementUnit, PageMetrics, PageSetup, Twips } from '../../features/pagination/pageGeometry';
import {
    ALL_EDGES,
    EMPTY_WATERMARK,
    WATERMARK_PRESETS,
    cloneWatermarks,
    createWatermarkRule,
    firstCoveredPage,
    hasPageBorder,
    hasWatermark,
    overtakenPages,
    pageBorderEdges,
    pageBorderInset,
    ptToPx,
} from '../../features/page-design/pageDesign';
import type {
    PageBorder,
    PageBorderEdges,
    PageBorderSetting,
    PageDesign,
    WatermarkFit,
    WatermarkRule,
    WatermarkSet,
    WatermarkSetting,
} from '../../features/page-design/pageDesign';
import { SheetWatermark } from '../canvas/PageLayers';
import { PageTargetFields, RuleList } from './designRules';
import { useRuleDraft } from '../../hooks/useRuleDraft';
import { DEFAULT_TOC_STYLE, DEFAULT_TOC_TITLE, TOC_STYLES, buildTocSampleHtml } from '../../features/toc/model';
import type { TocPlacement, TocStyleId } from '../../features/toc/model';
import { REMOVALS, confirmRemoval } from './confirmRemoval';
import { confirmOrientationChange } from './confirmOrientation';

interface BaseDialogProps {
    opened: boolean;
    onClose(): void;
}

export const InsertLinkDialog = ({
    opened,
    onClose,
    onSubmit,
    initialText,
}: BaseDialogProps & {
    onSubmit(value: { url: string; displayText: string; title: string }): void;
    initialText: string;
}) => {
    const [url, setUrl] = useState('');
    const [displayText, setDisplayText] = useState(initialText);
    const [title, setTitle] = useState('');

    const submit = () => {
        if (!url.trim()) return;
        onSubmit({ url: url.trim(), displayText: displayText.trim(), title: title.trim() });
        onClose();
    };

    return (
        <Modal opened={opened} onClose={onClose} title="Insert link" centered>
            <Stack gap="sm">
                <TextInput
                    label="Web address (URL)"
                    placeholder="https://example.com"
                    value={url}
                    onChange={(event) => setUrl(event.currentTarget.value)}
                    data-autofocus
                    required
                />
                <TextInput
                    label="Text to display"
                    placeholder="Link text"
                    value={displayText}
                    onChange={(event) => setDisplayText(event.currentTarget.value)}
                />
                <TextInput
                    label="Tooltip"
                    placeholder="Shown on hover"
                    value={title}
                    onChange={(event) => setTitle(event.currentTarget.value)}
                />
                <Group justify="flex-end" mt="xs">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button onClick={submit} disabled={!url.trim()}>
                        Insert
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

const GRID_ROWS = 8;
const GRID_COLS = 10;

export const InsertTableDialog = ({
    opened,
    onClose,
    onSubmit,
}: BaseDialogProps & { onSubmit(size: { rows: number; columns: number }): void }) => {
    const [hover, setHover] = useState({ rows: 0, columns: 0 });
    const [rows, setRows] = useState<number | string>(3);
    const [columns, setColumns] = useState<number | string>(3);

    const insert = (nextRows: number, nextColumns: number) => {
        if (nextRows > 0 && nextColumns > 0) {
            onSubmit({ rows: nextRows, columns: nextColumns });
            onClose();
        }
    };

    return (
        <Modal opened={opened} onClose={onClose} title="Insert table" centered size="auto">
            <Stack gap="sm">
                <div
                    className="kvmb-ae-table-grid"
                    onMouseLeave={() => setHover({ rows: 0, columns: 0 })}
                >
                    {Array.from({ length: GRID_ROWS }).map((_, rowIndex) =>
                        Array.from({ length: GRID_COLS }).map((__, colIndex) => (
                            <button
                                key={`${rowIndex}-${colIndex}`}
                                type="button"
                                aria-label={`${rowIndex + 1} by ${colIndex + 1} table`}
                                className={`kvmb-ae-table-cell${
                                    rowIndex < hover.rows && colIndex < hover.columns
                                        ? ' kvmb-ae-table-cell-on'
                                        : ''
                                }`}
                                onMouseEnter={() =>
                                    setHover({ rows: rowIndex + 1, columns: colIndex + 1 })
                                }
                                onClick={() => insert(rowIndex + 1, colIndex + 1)}
                            />
                        ))
                    )}
                </div>
                <Text size="xs" c="dimmed" ta="center">
                    {hover.rows > 0 ? `${hover.rows} × ${hover.columns} table` : 'Pick a size'}
                </Text>
                <Group grow>
                    <NumberInput label="Rows" min={1} max={100} value={rows} onChange={setRows} />
                    <NumberInput
                        label="Columns"
                        min={1}
                        max={50}
                        value={columns}
                        onChange={setColumns}
                    />
                </Group>
                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button onClick={() => insert(Number(rows) || 0, Number(columns) || 0)}>
                        Insert
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

export const TextPromptDialog = ({
    opened,
    onClose,
    onSubmit,
    title,
    label,
    placeholder,
    initialValue = '',
    confirmLabel = 'Apply',
}: BaseDialogProps & {
    onSubmit(value: string): void;
    title: string;
    label: string;
    placeholder?: string;
    initialValue?: string;
    confirmLabel?: string;
}) => {
    const [value, setValue] = useState(initialValue);

    const submit = () => {
        if (!value.trim()) return;
        onSubmit(value.trim());
        onClose();
    };

    return (
        <Modal opened={opened} onClose={onClose} title={title} centered>
            <Stack gap="sm">
                <TextInput
                    label={label}
                    placeholder={placeholder}
                    value={value}
                    onChange={(event) => setValue(event.currentTarget.value)}
                    onKeyDown={(event) => event.key == 'Enter' && submit()}
                    data-autofocus
                />
                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button leftSection={<IconCheck size={16} />} onClick={submit} disabled={!value.trim()}>
                        {confirmLabel}
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

// Ctrl/Cmd+Enter submits; Enter adds newline for multi-line content.
export const NotePromptDialog = ({
    opened,
    onClose,
    onSubmit,
    title,
    label,
    placeholder,
    confirmLabel = 'Add',
}: BaseDialogProps & {
    onSubmit(value: string): void;
    title: string;
    label: string;
    placeholder?: string;
    confirmLabel?: string;
}) => {
    const [value, setValue] = useState('');

    const submit = () => {
        if (!value.trim()) return;
        onSubmit(value.trim());
        onClose();
    };

    return (
        <Modal opened={opened} onClose={onClose} title={title} centered>
            <Stack gap="sm">
                <Textarea
                    label={label}
                    placeholder={placeholder}
                    value={value}
                    autosize
                    minRows={3}
                    maxRows={8}
                    onChange={(event) => setValue(event.currentTarget.value)}
                    onKeyDown={(event) => {
                        if (event.key == 'Enter' && (event.ctrlKey || event.metaKey)) submit();
                    }}
                    data-autofocus
                />
                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button onClick={submit} disabled={!value.trim()}>
                        {confirmLabel}
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

/**
 * One field per level of the selected list item: 1.1.1 is three, and the item takes the numbers as entered. A field
 * is written the way the list writes it (12, L, XII) and steps with the arrows or the arrow keys.
 */
export const ListStartNumberDialog = ({
    opened,
    onClose,
    onSubmit,
    info,
}: BaseDialogProps & { onSubmit(numbers: number[]): void; info: ListStartInfo }) => {
    const [texts, setTexts] = useState<string[]>(() => info.numbers.map((value, level) => info.format(level, value)));

    const numbers = texts.map((text, level) => info.parse(level, text));
    const valid = numbers.every((value) => value !== undefined);
    const multilevel = texts.length > 1;
    const marker = valid ? info.preview(numbers as number[]) : undefined;

    const set = (level: number, text: string) =>
        setTexts((all) => all.map((old, index) => (index == level ? text : old)));
    const step = (level: number, by: 1 | -1) => {
        const next = (numbers[level] ?? 0) + by;

        if (next >= 1 && next <= info.limit(level)) set(level, info.format(level, next));
    };

    return (
        <Modal opened={opened} onClose={onClose} title="Start numbering value" size={340} centered>
            <Stack gap="sm">
                <SimpleGrid cols={multilevel ? 2 : 1} spacing="sm">
                    {texts.map((text, level) => (
                        <Input.Wrapper key={level} size="sm" label={multilevel ? `Level ${level + 1}` : 'Start at'}>
                            <div
                                style={{
                                    display: 'flex',
                                    alignItems: 'center',
                                    height: 30,
                                    overflow: 'hidden',
                                    border: '1px solid var(--mantine-color-default-border)',
                                    borderRadius: 'var(--mantine-radius-default)',
                                    background: 'var(--mantine-color-disabled)',
                                }}
                            >
                                <input
                                    readOnly
                                    value={text}
                                    aria-label={multilevel ? `Level ${level + 1}` : 'Start at'}
                                    data-autofocus={level == texts.length - 1 || undefined}
                                    onKeyDown={(event) => {
                                        if (event.key != 'ArrowUp' && event.key != 'ArrowDown') return;

                                        event.preventDefault();
                                        step(level, event.key == 'ArrowUp' ? 1 : -1);
                                    }}
                                    style={{
                                        flex: 1,
                                        minWidth: 0,
                                        height: '100%',
                                        padding: '0 14px',
                                        border: 0,
                                        outline: 0,
                                        cursor: 'default',
                                        caretColor: 'transparent',
                                        font: 'inherit',
                                        fontSize: 'var(--mantine-font-size-md)',
                                        background: 'var(--mantine-color-disabled)',
                                        color: 'var(--mantine-color-disabled-color)',
                                    }}
                                />
                                <div
                                    style={{
                                        display: 'flex',
                                        flexDirection: 'column',
                                        width: 24,
                                        height: '100%',
                                        background: 'var(--mantine-color-body)',
                                    }}
                                >
                                    <UnstyledButton
                                        className="kvmb-ae-step"
                                        aria-label="Next number"
                                        disabled={(numbers[level] ?? 0) >= info.limit(level)}
                                        onClick={() => step(level, 1)}
                                    >
                                        <IconChevronUp size={11} />
                                    </UnstyledButton>
                                    <UnstyledButton
                                        className="kvmb-ae-step"
                                        aria-label="Previous number"
                                        disabled={(numbers[level] ?? 0) <= 1}
                                        onClick={() => step(level, -1)}
                                    >
                                        <IconChevronDown size={11} />
                                    </UnstyledButton>
                                </div>
                            </div>
                        </Input.Wrapper>
                    ))}
                </SimpleGrid>
                <Input.Label size="sm">
                    {`Displayed : ${marker ?? (valid ? texts.join('.') : '—')}`}
                </Input.Label>
                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button
                        disabled={!valid}
                        onClick={() => {
                            onSubmit(numbers as number[]);
                            onClose();
                        }}
                        leftSection={<IconCheck size={16} />}
                    >
                        Apply
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

/** Where the contents page goes. */
export const TableOfContentsDialog = ({
    opened,
    onClose,
    onSubmit,
    pageCount,
    currentPage,
    initialTitle,
    initialStyle,
}: BaseDialogProps & {
    onSubmit(placement: TocPlacement): void;
    pageCount: number;
    currentPage: number;
    initialTitle: string;
    initialStyle?: TocStyleId;
}) => {
    const [title, setTitle] = useState(initialTitle);
    const [page, setPage] = useState<number | string>(currentPage);
    const [style, setStyle] = useState<TocStyleId>(initialStyle ?? DEFAULT_TOC_STYLE);

    const lastPage = Math.max(1, pageCount) + 1;

    const submit = () => {
        const target = Math.min(lastPage, Math.max(1, Math.round(Number(page) || 1)));

        onSubmit({ title: title.trim() || DEFAULT_TOC_TITLE, page: target, style });
        onClose();
    };

    return (
        <Modal opened={opened} onClose={onClose} title="Table of contents" centered size={860}>
            <div className="kvmb-ae-toc-dialog">
                <Stack gap="sm" className="kvmb-ae-toc-dialog-settings">
                    <NumberInput
                        label="Apply to page"
                        description={`1 to ${lastPage} — the contents take that page to themselves`}
                        min={1}
                        max={lastPage}
                        value={page}
                        onChange={setPage}
                        data-autofocus
                    />
                    <TextInput
                        label="Heading"
                        value={title}
                        onChange={(event) => setTitle(event.currentTarget.value)}
                        onKeyDown={(event) => event.key == 'Enter' && submit()}
                    />
                    <Text size="xs" c="dimmed">
                        The page shows the heading and a short note while you edit. The entries
                        and their page numbers are filled in when the document is exported to
                        PDF or Word.
                    </Text>
                </Stack>

                <div className="kvmb-ae-toc-dialog-styles">
                    <Text size="sm" fw={500} mb={6}>
                        Style
                    </Text>
                    <ScrollArea className="kvmb-ae-toc-dialog-gallery" type="auto" offsetScrollbars>
                        <SimpleGrid
                            cols={2}
                            spacing="xs"
                            role="radiogroup"
                            aria-label="Contents style"
                        >
                            {TOC_STYLES.map((option) => (
                                <button
                                    key={option.id}
                                    type="button"
                                    role="radio"
                                    aria-checked={style == option.id}
                                    aria-label={option.label}
                                    className="kvmb-ae-toc-choice"
                                    data-selected={style == option.id || undefined}
                                    onClick={() => setStyle(option.id)}
                                >
                                    <span className="kvmb-ae-toc-choice-name">{option.label}</span>
                                    <span className="kvmb-ae-toc-choice-note">
                                        {option.description}
                                    </span>
                                    <span className="kvmb-ae-toc-choice-frame" aria-hidden="true">
                                        <span
                                            className="kvmb-ae-toc-sample"
                                            dangerouslySetInnerHTML={{
                                                __html: buildTocSampleHtml(
                                                    option.id,
                                                    title.trim() || DEFAULT_TOC_TITLE
                                                ),
                                            }}
                                        />
                                    </span>
                                </button>
                            ))}
                        </SimpleGrid>
                    </ScrollArea>
                </div>
            </div>

            <Group justify="flex-end" mt="md">
                <Button variant="default" onClick={onClose}>
                    Cancel
                </Button>
                <Button leftSection={<IconCheck size={16} />} onClick={submit}>
                    Apply
                </Button>
            </Group>
        </Modal>
    );
};

interface FindReplaceHandlers {
    onFind(text: string, matchCase: boolean, wholeWord: boolean): void;
    onMove(forward: boolean): void;
    onReplace(replaceText: string, replaceAll: boolean): void;
    onClear(): void;
}

export const FindReplacePanel = ({
    handlers,
    matchCount,
    currentMatch,
    onClose,
}: {
    handlers: FindReplaceHandlers;
    matchCount: number;
    currentMatch: number;
    onClose(): void;
}) => {
    const [findText, setFindText] = useState('');
    const [replaceText, setReplaceText] = useState('');
    const [matchCase, setMatchCase] = useState(false);
    const [wholeWord, setWholeWord] = useState(false);

    const runFind = (text: string, nextMatchCase: boolean, nextWholeWord: boolean) => {
        setFindText(text);
        setMatchCase(nextMatchCase);
        setWholeWord(nextWholeWord);
        handlers.onFind(text, nextMatchCase, nextWholeWord);
    };

    const close = () => {
        handlers.onClear();
        onClose();
    };

    const hasMatches = !!findText && matchCount > 0;
    const canReplace = hasMatches && replaceText.length > 0;

    return (
        <aside className="kvmb-ae-find-replace" aria-label="Find and replace">
            <button
                type="button"
                className="kvmb-ae-panel-collapse-bar"
                aria-label="Close find and replace"
                title="Close find and replace"
                onClick={close}
            >
                <IconChevronRight size={9} />
            </button>

            <div className="kvmb-ae-find-replace-head">
                <div className="kvmb-ae-find-replace-title-row">
                    <Text className="kvmb-ae-find-replace-title">Find and replace</Text>
                    <Tooltip label="Close" withArrow openDelay={400}>
                        <ActionIcon
                            variant="subtle"
                            color="gray"
                            size="sm"
                            aria-label="Close find and replace"
                            onClick={close}
                        >
                            <IconX size={14} />
                        </ActionIcon>
                    </Tooltip>
                </div>
            </div>

            <ScrollArea className="kvmb-ae-find-replace-content" p={12}>
                <Stack gap="sm">
                    <TextInput
                        label="Find"
                        placeholder="Search text"
                        value={findText}
                        autoFocus
                        onChange={(event) => runFind(event.currentTarget.value, matchCase, wholeWord)}
                        size="sm"
                        rightSectionWidth={60}
                        rightSectionPointerEvents="all"
                        rightSection={
                            <Group gap={2} wrap="nowrap">
                                <ActionIcon
                                    variant="subtle"
                                    color="gray"
                                    size="xs"
                                    aria-label="Previous match"
                                    onClick={() => handlers.onMove(false)}
                                >
                                    <IconChevronLeft size={14} />
                                </ActionIcon>
                                <ActionIcon
                                    variant="subtle"
                                    color="gray"
                                    size="xs"
                                    aria-label="Next match"
                                    onClick={() => handlers.onMove(true)}
                                >
                                    <IconChevronRight size={14} />
                                </ActionIcon>
                            </Group>
                        }
                    />
                    <Text size="xs" c="dimmed">
                        {findText
                            ? matchCount > 0
                                ? `${currentMatch} of ${matchCount} matches`
                                : 'No matches'
                            : ' '}
                    </Text>
                    <TextInput
                        label="Replace with"
                        placeholder="Replacement text"
                        value={replaceText}
                        disabled={!hasMatches}
                        onChange={(event) => setReplaceText(event.currentTarget.value)}
                        size="sm"
                    />
                    <Group gap="sm">
                        <Checkbox
                            size="xs"
                            label="Match case"
                            checked={matchCase}
                            onChange={(event) =>
                                runFind(findText, event.currentTarget.checked, wholeWord)
                            }
                        />
                        <Checkbox
                            size="xs"
                            label="Whole word"
                            checked={wholeWord}
                            onChange={(event) =>
                                runFind(findText, matchCase, event.currentTarget.checked)
                            }
                        />
                    </Group>
                    <Group gap="xs" grow>
                        <Button
                            size="xs"
                            variant="light"
                            disabled={!canReplace}
                            onClick={() => handlers.onReplace(replaceText, false)}
                        >
                            Replace
                        </Button>
                        <Button
                            size="xs"
                            disabled={!canReplace}
                            onClick={() => handlers.onReplace(replaceText, true)}
                        >
                            Replace all
                        </Button>
                    </Group>
                </Stack>
            </ScrollArea>
        </aside>
    );
};

export const HtmlSourceDialog = ({
    opened,
    onClose,
    html,
    onApply,
}: BaseDialogProps & { html: string; onApply(html: string): void }) => {
    const [value, setValue] = useState(html);

    return (
        <Modal opened={opened} onClose={onClose} title="HTML source" centered size="xl">
            <Stack gap="sm">
                <Textarea
                    value={value}
                    onChange={(event) => setValue(event.currentTarget.value)}
                    autosize
                    minRows={16}
                    maxRows={24}
                    styles={{ input: { fontFamily: 'monospace', fontSize: 12 } }}
                />
                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button
                        onClick={() => {
                            onApply(value);
                            onClose();
                        }}
                    >
                        Apply to editor
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

const SHORTCUTS: { keys: string; action: string }[] = [
    { keys: 'Ctrl + B', action: 'Bold' },
    { keys: 'Ctrl + I', action: 'Italic' },
    { keys: 'Ctrl + U', action: 'Underline' },
    { keys: 'Ctrl + Z', action: 'Undo' },
    { keys: 'Ctrl + Y', action: 'Redo' },
    { keys: 'Ctrl + Space', action: 'Clear formatting' },
    { keys: 'Ctrl + Shift + >', action: 'Increase font size' },
    { keys: 'Ctrl + Shift + <', action: 'Decrease font size' },
    { keys: 'Ctrl + Enter', action: 'Page break (opens the link when the cursor is on one)' },
    { keys: 'Ctrl + .', action: 'Bulleted list' },
    { keys: 'Ctrl + /', action: 'Numbered list' },
    { keys: 'Tab', action: 'Indent list item / next table cell' },
    { keys: 'Shift + Tab', action: 'Outdent list item / previous table cell' },
    { keys: 'Alt + Backspace', action: 'Undo' },
    { keys: 'Ctrl + Shift + Z', action: 'Redo' },
    { keys: 'Ctrl + Shift + P', action: 'Page setup' },
    { keys: 'Alt + Shift + →', action: 'Indent list item' },
    { keys: 'Alt + Shift + ←', action: 'Outdent list item' },
    ...WORD_SHORTCUTS.map(({ keys, label }) => ({ keys, action: label })),
    ...DIALOG_SHORTCUTS.map(({ keys, label }) => ({ keys, action: label })),
];

export const ShortcutsDialog = ({ opened, onClose }: BaseDialogProps) => {
    const [search, setSearch] = useState('');
    const term = search.trim().toLowerCase();
    const shown = term
        ? SHORTCUTS.filter(({ keys, action }) => `${action} ${keys}`.toLowerCase().includes(term))
        : SHORTCUTS;

    const close = () => {
        setSearch('');
        onClose();
    };

    return (
        <Modal opened={opened} onClose={close} title="Keyboard shortcuts" centered>
            <TextInput
                size="xs"
                mb="xs"
                placeholder="Search shortcuts..."
                aria-label="Search shortcuts"
                data-autofocus
                leftSection={<IconSearch size={14} />}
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
            <ScrollArea.Autosize mah={420} offsetScrollbars>
                {shown.length == 0 ? (
                    <Text size="xs" c="dimmed" ta="center" py="md">
                        No matching shortcuts
                    </Text>
                ) : (
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr auto', gap: '6px 12px', alignItems: 'center' }}>
                        {shown.map((shortcut) => (
                            <Fragment key={shortcut.keys}>
                                <Text size="xs">{shortcut.action}</Text>
                                <Code style={{ justifySelf: 'end' }}>{shortcut.keys}</Code>
                            </Fragment>
                        ))}
                    </div>
                )}
            </ScrollArea.Autosize>
        </Modal>
    );
};

/** Long side of the page setup preview, in px; the column is sized so a landscape page fits too. */
const SETUP_PREVIEW_SIDE = 300;

const PageSetupPreview = ({ setup }: { setup: PageSetup }) => {
    const size = getPageSizeDef(setup);
    const landscape = setup.orientation == 'landscape';
    const width = landscape ? size.height : size.width;
    const height = landscape ? size.width : size.height;
    const scale = SETUP_PREVIEW_SIDE / Math.max(width, height);
    const percent = (value: number, total: number) => `${(value / total) * 100}%`;

    return (
        <div
            className="kvmb-ae-setup-preview"
            style={{ width: width * scale, height: height * scale }}
        >
            <div
                className="kvmb-ae-setup-preview-text"
                style={{
                    top: percent(setup.margins.top, height),
                    bottom: percent(setup.margins.bottom, height),
                    left: percent(setup.margins.left, width),
                    right: percent(setup.margins.right, width),
                }}
            />
        </div>
    );
};

// Works in user's unit; returns twips so downstream doesn't depend on display unit.
export const PageSetupDialog = ({
    opened,
    onClose,
    setup,
    unit,
    onSubmit,
}: BaseDialogProps & {
    setup: PageSetup;
    unit: MeasurementUnit;
    onSubmit(next: PageSetup): void;
}) => {
    const [draft, setDraft] = useState<PageSetup>(() => ({
        ...setup,
        margins: { ...setup.margins },
    }));

    const toDisplay = (value: Twips) =>
        Number((unit == 'cm' ? twipsToCm(value) : twipsToInch(value)).toFixed(2));
    const toTwips = (value: number) => (unit == 'cm' ? cmToTwips(value) : inchToTwips(value));

    const size = getPageSizeDef(draft);
    const landscape = draft.orientation == 'landscape';
    const pageWidth = landscape ? size.height : size.width;
    const pageHeight = landscape ? size.width : size.height;

    const sizeFits =
        pageWidth >= MIN_PAGE_TWIPS &&
        pageWidth <= MAX_PAGE_TWIPS &&
        pageHeight >= MIN_PAGE_TWIPS &&
        pageHeight <= MAX_PAGE_TWIPS;
    const marginsFit =
        draft.margins.left + draft.margins.right < pageWidth - 720 &&
        draft.margins.top + draft.margins.bottom < pageHeight - 720;
    const distances = runningDistances(draft);
    const distancesFit = distances.header <= pageHeight / 2 && distances.footer <= pageHeight / 2;
    const valid = sizeFits && marginsFit && distancesFit;

    const marginField = (edge: keyof PageSetup['margins'], label: string) => (
        <NumberInput
            label={label}
            size="xs"
            min={0}
            step={unit == 'cm' ? 0.5 : 0.25}
            decimalScale={2}
            suffix={` ${unit}`}
            value={toDisplay(draft.margins[edge])}
            onChange={(value) =>
                setDraft((prev) => ({
                    ...prev,
                    margins: { ...prev.margins, [edge]: toTwips(Number(value) || 0) },
                }))
            }
        />
    );

    const distanceField = (slot: 'header' | 'footer', label: string) => (
        <NumberInput
            label={label}
            size="xs"
            min={0}
            step={unit == 'cm' ? 0.25 : 0.1}
            decimalScale={2}
            suffix={` ${unit}`}
            value={toDisplay(distances[slot])}
            onChange={(value) =>
                setDraft((prev) => ({
                    ...prev,
                    [slot == 'header' ? 'headerDistance' : 'footerDistance']: toTwips(
                        Number(value) || 0
                    ),
                }))
            }
        />
    );

    const submit = () => {
        if (!valid) return;
        confirmOrientationChange(setup.orientation, draft.orientation, () => {
            onSubmit({ ...draft, margins: { ...draft.margins } });
            onClose();
        });
    };

    return (
        <Modal opened={opened} onClose={onClose} title="Page setup" centered size={780}>
            <Stack gap="md">
                {/* Fields on the left, the preview filling a full-height column of its own, as Word lays it out. */}
                <Group align="stretch" wrap="nowrap" gap="lg">
                    <Stack gap="md" style={{ flex: 1, minWidth: 0 }}>
                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Margins
                            </Text>
                            <SimpleGrid cols={2} spacing="xs">
                                {marginField('top', 'Top')}
                                {marginField('bottom', 'Bottom')}
                                {marginField('left', 'Left')}
                                {marginField('right', 'Right')}
                            </SimpleGrid>
                            <Group gap={6} mt={8}>
                                {(Object.keys(MARGIN_PRESETS) as (keyof typeof MARGIN_PRESETS)[]).map(
                                    (preset) => (
                                        <Button
                                            key={preset}
                                            size="compact-xs"
                                            variant={
                                                findMarginPreset(draft.margins) == preset
                                                    ? 'light'
                                                    : 'default'
                                            }
                                            onClick={() =>
                                                setDraft((prev) => ({
                                                    ...prev,
                                                    margins: { ...MARGIN_PRESETS[preset] },
                                                }))
                                            }
                                        >
                                            {MARGIN_PRESET_LABELS[preset]}
                                        </Button>
                                    )
                                )}
                            </Group>
                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Header and footer — distance from the page edge
                            </Text>
                            <SimpleGrid cols={2} spacing="xs">
                                {distanceField('header', 'Header from top')}
                                {distanceField('footer', 'Footer from bottom')}
                            </SimpleGrid>
                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Paper
                            </Text>
                            <Select
                                size="xs"
                                allowDeselect={false}
                                comboboxProps={{ withinPortal: true }}
                                data={[
                                    ...PAGE_SIZES.map((entry) => ({
                                        value: entry.id,
                                        label: `${entry.label} — ${describePageSize(entry, 'portrait', unit)}`,
                                    })),
                                    { value: 'custom', label: 'Custom size' },
                                ]}
                                maxDropdownHeight={420}
                                leftSection={
                                    <PageSizePictogram
                                        width={size.width}
                                        height={size.height}
                                        largest={LONGEST_PAPER_SIDE}
                                    />
                                }
                                leftSectionWidth={44}
                                renderOption={({ option }) => {
                                    const entry = PAGE_SIZES.find((candidate) => candidate.id == option.value);

                                    return (
                                        <Group gap="sm" wrap="nowrap">
                                            {entry ? (
                                                <PageSizePictogram
                                                    width={entry.width}
                                                    height={entry.height}
                                                    largest={LONGEST_PAPER_SIDE}
                                                />
                                            ) : (
                                                <PagePictogram kind="custom" />
                                            )}
                                            <div>
                                                <Text size="xs">{entry ? entry.label : 'Custom size'}</Text>
                                                {entry && (
                                                    <Text size="10px" c="dimmed">
                                                        {describePageSize(entry, 'portrait', unit)}
                                                    </Text>
                                                )}
                                            </div>
                                        </Group>
                                    );
                                }}
                                value={draft.sizeId}
                                onChange={(value) =>
                                    value &&
                                    setDraft((prev) => {
                                        const current = getPageSizeDef(prev);
                                        return {
                                            ...prev,
                                            sizeId: value as PageSetup['sizeId'],
                                            customWidth: prev.customWidth ?? current.width,
                                            customHeight: prev.customHeight ?? current.height,
                                        };
                                    })
                                }
                            />

                            {draft.sizeId == 'custom' && (
                                <SimpleGrid cols={2} spacing="xs" mt="xs">
                                    <NumberInput
                                        label="Width"
                                        size="xs"
                                        min={toDisplay(MIN_PAGE_TWIPS)}
                                        max={toDisplay(MAX_PAGE_TWIPS)}
                                        step={unit == 'cm' ? 0.5 : 0.25}
                                        decimalScale={2}
                                        suffix={` ${unit}`}
                                        value={toDisplay(size.width)}
                                        onChange={(value) =>
                                            setDraft((prev) => ({
                                                ...prev,
                                                customWidth: toTwips(Number(value) || 0),
                                            }))
                                        }
                                    />
                                    <NumberInput
                                        label="Height"
                                        size="xs"
                                        min={toDisplay(MIN_PAGE_TWIPS)}
                                        max={toDisplay(MAX_PAGE_TWIPS)}
                                        step={unit == 'cm' ? 0.5 : 0.25}
                                        decimalScale={2}
                                        suffix={` ${unit}`}
                                        value={toDisplay(size.height)}
                                        onChange={(value) =>
                                            setDraft((prev) => ({
                                                ...prev,
                                                customHeight: toTwips(Number(value) || 0),
                                            }))
                                        }
                                    />
                                </SimpleGrid>
                            )}

                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Orientation
                            </Text>
                            <Radio.Group
                                value={draft.orientation}
                                onChange={(value) =>
                                    setDraft((prev) => ({
                                        ...prev,
                                        orientation: value as PageSetup['orientation'],
                                    }))
                                }
                            >
                                <Group gap="sm" grow>
                                    {(['portrait', 'landscape'] as const).map((kind) => (
                                        <Radio.Card
                                            key={kind}
                                            value={kind}
                                            radius="md"
                                            className="kvmb-ae-choice-card"
                                        >
                                            <Group gap="sm" wrap="nowrap">
                                                <PagePictogram kind={kind} />
                                                <Text size="xs" fw={500}>
                                                    {kind == 'portrait' ? 'Portrait' : 'Landscape'}
                                                </Text>
                                            </Group>
                                        </Radio.Card>
                                    ))}
                                </Group>
                            </Radio.Group>
                        </div>
                    </Stack>

                    <div className="kvmb-ae-setup-preview-col">
                        <Text size="xs" fw={700} ta="center">
                            Preview
                        </Text>
                        <div className="kvmb-ae-setup-preview-stage">
                            <PageSetupPreview setup={draft} />
                            <Text size="xs" c="dimmed" ta="center" mt={10}>
                                {size.label} · {describePageSize(size, draft.orientation, unit)}
                            </Text>
                        </div>
                    </div>
                </Group>

                {!valid && (
                    <Alert color="orange" icon={<IconAlertTriangle size={16} />} p="xs">
                        <Text size="xs">
                            {!sizeFits
                                ? 'Each side of the page must be between 1 and 22 inches.'
                                : !marginsFit
                                  ? 'The margins leave no room for content. Reduce them and try again.'
                                  : 'The header or footer is set further from the edge than half the page.'}
                        </Text>
                    </Alert>
                )}

                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button leftSection={<IconCheck size={16} />} onClick={submit} disabled={!valid}>
                        Apply
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};

/** Height the sheet previews in the Design dialogs are drawn at, in pixels. */
const DESIGN_PREVIEW_HEIGHT = 190;

/**
 * The page at a smaller scale, drawn from the same metrics and helpers the canvas uses, so there is
 * no second set of rules to keep in step.
 */
const DesignPreview = ({
    metrics,
    design,
    watermark,
    height = DESIGN_PREVIEW_HEIGHT,
    fluid = false,
}: {
    metrics: PageMetrics;
    design: PageDesign;
    watermark?: WatermarkSetting | null;
    height?: number;
    fluid?: boolean;
}) => {
    const scale = height / metrics.pageHeightPx;
    const { border } = design;
    const watermarkShown =
        watermark === undefined ? design.watermarks.rules.find(hasWatermark) ?? null : watermark;
    const edges = pageBorderEdges(border);
    const inset = pageBorderInset(border, metrics);
    const line = `${Math.max(1, ptToPx(border.width) * scale)}px ${border.style} ${border.color}`;

    return (
        <div
            className="kvmb-ae-design-preview"
            style={
                fluid
                    ? {
                          width: '100%',
                          height: 'auto',
                          aspectRatio: `${metrics.pageWidthPx} / ${metrics.pageHeightPx}`,
                          background: design.background || '#ffffff',
                      }
                    : {
                          width: metrics.pageWidthPx * scale,
                          height,
                          background: design.background || '#ffffff',
                      }
            }
        >
            <SheetWatermark watermark={watermarkShown} metrics={metrics} scale={scale} />

            {hasPageBorder(border) && (
                <div
                    className="kvmb-ae-page-border"
                    style={{
                        top: inset.top * scale,
                        right: inset.right * scale,
                        bottom: inset.bottom * scale,
                        left: inset.left * scale,
                        borderTop: edges.top ? line : undefined,
                        borderRight: edges.right ? line : undefined,
                        borderBottom: edges.bottom ? line : undefined,
                        borderLeft: edges.left ? line : undefined,
                        boxShadow:
                            border.setting == 'shadow' ? `3px 3px 0 ${border.color}` : undefined,
                    }}
                />
            )}

            <div
                className="kvmb-ae-design-preview-text"
                style={{
                    top: metrics.marginTopPx * scale,
                    right: metrics.marginRightPx * scale,
                    bottom: metrics.marginBottomPx * scale,
                    left: metrics.marginLeftPx * scale,
                }}
            />
        </div>
    );
};

/** Word's Auto, plus the point sizes its size list offers. */
const WATERMARK_SIZES = [0, 36, 44, 54, 72, 88, 96, 120, 144];

/** Length of data URI past which a picture is worth a word of warning. */
const LARGE_PICTURE_CHARS = 2_000_000;
/** And the weight of the whole set past which the template itself gets slow. */
const LARGE_SET_CHARS = 8_000_000;

/** Reads a picked picture as a data URI, so it travels with the template. */
const readAsDataUri = (file: File): Promise<string> =>
    new Promise((resolve, reject) => {
        const reader = new FileReader();

        reader.onload = () => resolve(typeof reader.result == 'string' ? reader.result : '');
        reader.onerror = () => reject(new Error('The picture could not be read.'));
        reader.readAsDataURL(file);
    });

const WATERMARK_THUMB_HEIGHT = 42;
const DEFAULT_WATERMARK_TEXT = 'CONFIDENTIAL';

/** A sheet-shaped chip showing the watermark the rule prints. */
const WatermarkThumbnail = ({ rule, metrics }: { rule: WatermarkRule; metrics: PageMetrics }) => (
    <div className="kvmb-ae-bg-thumb kvmb-ae-watermark-thumb" aria-hidden="true">
        <SheetWatermark
            watermark={rule}
            metrics={metrics}
            scale={WATERMARK_THUMB_HEIGHT / metrics.pageHeightPx}
        />
    </div>
);

const WATERMARK_FIT_OPTIONS: { key: WatermarkFit; label: string; hint: string }[] = [
    { key: 'center', label: 'Center', hint: 'Centred at its scale, the way Word places a picture watermark' },
    { key: 'fill', label: 'Fill', hint: 'Covers the page, cropping whatever overflows' },
    { key: 'fit', label: 'Fit', hint: 'Shows the whole picture, paper left on two sides' },
    { key: 'stretch', label: 'Stretch', hint: 'Bends the picture to the page' },
    { key: 'tile', label: 'Tile', hint: 'Repeats the picture across the page' },
];

const watermarkSummary = (rule: WatermarkRule): string => {
    if (rule.kind == 'image') {
        if (!rule.imageUrl) return 'No picture yet';

        return [
            'Picture',
            WATERMARK_FIT_OPTIONS.find((fit) => fit.key == rule.fit)?.label,
            rule.transparency > 0 ? `${rule.transparency}% transparent` : '',
            rule.washout ? 'Washout' : '',
        ]
            .filter(Boolean)
            .join(' · ');
    }

    const text = rule.text.trim();

    return text ? `“${text}” · ${rule.layout == 'diagonal' ? 'Diagonal' : 'Horizontal'}` : 'No text yet';
};

/** One watermark's picture or text, its look, and its pages: two cells of the dialog grid. */
const WatermarkRuleEditor = ({
    rule,
    pageCount,
    currentPage,
    onChange,
    onTargetError,
    onBusyChange,
}: {
    rule: WatermarkRule;
    pageCount: number;
    currentPage: number;
    onChange(patch: Partial<WatermarkRule>): void;
    onTargetError(message: string): void;
    onBusyChange(busy: boolean): void;
}) => {
    const [imageError, setImageError] = useState('');
    const dropdownZIndex = 10010;

    const pickImage = async (file: File | null) => {
        setImageError('');
        if (!file) return onChange({ imageUrl: '' });

        onBusyChange(true);
        try {
            onChange({ imageUrl: await readAsDataUri(await compressImage(file, MAX_PAGE_PICTURE_EDGE)) });
        } catch (error) {
            setImageError(error instanceof Error ? error.message : 'The picture could not be read.');
        } finally {
            onBusyChange(false);
        }
    };

    return (
        <>
            <Stack gap={12}>
                <Radio.Group
                    value={rule.kind}
                    onChange={(value) => {
                        const kind = value as WatermarkRule['kind'];

                        onChange({
                            kind,
                            ...(kind == 'text' && !rule.text.trim() ? { text: DEFAULT_WATERMARK_TEXT } : {}),
                        });
                    }}
                >
                    <Stack gap={6}>
                        <Radio size="xs" value="image" label="Picture watermark" />
                        <Radio size="xs" value="text" label="Text watermark" />
                    </Stack>
                </Radio.Group>

                {rule.kind == 'image' && (
                    <Stack gap={12}>
                        <FileInput
                            size="sm"
                            label="Picture"
                            placeholder={rule.imageUrl ? 'Choose another image' : 'Choose an image'}
                            accept="image/*"
                            leftSection={<IconPhoto size={14} />}
                            onChange={(file) => void pickImage(file)}
                        />
                        <TextInput
                            size="sm"
                            label="…or a picture URL"
                            placeholder={
                                rule.imageUrl.startsWith('data:')
                                    ? 'Using the picture chosen above'
                                    : 'https://example.com/logo.png'
                            }
                            value={rule.imageUrl.startsWith('data:') ? '' : rule.imageUrl}
                            onChange={(event) => onChange({ imageUrl: event.currentTarget.value })}
                        />
                        <Group grow align="flex-end">
                            {(rule.fit == 'center' || rule.fit == 'tile') && (
                                <Select
                                    size="sm"
                                    label={rule.fit == 'tile' ? 'Tile size' : 'Scale'}
                                    allowDeselect={false}
                                    comboboxProps={{ withinPortal: true, zIndex: dropdownZIndex }}
                                    data={[
                                        { value: '0', label: 'Auto' },
                                        ...[10, 25, 50, 75, 100, 125, 150].map((percent) => ({
                                            value: String(percent),
                                            label: `${percent}%`,
                                        })),
                                    ]}
                                    value={String(rule.imageScale)}
                                    onChange={(value) => onChange({ imageScale: Number(value) || 0 })}
                                />
                            )}
                            <Checkbox
                                size="xs"
                                label="Washout"
                                checked={rule.washout}
                                onChange={(event) => onChange({ washout: event.currentTarget.checked })}
                            />
                        </Group>
                        {imageError && (
                            <Alert color="red" icon={<IconAlertTriangle size={16} />} p="xs">
                                <Text size="xs">{imageError}</Text>
                            </Alert>
                        )}
                        {rule.imageUrl.length > LARGE_PICTURE_CHARS && (
                            <Alert color="orange" icon={<IconAlertTriangle size={16} />} p="xs">
                                <Text size="xs">
                                    This picture is large, and it is stored inside the template. A
                                    smaller one will keep the template quick to open and save.
                                </Text>
                            </Alert>
                        )}
                    </Stack>
                )}

                {rule.kind == 'text' && (
                    <Stack gap={12}>
                        <Select
                            size="sm"
                            label="Text"
                            searchable
                            allowDeselect={false}
                            comboboxProps={{ withinPortal: true, zIndex: dropdownZIndex }}
                            data={[
                                ...new Set([
                                    ...WATERMARK_PRESETS.map((preset) => preset.text),
                                    ...(rule.text.trim() ? [rule.text] : []),
                                ]),
                            ]}
                            value={rule.text}
                            onChange={(value) => value && onChange({ text: value })}
                        />
                        <TextInput
                            size="sm"
                            label="…or type your own"
                            placeholder="Watermark text"
                            maxLength={1000}
                            value={rule.text}
                            onChange={(event) => onChange({ text: event.currentTarget.value })}
                        />
                        <Group grow>
                            <Select
                                size="sm"
                                label="Font"
                                searchable
                                allowDeselect={false}
                                comboboxProps={{ withinPortal: true, zIndex: dropdownZIndex }}
                                data={FONTS.map((font) => ({ value: font.family, label: font.name }))}
                                value={rule.fontFamily}
                                onChange={(value) => value && onChange({ fontFamily: value })}
                            />
                            <Select
                                size="sm"
                                label="Size"
                                allowDeselect={false}
                                comboboxProps={{ withinPortal: true, zIndex: dropdownZIndex }}
                                data={WATERMARK_SIZES.map((size) => ({
                                    value: String(size),
                                    label: size ? `${size} pt` : 'Auto',
                                }))}
                                value={String(rule.fontSize)}
                                onChange={(value) => onChange({ fontSize: Number(value) || 0 })}
                            />
                        </Group>
                        <Checkbox
                            size="xs"
                            label="Semitransparent"
                            checked={rule.semitransparent}
                            onChange={(event) =>
                                onChange({ semitransparent: event.currentTarget.checked })
                            }
                        />
                        <Radio.Group
                            label="Layout"
                            value={rule.layout}
                            onChange={(value) => onChange({ layout: value as WatermarkRule['layout'] })}
                        >
                            <Group gap="md" mt={6}>
                                <Radio size="xs" value="diagonal" label="Diagonal" />
                                <Radio size="xs" value="horizontal" label="Horizontal" />
                            </Group>
                        </Radio.Group>
                    </Stack>
                )}
            </Stack>

            <Stack gap={12}>
                {rule.kind == 'image' && (
                    <>
                        <div>
                            <Text size="sm" fw={500} mb={6}>
                                Position
                            </Text>
                            <Group gap={6}>
                                {WATERMARK_FIT_OPTIONS.map((fit) => (
                                    <Button
                                        key={fit.key}
                                        size="compact-sm"
                                        title={fit.hint}
                                        variant={rule.fit == fit.key ? 'light' : 'default'}
                                        onClick={() => onChange({ fit: fit.key })}
                                    >
                                        {fit.label}
                                    </Button>
                                ))}
                            </Group>
                        </div>
                        <div style={{ paddingBottom: 18 }}>
                            <Text size="sm" fw={500} mb={6}>
                                Transparency
                            </Text>
                            <Slider
                                size="sm"
                                min={0}
                                max={100}
                                step={5}
                                label={(value) => `${value}%`}
                                marks={[
                                    { value: 0, label: 'None' },
                                    { value: 50, label: '50%' },
                                    { value: 100, label: 'Full' },
                                ]}
                                value={rule.transparency}
                                onChange={(value) => onChange({ transparency: value })}
                            />
                        </div>
                    </>
                )}
                {rule.kind == 'text' && (
                    <div>
                        <Text size="sm" fw={500} mb={6}>
                            Color
                        </Text>
                        <ColorPickerPanel
                            colors={COLOR_PALETTES.text.colors}
                            clearLabel={COLOR_PALETTES.text.clearLabel}
                            value={rule.color}
                            onChange={(color) => onChange({ color: color || EMPTY_WATERMARK.color })}
                            width={250}
                            autoFocusHex={false}
                        />
                    </div>
                )}
                <PageTargetFields
                    spans={rule.spans}
                    pageCount={pageCount}
                    currentPage={currentPage}
                    noun="watermark"
                    onChange={(spans) => onChange({ spans })}
                    onTargetError={onTargetError}
                />
            </Stack>
        </>
    );
};

/**
 * Word's Design ▸ Watermark, with as many watermarks as the document needs: each a picture or
 * text on its own pages, the one lower in the list printing where two share a page.
 */
export const WatermarkDialog = ({
    opened,
    onClose,
    design,
    metrics,
    pageCount,
    currentPage,
    onSubmit,
}: BaseDialogProps & {
    design: PageDesign;
    metrics: PageMetrics;
    pageCount: number;
    currentPage: number;
    onSubmit(watermarks: WatermarkSet): void;
}) => {
    const draft = useRuleDraft<WatermarkRule>(() => {
        const existing = cloneWatermarks(design.watermarks).rules;

        return existing.length ? existing : [createWatermarkRule()];
    });
    const [targetError, setTargetError] = useState('');
    const [pendingAction, setPendingAction] = useState<'apply' | 'removeAll' | null>(null);
    const [isPickingImage, setIsPickingImage] = useState(false);
    const busy = pendingAction !== null;

    const { rules, selected, selectedId } = draft;
    const total = Math.max(1, pageCount);

    const select = (id: string) => {
        setTargetError('');
        draft.select(id);
    };

    const addRule = () => {
        setTargetError('');
        draft.add(createWatermarkRule({ spans: [{ from: currentPage, to: currentPage }] }));
    };

    const removeRule = (id: string) => {
        setTargetError('');
        draft.remove(id);
    };

    const weight = rules.reduce(
        (sum, rule) => sum + (rule.kind == 'image' ? rule.imageUrl.length : 0),
        0
    );
    const blank = rules.some((rule) => !hasWatermark(rule));
    const valid = !targetError && !blank;
    const overtaken = overtakenPages(rules, selected, hasWatermark, pageCount);
    const previewPage = selected ? firstCoveredPage(selected, pageCount) : null;

    return (
        <Modal
            opened={opened}
            onClose={() => !busy && onClose()}
            closeOnClickOutside={!busy}
            closeOnEscape={!busy}
            closeButtonProps={{ disabled: busy, 'aria-disabled': busy || undefined }}
            title="Watermark"
            zIndex={9998}
            styles={{
                overlay: {
                    top: 'var(--kvmb-topbar-height, 64px)',
                    height: 'calc(100vh - var(--kvmb-topbar-height, 64px))',
                },
                inner: {
                    top: 0,
                    display: 'flex',
                    alignItems: 'flex-start',
                    justifyContent: 'center',
                    paddingTop: 'calc(var(--kvmb-topbar-height, 64px) + 16px)',
                    paddingBottom: 16,
                    paddingLeft: 16,
                    paddingRight: 16,
                },
                content: {
                    display: 'flex',
                    flexDirection: 'column',
                    width: 1280,
                    flex: '0 0 1280px',
                    maxWidth: 'calc(100vw - 48px)',
                    height: 'calc(100vh - var(--kvmb-topbar-height, 64px) - 32px)',
                    maxHeight: 'calc(100vh - var(--kvmb-topbar-height, 64px) - 32px)',
                },
                header: { flexShrink: 0 },
                body: {
                    flex: 1,
                    minHeight: 0,
                    overflowX: 'hidden',
                    overflowY: 'auto',
                    display: 'flex',
                    flexDirection: 'column',
                    padding: 0,
                },
            }}
        >
            <div
                style={{ flex: 1, minHeight: 0, overflowX: 'hidden', overflowY: 'auto', padding: '18px' }}
            >
                <Group justify="space-between" mb="sm">
                    <Text size="xs" c="dimmed">
                        Where watermarks share a page, the one lower in the list prints.
                    </Text>
                    <Text size="xs" c="dimmed">
                        Page {Math.min(currentPage, total)} of {total}
                    </Text>
                </Group>

                <div className="kvmb-ae-watermark-grid">
                    <Stack gap={6}>
                        <Text size="xs" fw={700}>
                            Watermarks
                        </Text>

                        <ScrollArea.Autosize mah={360} type="auto">
                            <RuleList
                                rules={rules}
                                selectedId={selectedId}
                                pageCount={pageCount}
                                label="Watermarks"
                                noun="watermark"
                                thumbnail={(rule) => <WatermarkThumbnail rule={rule} metrics={metrics} />}
                                summary={watermarkSummary}
                                onSelect={select}
                                onMove={draft.move}
                                onRemove={removeRule}
                            />
                        </ScrollArea.Autosize>

                        <Button
                            size="compact-xs"
                            variant="light"
                            leftSection={<IconPlus size={14} />}
                            onClick={addRule}
                        >
                            Add watermark
                        </Button>

                        {blank && (
                            <Text size="xs" c="orange">
                                Every watermark needs text or a picture before it can be applied.
                            </Text>
                        )}

                        {overtaken && (
                            <Text size="xs" c="dimmed">
                                {overtaken} {overtaken.startsWith('Page ') ? 'is' : 'are'} printed with a
                                watermark further down the list.
                            </Text>
                        )}

                        {weight > LARGE_SET_CHARS && (
                            <Alert color="orange" icon={<IconAlertTriangle size={16} />} p="xs">
                                <Text size="xs">
                                    These pictures add about {Math.round(weight / 1_000_000)} MB to
                                    the template. Fewer or smaller pictures will keep it quick to
                                    open and save.
                                </Text>
                            </Alert>
                        )}
                    </Stack>

                    {selected ? (
                        <WatermarkRuleEditor
                            key={selected.id}
                            rule={selected}
                            pageCount={pageCount}
                            currentPage={currentPage}
                            onChange={draft.patchSelected}
                            onTargetError={setTargetError}
                            onBusyChange={setIsPickingImage}
                        />
                    ) : (
                        <>
                            <Text size="xs" c="dimmed">
                                No watermarks. Add one to print text or a picture on a page, a
                                range of pages, or the whole document.
                            </Text>
                            <div />
                        </>
                    )}

                    <Stack gap={6} align="center">
                        <Text size="xs" fw={700} style={{ alignSelf: 'flex-start' }}>
                            {selected ? `Preview — page ${previewPage ?? '—'}` : 'Preview'}
                        </Text>
                        <div style={{ width: '100%', maxWidth: 260 }}>
                            <DesignPreview
                                metrics={metrics}
                                design={design}
                                watermark={selected}
                                height={(260 * metrics.pageHeightPx) / metrics.pageWidthPx}
                                fluid
                            />
                        </div>
                        <Text size="xs" c="dimmed" ta="center">
                            The watermark sits behind the text on every page it applies to, margins
                            included.
                        </Text>
                    </Stack>
                </div>
            </div>

            <Group
                justify="flex-end"
                p="md"
                style={{ flexShrink: 0, borderTop: '1px solid var(--mantine-color-gray-3)' }}
            >
                <Button variant="default" onClick={onClose} disabled={busy}>
                    Cancel
                </Button>
                <LoadingButton
                    variant="light"
                    color="red"
                    loading={pendingAction == 'removeAll'}
                    loadingText="Removing…"
                    disabled={!rules.length || busy}
                    onClick={() =>
                        confirmRemoval(REMOVALS.allWatermarks, async () => {
                            if (busy) return;
                            setPendingAction('removeAll');
                            try {
                                await withMinDuration(() => onSubmit({ rules: [] }));
                                onClose();
                            } finally {
                                setPendingAction(null);
                            }
                        })
                    }
                >
                    Remove all
                </LoadingButton>
                <LoadingButton
                    loading={pendingAction == 'apply'}
                    loadingText="Applying…"
                    disabled={!valid || busy || isPickingImage}
                    title={blank ? 'Every watermark needs text or a picture.' : undefined}
                    onClick={async () => {
                        if (busy || !valid || isPickingImage) return;
                        setPendingAction('apply');
                        try {
                            await withMinDuration(() => onSubmit({ rules }));
                            onClose();
                        } finally {
                            setPendingAction(null);
                        }
                    }}
                    leftSection={<IconCheck size={16} />}
                >
                    Apply
                </LoadingButton>
            </Group>
        </Modal>
    );
};

const BORDER_SETTINGS: { key: PageBorderSetting; label: string; hint: string }[] = [
    { key: 'none', label: 'None', hint: 'No page border' },
    { key: 'box', label: 'Box', hint: 'A line on all four sides' },
    { key: 'shadow', label: 'Shadow', hint: 'A box with a drop shadow' },
    { key: 'custom', label: 'Custom', hint: 'Choose the sides yourself' },
];

const EDGE_LABELS: { key: keyof PageBorderEdges; label: string }[] = [
    { key: 'top', label: 'Top' },
    { key: 'bottom', label: 'Bottom' },
    { key: 'left', label: 'Left' },
    { key: 'right', label: 'Right' },
];

/** Word's Borders and Shading ▸ Page Border tab. */
export const PageBordersDialog = ({
    opened,
    onClose,
    design,
    metrics,
    onSubmit,
}: BaseDialogProps & {
    design: PageDesign;
    metrics: PageMetrics;
    onSubmit(border: PageBorder): void;
}) => {
    const [draft, setDraft] = useState<PageBorder>(() => ({
        ...design.border,
        edges: { ...design.border.edges },
    }));

    const patch = (next: Partial<PageBorder>) => setDraft((prev) => ({ ...prev, ...next }));

    const chooseSetting = (setting: PageBorderSetting) =>
        setDraft((prev) => ({
            ...prev,
            setting,
            edges: setting == 'custom' ? pageBorderEdges(prev) : { ...ALL_EDGES },
            style: prev.style == 'none' && setting != 'none' ? 'solid' : prev.style,
        }));

    const [isApplying, setIsApplying] = useState(false);

    return (
        <Modal
            opened={opened}
            onClose={() => !isApplying && onClose()}
            closeOnClickOutside={!isApplying}
            closeOnEscape={!isApplying}
            closeButtonProps={{ disabled: isApplying, 'aria-disabled': isApplying || undefined }}
            title="Page borders"
            centered
            size="xl"
        >
            <SimpleGrid cols={{ base: 1, sm: 2 }} spacing="lg">
                <Stack gap="sm">
                    <div>
                        <Text size="xs" fw={700} mb={6}>
                            Setting
                        </Text>
                        <Group gap={6}>
                            {BORDER_SETTINGS.map((setting) => (
                                <Button
                                    key={setting.key}
                                    size="compact-xs"
                                    title={setting.hint}
                                    variant={draft.setting == setting.key ? 'light' : 'default'}
                                    onClick={() => chooseSetting(setting.key)}
                                >
                                    {setting.label}
                                </Button>
                            ))}
                        </Group>
                    </div>

                    <Group grow>
                        <Select
                            size="xs"
                            label="Style"
                            allowDeselect={false}
                            comboboxProps={{ withinPortal: true }}
                            disabled={draft.setting == 'none'}
                            maxDropdownHeight={340}
                            renderOption={({ option }) => (
                                <BorderStyleSample style={option.value} label={option.label} showLabel />
                            )}
                        data={BORDER_STYLES.map((style) => ({
                                value: style.key,
                                label: style.label,
                            }))}
                            value={draft.style}
                            onChange={(value) => value && patch({ style: value })}
                        />
                        <Select
                            size="xs"
                            label="Width"
                            allowDeselect={false}
                            comboboxProps={{ withinPortal: true }}
                            disabled={draft.setting == 'none'}
                            data={TABLE_BORDER_WIDTHS.map((width) => ({
                                value: String(width),
                                label: `${width} pt`,
                            }))}
                            value={String(draft.width)}
                            onChange={(value) => patch({ width: Number(value) || 0.5 })}
                        />
                    </Group>

                    <AnchoredColorField
                        value={draft.color}
                        disabled={draft.setting == 'none'}
                        onChange={(color) => patch({ color: color || '#000000' })}
                    />

                    {draft.setting == 'custom' && (
                        <div>
                            <Text size="xs" fw={700} mb={6}>
                                Sides
                            </Text>
                            <SimpleGrid cols={2} spacing={6}>
                                {EDGE_LABELS.map((edge) => (
                                    <Checkbox
                                        key={edge.key}
                                        size="xs"
                                        label={edge.label}
                                        checked={draft.edges[edge.key]}
                                        onChange={(event) =>
                                            setDraft((prev) => ({
                                                ...prev,
                                                edges: {
                                                    ...prev.edges,
                                                    [edge.key]: event.currentTarget.checked,
                                                },
                                            }))
                                        }
                                    />
                                ))}
                            </SimpleGrid>
                        </div>
                    )}

                    <Select
                        size="xs"
                        label="Apply to"
                        allowDeselect={false}
                        comboboxProps={{ withinPortal: true }}
                        disabled={draft.setting == 'none'}
                        data={[
                            { value: 'document', label: 'Whole document' },
                            { value: 'firstPage', label: 'First page only' },
                            { value: 'exceptFirst', label: 'All except first page' },
                        ]}
                        value={draft.applyTo}
                        onChange={(value) =>
                            value && patch({ applyTo: value as PageBorder['applyTo'] })
                        }
                    />

                    <Group grow align="flex-end">
                        <Select
                            size="xs"
                            label="Measure from"
                            allowDeselect={false}
                            comboboxProps={{ withinPortal: true }}
                            disabled={draft.setting == 'none'}
                            data={[
                                { value: 'page', label: 'Edge of page' },
                                { value: 'text', label: 'Text' },
                            ]}
                            value={draft.measureFrom}
                            onChange={(value) =>
                                value && patch({ measureFrom: value as PageBorder['measureFrom'] })
                            }
                        />
                        <NumberInput
                            size="xs"
                            label="Distance"
                            min={0}
                            max={100}
                            step={1}
                            suffix=" pt"
                            disabled={draft.setting == 'none'}
                            value={draft.offset}
                            onChange={(value) => patch({ offset: Number(value) || 0 })}
                        />
                    </Group>
                </Stack>

                <Stack gap={6} align="center">
                    <Text size="xs" fw={700} style={{ alignSelf: 'flex-start' }}>
                        Preview
                    </Text>
                    <DesignPreview metrics={metrics} design={{ ...design, border: draft }} />
                    <Text size="xs" c="dimmed" ta="center">
                        The dashed rectangle is the text block.
                    </Text>
                </Stack>
            </SimpleGrid>

            <Group justify="flex-end" mt="md">
                <Button variant="default" onClick={onClose} disabled={isApplying}>
                    Cancel
                </Button>
                <LoadingButton
                    loading={isApplying}
                    loadingText="Applying…"
                    disabled={isApplying}
                    onClick={async () => {
                        if (isApplying) return;
                        setIsApplying(true);
                        try {
                            await withMinDuration(() => onSubmit({ ...draft, edges: { ...draft.edges } }));
                            onClose();
                        } finally {
                            setIsApplying(false);
                        }
                    }}
                    leftSection={<IconCheck size={16} />}
                >
                    Apply
                </LoadingButton>
            </Group>
        </Modal>
    );
};


/** Matches AdvancedEditor's DEFAULT_TABLE_BORDER — what "Automatic" resets to here. */
const DEFAULT_TABLE_BORDER_COLOR = '#ABABAB';

/** Which edges a table border applies to, as Word's Borders menu words them. */
const TABLE_BORDER_EDGE_OPTIONS: { key: BorderOperationKey; label: string; hint: string }[] = [
    { key: 'allBorders', label: 'All borders', hint: 'Every edge of every cell' },
    { key: 'outsideBorders', label: 'Outside borders', hint: 'The outer edge of the selection' },
    { key: 'insideBorders', label: 'Inside borders', hint: 'Only the edges between cells' },
    { key: 'topBorders', label: 'Top border', hint: 'The top edge only' },
    { key: 'bottomBorders', label: 'Bottom border', hint: 'The bottom edge only' },
    { key: 'leftBorders', label: 'Left border', hint: 'The left edge only' },
    { key: 'rightBorders', label: 'Right border', hint: 'The right edge only' },
    { key: 'noBorders', label: 'No border', hint: 'Remove the border' },
];

const BORDER_EDGE_DATA = TABLE_BORDER_EDGE_OPTIONS.map((option) => ({
    value: option.key,
    label: option.label,
}));

/** Colour, width, style and the edges to paint, applied in one go. */
export const TableBordersDialog = ({
    opened,
    onClose,
    border,
    onSubmit,
}: BaseDialogProps & {
    border: TableBorderState;
    onSubmit(next: TableBorderState & { operation: string }): void;
}) => {
    const [draft, setDraft] = useState<TableBorderState>(() => ({ ...border }));
    const [operation, setOperation] = useState<BorderOperationKey>('allBorders');

    const patch = (next: Partial<TableBorderState>) => setDraft((prev) => ({ ...prev, ...next }));

    const isRemoving = operation == 'noBorders';

    return (
        <Modal opened={opened} onClose={onClose} title="Table borders" centered size="lg">
            <Stack gap="sm">
                <Select
                    size="xs"
                    label="Apply to"
                    allowDeselect={false}
                    comboboxProps={{ withinPortal: true }}
                    data={BORDER_EDGE_DATA}
                    maxDropdownHeight={320}
                    value={operation}
                    onChange={(value) => value && setOperation(value as BorderOperationKey)}
                    leftSection={<BorderPictogram kind={operation} />}
                    leftSectionWidth={42}
                    renderOption={({ option }) => (
                        <Group
                            gap="sm"
                            wrap="nowrap"
                            title={
                                TABLE_BORDER_EDGE_OPTIONS.find((entry) => entry.key == option.value)?.hint
                            }
                        >
                            <BorderPictogram kind={option.value as BorderOperationKey} />
                            <Text size="xs">{option.label}</Text>
                        </Group>
                    )}
                />

                <Group grow>
                    <Select
                        size="xs"
                        label="Style"
                        allowDeselect={false}
                        comboboxProps={{ withinPortal: true }}
                        disabled={isRemoving}
                        maxDropdownHeight={340}
                        renderOption={({ option }) => (
                                <BorderStyleSample style={option.value} label={option.label} showLabel />
                            )}
                        data={BORDER_STYLES.map((style) => ({
                            value: style.key,
                            label: style.label,
                        }))}
                        value={draft.style}
                        onChange={(value) => value && patch({ style: value })}
                    />
                    <Select
                        size="xs"
                        label="Width"
                        allowDeselect={false}
                        comboboxProps={{ withinPortal: true }}
                        disabled={isRemoving}
                        data={TABLE_BORDER_WIDTHS.map((width) => ({
                            value: `${width}pt`,
                            label: `${width} pt`,
                        }))}
                        value={draft.width}
                        onChange={(value) => value && patch({ width: value })}
                    />
                </Group>

                <AnchoredColorField
                    value={draft.color}
                    disabled={isRemoving}
                    onChange={(color) => patch({ color: color || DEFAULT_TABLE_BORDER_COLOR })}
                />

                <Text size="xs" c="dimmed">
                    Applies to the selected cells, or the whole table when the caret is simply
                    inside it.
                </Text>
            </Stack>

            <Group justify="flex-end" mt="md">
                <Button variant="default" onClick={onClose}>
                    Cancel
                </Button>
                <Button
                    onClick={() => {
                        onSubmit({ ...draft, operation });
                        onClose();
                    }}
                    leftSection={<IconCheck size={16} />}
                >
                    Apply
                </Button>
            </Group>
        </Modal>
    );
};
