// Header and footer by page: pages that print their own header and footer, or none, instead of the
// document's. Page numbers still count every page.
import { useState } from 'react';
import {
    Button,
    Group,
    Modal,
    NumberInput,
    ScrollArea,
    SegmentedControl,
    SimpleGrid,
    Stack,
    Text,
} from '@mantine/core';
import { IconCheck, IconPlus } from '@tabler/icons-react';

import { LoadingButton } from '../buttons/LoadingButton';
import { withMinDuration } from '../../utils/withMinDuration';

import { PageTargetFields, RuleList } from './designRules';
import { useRuleDraft } from '../../hooks/useRuleDraft';
import {
    BLANK_RUNNING,
    RUNNING_LABELS,
    RUNNING_SLOTS,
    createRunningRule,
    hasRunningContent,
} from '../../features/header-footer/headerFooter';
import type { HeaderFooterState, RunningRule, RunningSlot } from '../../features/header-footer/headerFooter';
import { describePageSpans, normalizeSpans, overtakenPages, resolvePageRule } from '../../features/page-design/pageDesign';
import { REMOVALS, confirmRemoval } from './confirmRemoval';
import { cmToTwips, inchToTwips, runningDistances, twipsToCm, twipsToInch } from '../../features/pagination/pageGeometry';
import type { MeasurementUnit, PageSetup } from '../../features/pagination/pageGeometry';

type RunningMode = 'same' | 'none' | 'own';

const modeOf = (html: string | undefined): RunningMode =>
    html === undefined ? 'same' : html === '' ? 'none' : 'own';

const MODE_OPTIONS: { value: RunningMode; label: string }[] = [
    { value: 'same', label: 'Same as document' },
    { value: 'none', label: 'None' },
    { value: 'own', label: 'Its own' },
];

const MODE_SUMMARY: Record<RunningMode, string> = {
    same: 'as document',
    none: 'none',
    own: 'own',
};

/** A sheet chip: a bar where the pages print their own header or footer, faint where they keep the document's. */
const RunningThumbnail = ({ rule }: { rule: RunningRule }) => (
    <div className="kvmb-ae-bg-thumb kvmb-ae-running-thumb" aria-hidden="true">
        <span data-mode={modeOf(rule.header)} />
        <span data-mode={modeOf(rule.footer)} />
    </div>
);

const summary = (rule: RunningRule): string =>
    RUNNING_SLOTS.map((slot) => `${RUNNING_LABELS[slot]}: ${MODE_SUMMARY[modeOf(rule[slot])]}`).join(' · ');

/** Where a slot turned into the pages' own; the editor copies the document's floating boxes there. */
export interface RunningCopy {
    rule: string;
    slot: RunningSlot;
}

export const RunningPagesDialog = ({
    opened,
    onClose,
    headerFooter,
    pageCount,
    currentPage,
    pageSetup,
    unit,
    onSubmit,
}: {
    opened: boolean;
    onClose(): void;
    headerFooter: HeaderFooterState;
    pageCount: number;
    currentPage: number;
    pageSetup: PageSetup;
    unit: MeasurementUnit;
    onSubmit(rules: RunningRule[], copied: RunningCopy[], distances: Partial<PageSetup>): void;
}) => {
    const draft = useRuleDraft<RunningRule>(() => {
        // No starter rule: a document without page rules opens empty, so Apply never adds one by accident.
        return (headerFooter.rules ?? []).map((rule) => ({
            ...rule,
            spans: rule.spans.map((span) => ({ ...span })),
        }));
    });
    const [distances, setDistances] = useState(() => runningDistances(pageSetup));
    const [targetError, setTargetError] = useState('');
    const [pendingAction, setPendingAction] = useState<'apply' | 'removeAll' | null>(null);
    const busy = pendingAction !== null;

    const { rules, selected, selectedId } = draft;
    const saved = (id: string) => headerFooter.rules?.find((rule) => rule.id == id);

    const setMode = (slot: RunningSlot, mode: RunningMode) => {
        if (!selected || mode == modeOf(selected[slot])) return;

        const kept = saved(selected.id)?.[slot];
        const own =
            kept && modeOf(kept) == 'own'
                ? kept
                : hasRunningContent(headerFooter[slot])
                  ? headerFooter[slot]
                  : BLANK_RUNNING;

        draft.patchSelected({
            [slot]: mode == 'same' ? undefined : mode == 'none' ? '' : own,
        });
    };

    const select = (id: string) => {
        setTargetError('');
        draft.select(id);
    };

    const submit = async (action: 'apply' | 'removeAll', next: RunningRule[]) => {
        if (busy) return;

        const copied = next.flatMap((rule) =>
            RUNNING_SLOTS.filter(
                (slot) => modeOf(rule[slot]) == 'own' && modeOf(saved(rule.id)?.[slot]) != 'own'
            ).map((slot) => ({ rule: rule.id, slot }))
        );

        setPendingAction(action);
        try {
            await withMinDuration(() =>
                onSubmit(next, copied, {
                    headerDistance: distances.header,
                    footerDistance: distances.footer,
                })
            );
            onClose();
        } finally {
            setPendingAction(null);
        }
    };

    const toDisplay = (value: number) =>
        Number((unit == 'cm' ? twipsToCm(value) : twipsToInch(value)).toFixed(2));
    const toTwips = (value: number) => (unit == 'cm' ? cmToTwips(value) : inchToTwips(value));
    const distanceField = (slot: RunningSlot, label: string) => (
        <NumberInput
            label={label}
            size="xs"
            min={0}
            step={unit == 'cm' ? 0.25 : 0.1}
            decimalScale={2}
            suffix={` ${unit}`}
            value={toDisplay(distances[slot])}
            onChange={(value) =>
                setDistances((prev) => ({
                    ...prev,
                    [slot]: toTwips(Number(value) || 0),
                }))
            }
        />
    );

    const overtaken = overtakenPages(rules, selected, () => true, pageCount);

    // Pages no rule claims print the document's own header and footer; listed so the whole report reads here.
    const documentSpans = (() => {
        const total = Math.max(1, pageCount);
        const spans = Array.from({ length: total }, (_, index) => index + 1)
            .filter((page) => !resolvePageRule(rules, () => true, page - 1, total))
            .map((page) => ({ from: page, to: page }));

        return normalizeSpans(spans);
    })();
    const documentPages = documentSpans.length
        ? describePageSpans(documentSpans, Math.max(1, pageCount))
        : '';

    // Clicking the document's pages starts a rule for them that still prints the document's header and footer.
    const configureDocumentPages = () => {
        setTargetError('');
        draft.add(createRunningRule({ spans: documentSpans.map((span) => ({ ...span })) }));
    };
    const documentSummary = RUNNING_SLOTS.map(
        (slot) => `${RUNNING_LABELS[slot]}: ${hasRunningContent(headerFooter[slot]) ? 'document' : 'none'}`
    ).join(' · ');

    return (
        <Modal
            opened={opened}
            onClose={() => !busy && onClose()}
            closeOnClickOutside={!busy}
            closeOnEscape={!busy}
            closeButtonProps={{ disabled: busy, 'aria-disabled': busy || undefined }}
            title="Header & footer by page"
            centered
            size="64rem"
        >
            <Group justify="space-between" mb="xs">
                <Text size="xs" c="dimmed">
                    These pages print their own header and footer, or none. Every other page prints the
                    document&apos;s.
                </Text>
                <Text size="xs" c="dimmed">
                    Page {Math.min(currentPage, Math.max(1, pageCount))} of {Math.max(1, pageCount)}
                </Text>
            </Group>

            <div className="kvmb-ae-setup-group" style={{ marginBottom: 12 }}>
                <Group grow>
                    {distanceField('header', 'Header from top')}
                    {distanceField('footer', 'Footer from bottom')}
                </Group>
            </div>

            <div className="kvmb-ae-setup-group">
                <SimpleGrid cols={{ base: 1, sm: 2 }} spacing="lg">
                    <Stack gap={6}>
                        <Text size="xs" fw={700}>
                            Pages
                        </Text>

                        <ScrollArea.Autosize mah={296} type="auto" offsetScrollbars="present">
                            <Stack gap={6}>
                                <RuleList
                                    rules={rules}
                                    selectedId={selectedId}
                                    pageCount={pageCount}
                                    label="Pages with their own header and footer"
                                    noun="page rule"
                                    thumbnail={(rule) => <RunningThumbnail rule={rule} />}
                                    summary={summary}
                                    onSelect={select}
                                    onMove={draft.move}
                                    onRemove={(id) => {
                                        setTargetError('');
                                        draft.remove(id);
                                    }}
                                />
                                {documentPages && (
                                    <div
                                        className="kvmb-ae-bg-rule"
                                        role="button"
                                        tabIndex={0}
                                        aria-label={`Set a header and footer for ${documentPages}`}
                                        onClick={configureDocumentPages}
                                        onKeyDown={(event) => {
                                            if (event.key == 'Enter' || event.key == ' ') {
                                                event.preventDefault();
                                                configureDocumentPages();
                                            }
                                        }}
                                    >
                                        <RunningThumbnail rule={createRunningRule({ spans: [] })} />
                                        <div className="kvmb-ae-bg-rule-text">
                                            <Text size="xs" fw={600} truncate>
                                                {documentPages}
                                            </Text>
                                            <Text size="xs" c="dimmed" truncate>
                                                {documentSummary}
                                            </Text>
                                        </div>
                                    </div>
                                )}
                            </Stack>
                        </ScrollArea.Autosize>

                        <Button
                            size="compact-xs"
                            variant="light"
                            leftSection={<IconPlus size={14} />}
                            onClick={() => {
                                setTargetError('');
                                draft.add(
                                    createRunningRule({
                                        spans: [{ from: currentPage, to: currentPage }],
                                        header: '',
                                        footer: '',
                                    })
                                );
                            }}
                        >
                            Add pages
                        </Button>
                    </Stack>

                    {selected ? (
                        <Stack gap="sm" key={selected.id}>
                            <PageTargetFields
                                spans={selected.spans}
                                pageCount={pageCount}
                                currentPage={currentPage}
                                noun="header and footer"
                                onChange={(spans) => draft.patchSelected({ spans })}
                                onTargetError={setTargetError}
                            />

                            {RUNNING_SLOTS.map((slot) => (
                                <div key={slot}>
                                    <Text size="xs" fw={700} mb={6}>
                                        {RUNNING_LABELS[slot]}
                                    </Text>
                                    <SegmentedControl
                                        size="xs"
                                        fullWidth
                                        data={MODE_OPTIONS}
                                        value={modeOf(selected[slot])}
                                        onChange={(value) => setMode(slot, value as RunningMode)}
                                    />
                                </div>
                            ))}

                            <Text size="xs" c="dimmed">
                                “Its own” starts as a copy of the document&apos;s. Double-click the header or
                                footer on any of these pages to change it. Page numbers count every page,
                                including pages that print none.
                            </Text>
                            {overtaken && (
                                <Text size="xs" c="orange.8">
                                    {overtaken.startsWith('Page ') ? 'This page is' : 'These pages are'} also
                                    covered by a rule lower in the list, so{' '}
                                    {overtaken.startsWith('Page ') ? 'it prints' : 'they print'} that
                                    rule&apos;s header and footer instead of this one&apos;s ({overtaken}). To
                                    use this rule there, move it below the other, or change the page ranges so
                                    they do not overlap.
                                </Text>
                            )}
                        </Stack>
                    ) : (
                        <Stack h="100%" mih={120} align="center" justify="center">
                            <Text size="xs" c="dimmed" ta="center" maw={320}>
                            Every page prints the document&apos;s header and footer. Add pages to give them
                            their own, or none.
                            </Text>
                        </Stack>
                    )}
                </SimpleGrid>
            </div>

            <Group justify="flex-end" mt="md">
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
                        confirmRemoval(REMOVALS.pageSpecificRunning, () => void submit('removeAll', []))
                    }
                >
                    Remove all
                </LoadingButton>
                <LoadingButton
                    loading={pendingAction == 'apply'}
                    loadingText="Applying…"
                    disabled={!!targetError || busy}
                    onClick={() => void submit('apply', rules)}
                    leftSection={<IconCheck size={16} />}
                >
                    Apply
                </LoadingButton>
            </Group>
        </Modal>
    );
};
