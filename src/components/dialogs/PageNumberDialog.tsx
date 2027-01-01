// Page Number Format: where the count starts and stops, how a number is written and printed and which
// side the odd pages print it on. Where it sits is the ribbon's job. One preview sheet, as Page setup's.
import { useState } from 'react';
import {
    ActionIcon,
    Button,
    Checkbox,
    Group,
    Modal,
    NumberInput,
    Select,
    SimpleGrid,
    Stack,
    Text,
    TextInput,
} from '@mantine/core';
import { IconCheck, IconChevronLeft, IconChevronRight } from '@tabler/icons-react';

import {
    AS_TYPED_FORMAT,
    CUSTOM_FORMAT,
    NUMBER_TEXT_FORMATS,
    customTemplate,
    formatOfTemplate,
    typedOfTemplate,
} from '../../features/page-numbers/pageNumberPlacement';
import type { NumberAlign, NumberPlacement } from '../../features/page-numbers/pageNumberPlacement';
import type { RunningSlot } from '../../features/header-footer/headerFooter';
import {
    DEFAULT_NUMBERING,
    NUMBER_SIDES,
    NUMBER_STYLES,
    PAGES_FIELD,
    PAGE_FIELD,
    formatNumber,
    normalizeNumbering,
    numberOnPage,
    sideOf,
} from '../../features/page-numbers/pageNumbering';
import type { PageNumberSides, PageNumberStyle, PageNumbering } from '../../features/page-numbers/pageNumbering';
import { getPageSizeDef } from '../../features/pagination/pageGeometry';
import type { PageSetup } from '../../features/pagination/pageGeometry';

/** Long side of the preview sheet, in px: the same as Page setup's. */
const PREVIEW_SIDE = 300;

const readable = (template: string): string =>
    template.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** The page as set up, with the number drawn where it prints on the page being shown. */
const NumberSheet = ({
    setup,
    numbering,
    text,
    slot,
    align,
    value,
}: {
    setup: PageSetup;
    numbering: PageNumbering;
    text: string;
    slot: RunningSlot;
    align: NumberAlign;
    value: number | null;
}) => {
    const size = getPageSizeDef(setup);
    const landscape = setup.orientation == 'landscape';
    const width = landscape ? size.height : size.width;
    const height = landscape ? size.width : size.height;
    const scale = PREVIEW_SIDE / Math.max(width, height);
    const percent = (part: number, total: number) => `${(part / total) * 100}%`;
    const side = value === null || numbering.sides == 'none' ? align : sideOf(numbering.sides, value);

    return (
        <div className="kvmb-ae-setup-preview" style={{ width: width * scale, height: height * scale }}>
            <div
                className="kvmb-ae-setup-preview-text"
                style={{
                    top: percent(setup.margins.top, height),
                    bottom: percent(setup.margins.bottom, height),
                    left: percent(setup.margins.left, width),
                    right: percent(setup.margins.right, width),
                }}
            />
            {value !== null && (
                <b
                    className="kvmb-ae-numbering-mark"
                    data-side={side}
                    style={{
                        left: percent(setup.margins.left, width),
                        right: percent(setup.margins.right, width),
                        height: percent(slot == 'header' ? setup.margins.top : setup.margins.bottom, height),
                        ...(slot == 'header' ? { top: 0 } : { bottom: 0 }),
                    }}
                >
                    {text}
                </b>
            )}
        </div>
    );
};

export const PageNumberDialog = ({
    opened,
    onClose,
    numbering,
    placement,
    pageSetup,
    pageCount,
    onSubmit,
}: {
    opened: boolean;
    onClose(): void;
    numbering: PageNumbering | undefined;
    /** The page number the document holds now, or null when it has none. */
    placement: (NumberPlacement & { movable: boolean; shared: boolean }) | null;
    pageSetup: PageSetup;
    pageCount: number;
    onSubmit(numbering: PageNumbering, placement: NumberPlacement | null): void;
}) => {
    const start0 = normalizeNumbering(numbering ?? DEFAULT_NUMBERING);
    const initial = placement ?? { slot: 'footer' as RunningSlot, align: 'center' as NumberAlign, template: PAGE_FIELD, movable: true };
    const initialFormat = initial.template === null ? AS_TYPED_FORMAT : formatOfTemplate(initial.template);

    const [start, setStart] = useState<number | string>(start0.start);
    const [from, setFrom] = useState<number | string>(start0.from);
    const [to, setTo] = useState<number | string>(start0.to || Math.max(start0.from, pageCount));
    const [throughEnd, setThroughEnd] = useState(start0.to == 0);
    const [style, setStyle] = useState<PageNumberStyle>(start0.style);
    const [sides, setSides] = useState<PageNumberSides>(start0.sides);
    const [format, setFormat] = useState(initialFormat);
    const [typed, setTyped] = useState(initialFormat == CUSTOM_FORMAT && initial.template ? typedOfTemplate(initial.template) : '');
    const [stepped, setStepped] = useState<number | null>(null);

    const total = Math.max(1, pageCount);
    const reversed = !throughEnd && Number(to) < Number(from);
    const custom = format == CUSTOM_FORMAT;
    const customMissing = custom && !customTemplate(typed).includes(PAGE_FIELD);
    const next = normalizeNumbering({
        start: Number(start),
        from: Number(from),
        to: throughEnd ? 0 : Number(to),
        style,
        sides,
    });

    const template =
        format == AS_TYPED_FORMAT
            ? null
            : custom
              ? customTemplate(typed)
              : (NUMBER_TEXT_FORMATS.find((entry) => entry.value == format)?.template ?? PAGE_FIELD);
    const { slot, align } = initial;
    const movable = placement?.movable ?? true;
    const changed = !placement || template !== placement.template;

    const formats = [
        ...NUMBER_TEXT_FORMATS.map(({ value, label }) => ({ value, label })),
        { value: CUSTOM_FORMAT, label: 'Custom text…' },
        ...(initialFormat == AS_TYPED_FORMAT ? [{ value: AS_TYPED_FORMAT, label: 'As typed in the header or footer' }] : []),
    ];

    const shown = Math.min(total, Math.max(1, stepped ?? next.from));
    const value = numberOnPage(next, shown - 1, total);
    const printed =
        value === null
            ? ''
            : readable(template ?? PAGE_FIELD)
                  .split(PAGE_FIELD)
                  .join(formatNumber(value, next.style))
                  .split(PAGES_FIELD)
                  .join(String(total));

    const numberField = (label: string, field: number | string, set: (value: number | string) => void, extra = {}) => (
        <NumberInput
            label={label}
            size="xs"
            min={1}
            max={9999}
            allowDecimal={false}
            allowNegative={false}
            clampBehavior="strict"
            value={field}
            onChange={set}
            {...extra}
        />
    );

    return (
        <Modal opened={opened} onClose={onClose} title="Page number format" centered size={780}>
            <Stack gap="sm">
                <Group align="stretch" wrap="nowrap" gap="lg">
                    <Stack gap="sm" style={{ flex: 1, minWidth: 0 }}>
                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Numbering
                            </Text>
                            <SimpleGrid cols={2} spacing="xs">
                                {numberField('Starting page number', start, setStart)}
                                <Select
                                    label="Number style"
                                    size="xs"
                                    allowDeselect={false}
                                    data={NUMBER_STYLES}
                                    value={style}
                                    onChange={(value) => value && setStyle(value as PageNumberStyle)}
                                />
                                {numberField('Print numbers from page', from, setFrom)}
                                {numberField('Print numbers through page', to, setTo, { disabled: throughEnd, error: reversed })}
                            </SimpleGrid>
                            <Checkbox
                                size="xs"
                                mt={8}
                                label={`Through the last page (page ${total})`}
                                checked={throughEnd}
                                onChange={(event) => setThroughEnd(event.currentTarget.checked)}
                            />
                            {reversed && (
                                <Text size="xs" c="red" mt={4}>
                                    The last numbered page is before the first numbered page.
                                </Text>
                            )}
                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Appearance
                            </Text>
                            <SimpleGrid cols={2} spacing="xs">
                                <Select
                                    label="Number text"
                                    size="xs"
                                    allowDeselect={false}
                                    disabled={!movable}
                                    data={formats}
                                    value={format}
                                    onChange={(value) => value && setFormat(value)}
                                />
                                <Select
                                    label="Special settings"
                                    size="xs"
                                    allowDeselect={false}
                                    data={NUMBER_SIDES}
                                    value={sides}
                                    onChange={(value) => value && setSides(value as PageNumberSides)}
                                />
                            </SimpleGrid>
                            {custom && (
                                <TextInput
                                    mt="xs"
                                    label="Custom text"
                                    size="xs"
                                    placeholder="Page {page} of {pages}"
                                    description="{page} is the number, {pages} the page count."
                                    value={typed}
                                    error={customMissing ? 'Include {page} where the number goes.' : undefined}
                                    onChange={(event) => setTyped(event.currentTarget.value)}
                                />
                            )}
                            {!movable && (
                                <Text size="xs" c="orange.8" mt={6}>
                                    {placement?.shared
                                        ? 'The number shares its line with other header or footer text. Edit it there.'
                                        : 'The number sits in a three-column header or footer. Edit it there.'}
                                </Text>
                            )}
                        </div>
                    </Stack>

                    <div className="kvmb-ae-setup-preview-col">
                        <Text size="xs" fw={700} ta="center">
                            Preview
                        </Text>
                        <div className="kvmb-ae-setup-preview-stage">
                            <NumberSheet setup={pageSetup} numbering={next} text={printed} slot={slot} align={align} value={value} />
                            <Group gap={4} mt={10} justify="center" wrap="nowrap">
                                <ActionIcon
                                    size="sm"
                                    variant="subtle"
                                    aria-label="Previous page"
                                    disabled={shown <= 1}
                                    onClick={() => setStepped(shown - 1)}
                                >
                                    <IconChevronLeft size={14} />
                                </ActionIcon>
                                <Text size="xs" c="dimmed" ta="center" className="kvmb-ae-numbering-caption">
                                    Page {shown} of {total}
                                    {value === null ? ' · no number' : ''}
                                </Text>
                                <ActionIcon
                                    size="sm"
                                    variant="subtle"
                                    aria-label="Next page"
                                    disabled={shown >= total}
                                    onClick={() => setStepped(shown + 1)}
                                >
                                    <IconChevronRight size={14} />
                                </ActionIcon>
                            </Group>
                        </div>
                    </div>
                </Group>

                {!placement && (
                    <Text size="xs" c="dimmed">
                        The document has no page number yet. Apply adds one where the preview shows it.
                    </Text>
                )}

                <Group justify="flex-end">
                    <Button variant="default" onClick={onClose}>
                        Cancel
                    </Button>
                    <Button
                        leftSection={<IconCheck size={16} />}
                        disabled={reversed || customMissing}
                        onClick={() => {
                            onSubmit(next, movable && changed ? { slot, align, template } : null);
                            onClose();
                        }}
                    >
                        Apply
                    </Button>
                </Group>
            </Stack>
        </Modal>
    );
};
