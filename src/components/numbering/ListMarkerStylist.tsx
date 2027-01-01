/*
 * The List Marker Stylist: number style, font, colour and position for the markers
 * of one outline level, laid out like Page Setup — grouped fields beside a live preview.
 *
 * Every control edits the level rather than the selected paragraph, so a change
 * to "1." reaches "2.", "3." and "4." as well, as Word's multilevel list does.
 */
import { IconCheck, IconIndentDecrease, IconIndentIncrease } from '@tabler/icons-react';
import { useState } from 'react';
import {
    ActionIcon,
    Button,
    Checkbox,
    Group,
    Input,
    Modal,
    NumberInput,
    RangeSlider,
    ScrollArea,
    SegmentedControl,
    Select,
    SimpleGrid,
    Stack,
    Text,
    Tooltip,
} from '@mantine/core';

import { AnchoredColorField } from '../color/AnchoredColorField';
import { BULLET_LIST_STYLES, FONTS, bulletGlyph } from '../../core/editor.constants';
import { ListMarkerPreview } from './ListMarkerPreview';
import { POINTS_PER_INCH, editedScheme } from '../../features/numbering/listLevelStyle';
import type { ListLevelScope, ListLevelStyle } from '../../features/numbering/listLevelStyle';
import { buildMarkerPreview } from '../../features/numbering/markerPreview';
import {
    AFFIXES,
    NUMBER_KINDS,
    affixSample,
    formatWithKind,
    kindLabel,
    sameAffix,
} from '../../features/numbering/numberFormat';
import type { NumberKind } from '../../features/numbering/numberFormat';
import type { OutlineScheme } from '../../features/numbering/multilevelNumbering';

interface ListMarkerStylistProps {
    opened: boolean;
    onClose(): void;
    /** Zero-based depth of the list level being edited. */
    level: number;
    initial: ListLevelStyle;
    /** The outline the preview draws the edits on. */
    scheme: OutlineScheme;
    /** Lists a document-wide edit would reach at this level, the caret's own included. */
    listCount: number;
    /**
     * How this level's own paragraph text is drawn, for the "Match text"
     * button. Absent when the caret is not in a list item.
     */
    paragraphStyle?: ListLevelStyle;
    onApply(style: ListLevelStyle, scope: ListLevelScope): void;
    onReset(scope: ListLevelScope): void;
}

const FONT_OPTIONS = [
    { value: '', label: 'Same as text' },
    ...FONTS.map((font) => ({ value: font.family, label: font.name })),
];

const SIZE_OPTIONS = [
    { value: '', label: 'Same as text' },
    ...[8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72].map((size) => ({
        value: `${size}pt`,
        label: `${size} pt`,
    })),
];

const WEIGHT_OPTIONS = [
    { value: '', label: 'As text' },
    { value: 'normal', label: 'Regular' },
    { value: 'bold', label: 'Bold' },
];

const SLANT_OPTIONS = [
    { value: '', label: 'As text' },
    { value: 'normal', label: 'Upright' },
    { value: 'italic', label: 'Italic' },
];

/** The ribbon's bullet styles, one chip per distinct glyph. */
const BULLET_OPTIONS = BULLET_LIST_STYLES.map((style) => ({
    glyph: bulletGlyph(style.key),
    label: style.label,
})).filter((option, index, all) => all.findIndex((other) => other.glyph == option.glyph) == index);

const KIND_OPTIONS = NUMBER_KINDS.map((kind) => ({ value: kind, label: kindLabel(kind) }));

const GAP_PRESETS = [
    { label: 'Snug', points: 14 },
    { label: 'Standard', points: 18 },
    { label: 'Roomy', points: 27 },
    { label: 'Wide', points: 36 },
];

const DEFAULT_SLIDER_MAX = 288;
const SLIDER_STEP_POINTS = 3;
const NUDGE_POINTS = 18;
const DEFAULT_GAP_POINTS = 18;

const leadFamily = (family: string) =>
    family
        .split(',')[0]
        .replace(/["']/g, '')
        .trim()
        .toLowerCase();

/**
 * The options plus whatever the level actually carries: an imported marker names
 * a bare typeface ("Century") or an odd size ("10.5pt") that no preset matches,
 * and a Select whose value is absent from its data shows nothing at all.
 */
const withCurrent = (
    options: { value: string; label: string }[],
    current: string | undefined,
    label: (value: string) => string
) => {
    if (!current) return { options, value: '' };

    const match = options.find(
        (option) =>
            option.value == current ||
            (!!option.value && leadFamily(option.value) == leadFamily(current))
    );

    return match
        ? { options, value: match.value }
        : { options: [...options, { value: current, label: label(current) }], value: current };
};

const BOLD_THRESHOLD = 600;

/** Imported weights come as "700" or "bolder" as often as "bold". */
const weightValue = (weight: string | undefined) => {
    if (!weight) return '';

    const numeric = Number.parseInt(weight, 10);

    return weight == 'bold' || weight == 'bolder' || numeric >= BOLD_THRESHOLD ? 'bold' : 'normal';
};

const slantValue = (italic: boolean | undefined) =>
    italic === undefined ? '' : italic ? 'italic' : 'normal';

const toPoints = (inches: number | undefined) =>
    inches === undefined ? undefined : Math.round(inches * POINTS_PER_INCH);

const toInches = (points: number | undefined) =>
    points === undefined ? undefined : Math.round((points / POINTS_PER_INCH) * 1000) / 1000;

const orUndefined = (value: string | null) => (value ? value : undefined);

/** Whole inches the slider is marked at, wide enough to hold whatever the level carries. */
const sliderMaxFor = (...points: number[]) =>
    Math.max(
        DEFAULT_SLIDER_MAX,
        Math.ceil(Math.max(...points) / POINTS_PER_INCH) * POINTS_PER_INCH
    );

export const ListMarkerStylist = ({
    opened,
    onClose,
    level,
    initial,
    scheme,
    listCount,
    paragraphStyle,
    onApply,
    onReset,
}: ListMarkerStylistProps) => {
    const [style, setStyle] = useState<ListLevelStyle>(initial);
    const [scope, setScope] = useState<ListLevelScope>(listCount > 1 ? 'document' : 'list');
    const [currentMarker] = useState(
        () => buildMarkerPreview(scheme, level).find((row) => row.role == 'level')?.marker
    );
    const [sliderMax] = useState(() =>
        sliderMaxFor(
            toPoints(initial.indentAt) ?? 0,
            toPoints(initial.textIndent) ?? (toPoints(initial.indentAt) ?? 0) + DEFAULT_GAP_POINTS
        )
    );

    const update = (patch: Partial<ListLevelStyle>) =>
        setStyle((current) => ({ ...current, ...patch }));

    const format = style.numberFormat;
    const preview = buildMarkerPreview(editedScheme(scheme, level, style), level);

    const markerAt = toPoints(style.indentAt) ?? 0;
    const textAt = toPoints(style.textIndent) ?? markerAt + DEFAULT_GAP_POINTS;
    const gap = Math.max(0, textAt - markerAt);

    const font = withCurrent(FONT_OPTIONS, style.fontFamily, leadFamily);
    const size = withCurrent(SIZE_OPTIONS, style.fontSize, (value) =>
        value.replace(/pt$/, ' pt')
    );

    const setGap = (points: number) =>
        update({ indentAt: toInches(markerAt), textIndent: toInches(markerAt + points) });

    const moveLevel = (delta: number) => {
        const shift = Math.max(-markerAt, delta);

        update({
            indentAt: toInches(markerAt + shift),
            ...(style.textIndent === undefined
                ? {}
                : { textIndent: toInches(Math.max(0, textAt + shift)) }),
        });
    };

    return (
        <Modal
            opened={opened}
            onClose={onClose}
            title={`List marker stylist — level ${level + 1}`}
            centered
            size={780}
        >
            <Stack gap="md">
                <Group align="stretch" wrap="nowrap" gap="lg">
                    <ScrollArea.Autosize
                        mah="calc(100dvh - 250px)"
                        type="auto"
                        offsetScrollbars="y"
                        style={{ flex: 1, minWidth: 0 }}
                    >
                    <Stack gap="md">
                        {listCount > 1 ? (
                            <div className="kvmb-ae-setup-group">
                                <Text size="xs" fw={700} mb={6}>
                                    Apply to
                                </Text>
                                <SegmentedControl
                                    size="xs"
                                    fullWidth
                                    data={[
                                        { value: 'document', label: `All ${listCount} matching lists` },
                                        { value: 'list', label: 'This list only' },
                                    ]}
                                    value={scope}
                                    onChange={(value) => setScope(value as ListLevelScope)}
                                />
                                <Text size="xs" c="dimmed" mt={6}>
                                    {scope == 'document'
                                        ? `Every list in the document with a level ${level + 1} numbered "${currentMarker ?? ''}".`
                                        : 'Only the list the cursor is in.'}
                                </Text>
                            </div>
                        ) : (
                            <Text size="xs" c="dimmed">
                                Applies to every item at this level in the list.
                            </Text>
                        )}

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Number style
                            </Text>

                            <Select
                                label="Numbering"
                                size="xs"
                                data={KIND_OPTIONS}
                                value={format?.kind ?? null}
                                placeholder="Custom — keep as imported"
                                onChange={(value) =>
                                    value &&
                                    update({
                                        numberFormat: formatWithKind(format, value as NumberKind),
                                    })
                                }
                                allowDeselect={false}
                                comboboxProps={{ withinPortal: true }}
                            />

                            {format && format.kind != 'bullet' && (
                                <>
                                    <Text size="xs" fw={500} mt="xs" mb={4}>
                                        Format
                                    </Text>
                                    <Group gap={6}>
                                        {AFFIXES.map((affix) => (
                                            <Button
                                                key={affix.prefix + affix.suffix}
                                                size="compact-xs"
                                                miw={44}
                                                variant={sameAffix(affix, format) ? 'filled' : 'default'}
                                                aria-pressed={sameAffix(affix, format)}
                                                onClick={() =>
                                                    update({ numberFormat: { ...format, ...affix } })
                                                }
                                            >
                                                {affixSample(format.kind, affix)}
                                            </Button>
                                        ))}
                                    </Group>
                                    {level > 0 && (
                                        <Checkbox
                                            mt="xs"
                                            size="xs"
                                            label="Include numbers from the levels above (1.1, 1.1.1)"
                                            checked={format.parents}
                                            onChange={(event) =>
                                                update({
                                                    numberFormat: {
                                                        ...format,
                                                        parents: event.currentTarget.checked,
                                                    },
                                                })
                                            }
                                        />
                                    )}
                                </>
                            )}

                            {format?.kind == 'bullet' && (
                                <>
                                    <Text size="xs" fw={500} mt="xs" mb={4}>
                                        Symbol
                                    </Text>
                                    <Group gap={6}>
                                        {BULLET_OPTIONS.map(({ glyph, label }) => (
                                            <Button
                                                key={glyph}
                                                size="compact-xs"
                                                miw={36}
                                                title={label}
                                                aria-label={label}
                                                variant={format.bullet == glyph ? 'filled' : 'default'}
                                                aria-pressed={format.bullet == glyph}
                                                onClick={() =>
                                                    update({ numberFormat: { ...format, bullet: glyph } })
                                                }
                                            >
                                                {glyph}
                                            </Button>
                                        ))}
                                    </Group>
                                </>
                            )}

                            {!format && (
                                <Text size="xs" c="dimmed" mt="xs">
                                    This level uses a custom format. Pick a numbering to replace it.
                                </Text>
                            )}
                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Group justify="space-between" align="center" mb={6}>
                                <Text size="xs" fw={700}>
                                    Marker font
                                </Text>
                                {paragraphStyle && (
                                    <Button
                                        size="compact-xs"
                                        variant="light"
                                        onClick={() => update(paragraphStyle)}
                                    >
                                        Match text
                                    </Button>
                                )}
                            </Group>

                            <Group grow align="flex-start" gap="xs" wrap="nowrap">
                                <Select
                                    label="Font"
                                    size="xs"
                                    data={font.options}
                                    value={font.value}
                                    onChange={(value) => update({ fontFamily: orUndefined(value) })}
                                    allowDeselect={false}
                                    comboboxProps={{ withinPortal: true }}
                                    searchable
                                    style={{ flex: 3 }}
                                />
                                <Select
                                    label="Size"
                                    size="xs"
                                    data={size.options}
                                    value={size.value}
                                    onChange={(value) => update({ fontSize: orUndefined(value) })}
                                    allowDeselect={false}
                                    comboboxProps={{ withinPortal: true }}
                                    style={{ flex: 2 }}
                                />
                            </Group>

                            <SimpleGrid cols={2} spacing="xs" mt="xs">
                                <Input.Wrapper label="Weight" size="xs">
                                    <SegmentedControl
                                        size="xs"
                                        fullWidth
                                        data={WEIGHT_OPTIONS}
                                        value={weightValue(style.fontWeight)}
                                        onChange={(value) =>
                                            update({ fontWeight: orUndefined(value) })
                                        }
                                    />
                                </Input.Wrapper>
                                <Input.Wrapper label="Style" size="xs">
                                    <SegmentedControl
                                        size="xs"
                                        fullWidth
                                        data={SLANT_OPTIONS}
                                        value={slantValue(style.italic)}
                                        onChange={(value) =>
                                            update({
                                                italic: value ? value == 'italic' : undefined,
                                            })
                                        }
                                    />
                                </Input.Wrapper>
                            </SimpleGrid>

                            <div style={{ marginTop: 8 }}>
                                <AnchoredColorField
                                    label="Colour"
                                    automaticLabel="Same as text"
                                    placeholder="Same as text"
                                    value={style.textColor ?? ''}
                                    onChange={(value) => update({ textColor: value || undefined })}
                                />
                            </div>
                        </div>

                        <div className="kvmb-ae-setup-group">
                            <Text size="xs" fw={700} mb={6}>
                                Position — distance from the text margin
                            </Text>

                            <RangeSlider
                                size="sm"
                                min={0}
                                max={sliderMax}
                                step={SLIDER_STEP_POINTS}
                                minRange={0}
                                mb={28}
                                mx={8}
                                value={[
                                    Math.min(markerAt, sliderMax),
                                    Math.min(Math.max(markerAt, textAt), sliderMax),
                                ]}
                                onChange={([marker, text]) =>
                                    update({
                                        indentAt: toInches(marker),
                                        textIndent: toInches(text),
                                    })
                                }
                                label={(value) => `${value} pt`}
                                marks={Array.from(
                                    { length: sliderMax / POINTS_PER_INCH + 1 },
                                    (_, inch) => ({
                                        value: inch * POINTS_PER_INCH,
                                        label: `${inch}"`,
                                    })
                                )}
                                thumbChildren={[
                                    <span
                                        key="marker"
                                        className="kvmb-ae-marker-thumb"
                                        data-kind="marker"
                                    />,
                                    <span
                                        key="text"
                                        className="kvmb-ae-marker-thumb"
                                        data-kind="text"
                                    />,
                                ]}
                            />

                            <SimpleGrid cols={2} spacing="xs">
                                <NumberInput
                                    label="Number at"
                                    size="xs"
                                    suffix=" pt"
                                    min={0}
                                    max={720}
                                    step={6}
                                    value={markerAt}
                                    onChange={(value) => {
                                        const next = value === '' ? 0 : Number(value);

                                        update({
                                            indentAt: toInches(next),
                                            ...(style.textIndent !== undefined && next > textAt
                                                ? { textIndent: toInches(next) }
                                                : {}),
                                        });
                                    }}
                                />
                                <NumberInput
                                    label="Text at"
                                    size="xs"
                                    suffix=" pt"
                                    min={markerAt}
                                    max={720}
                                    step={6}
                                    value={textAt}
                                    onChange={(value) =>
                                        update({
                                            indentAt: toInches(markerAt),
                                            textIndent: toInches(
                                                value === '' ? markerAt : Number(value)
                                            ),
                                        })
                                    }
                                />
                            </SimpleGrid>

                            <Group gap={6} mt={10} align="center">
                                <Text size="xs" c="dimmed" w={70}>
                                    Gap · {gap} pt
                                </Text>
                                {GAP_PRESETS.map((preset) => (
                                    <Button
                                        key={preset.label}
                                        size="compact-xs"
                                        variant={gap == preset.points ? 'light' : 'default'}
                                        onClick={() => setGap(preset.points)}
                                    >
                                        {preset.label}
                                    </Button>
                                ))}
                            </Group>

                            <Group gap={6} mt={8} align="center">
                                <Text size="xs" c="dimmed" w={70}>
                                    Move level
                                </Text>
                                <Tooltip label="Move left a quarter inch" withinPortal>
                                    <ActionIcon
                                        variant="default"
                                        size="sm"
                                        aria-label="Move level left"
                                        disabled={markerAt <= 0}
                                        onClick={() => moveLevel(-NUDGE_POINTS)}
                                    >
                                        <IconIndentDecrease size={14} />
                                    </ActionIcon>
                                </Tooltip>
                                <Tooltip label="Move right a quarter inch" withinPortal>
                                    <ActionIcon
                                        variant="default"
                                        size="sm"
                                        aria-label="Move level right"
                                        disabled={textAt >= 720}
                                        onClick={() => moveLevel(NUDGE_POINTS)}
                                    >
                                        <IconIndentIncrease size={14} />
                                    </ActionIcon>
                                </Tooltip>
                            </Group>
                        </div>
                    </Stack>
                    </ScrollArea.Autosize>

                    <div className="kvmb-ae-setup-preview-col">
                        <Text size="xs" fw={700} ta="center">
                            Preview
                        </Text>
                        <div className="kvmb-ae-setup-preview-stage">
                            <ListMarkerPreview
                                rows={preview}
                                draft={{
                                    ...style,
                                    indentAt: toInches(markerAt),
                                    textIndent: toInches(textAt),
                                }}
                                textStyle={paragraphStyle}
                            />
                        </div>
                    </div>
                </Group>

                <Group justify="space-between">
                    <Button
                        variant="subtle"
                        onClick={() => {
                            onReset(scope);
                            onClose();
                        }}
                    >
                        Reset level
                    </Button>
                    <Group>
                        <Button variant="default" onClick={onClose}>
                            Cancel
                        </Button>
                        <Button
                            onClick={() => {
                                onApply(
                                    {
                                        ...style,
                                        indentAt: toInches(markerAt),
                                        textIndent: toInches(textAt),
                                    },
                                    scope
                                );
                                onClose();
                            }}
                            leftSection={<IconCheck size={16} />}
                        >
                            Apply
                        </Button>
                    </Group>
                </Group>
            </Stack>
        </Modal>
    );
};
