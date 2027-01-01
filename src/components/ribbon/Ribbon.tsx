// Controls are added to the RibbonItem model in controls.tsx, not to this file.
import React from 'react';
import { ActionIcon, Button, Divider, Loader, Menu, Popover, ScrollArea, Text, Tooltip } from '@mantine/core';
import {
    IconCheck,
    IconChevronDown,
    IconChevronLeft,
    IconChevronRight,
    IconCircleOff,
    IconDots,
} from '@tabler/icons-react';
import type { ContentModelFormatState, DOMSelection } from 'roosterjs-content-model-types';

import { BorderStyleSample } from '../diagrams';
import { ColorPickerPanel } from '../color/ColorPickerPanel';
import { COLOR_PALETTES } from '../../core/editor.constants';
import { RIBBON_TABS } from '../../core/editor.types';
import type {
    RibbonColorItem,
    RibbonComboItem,
    RibbonGallery,
    RibbonMenuItem,
    RibbonContext,
    RibbonItem,
    RibbonMenuItemGroup,
    RibbonTabId,
    RibbonUnderlineItem,
} from '../../core/editor.types';
import { UNDERLINE_STYLES, previewUnderlineColor, underlineSampleStyle } from '../../features/formatting/underlineFormat';
import type { UnderlineStyleKey } from '../../features/formatting/underlineFormat';

interface RibbonProps {
    activeTab: RibbonTabId;
    onTabChange(tab: RibbonTabId): void;
    tabs?: readonly { id: RibbonTabId; label: string }[];
    items: RibbonItem[];
    quickItems: RibbonItem[];
    trailingItems: RibbonItem[];
    overflowItems: RibbonItem[];
    headerStatus?: React.ReactNode;
    formatState: ContentModelFormatState;
    context: RibbonContext | null;
}

const MENU_MAX_HEIGHT = 320;

// One arrow press moves the command row by about a group and a half.
const CMD_SCROLL_STEP = 200;

// Whether the quick row is open, remembered per browser. Open at first: it holds the file buttons.
const QUICK_OPEN_STORAGE_KEY = 'kvmb-ae-quick-open';

const readStoredQuickOpen = (): boolean => {
    try {
        return localStorage.getItem(QUICK_OPEN_STORAGE_KEY) !== 'false';
    } catch {
        return true;
    }
};

const storeQuickOpen = (open: boolean) => {
    try {
        localStorage.setItem(QUICK_OPEN_STORAGE_KEY, String(open));
    } catch {
        // A blocked store only costs the preference, not the control.
    }
};

// Word captions each ribbon cluster below its icons (e.g.
const QUICK_GROUP_LABELS: Record<string, string> = {
    undo: 'Undo/Redo',
    cut: 'Clipboard',
    zoom: 'View',
    importWord: 'Functions',
    htmlSource: 'Functions',
    shortcuts: 'Help',
    findReplace: 'Find',
};

// Same idea for the per-tab command rows (Main, Text, Paragraph, Design, Layout, References,
// Insert, Table, Image).
const COMMAND_GROUP_LABELS: Record<string, string> = {
    copyFormatting: 'Clipboard',
    bold: 'Font',
    font: 'Font',
    textColor: 'Color',
    bulletedList: 'Lists',
    decreaseIndent: 'Indent',
    lineSpacing: 'Spacing',
    alignLeft: 'Align',
    headingLevel: 'Style',
    code: 'Effects',
    insertLink: 'Links & Objects',
    superscript: 'Effects',
    insertTextBox: 'Insert',
    header: 'Header & Footer',
    insertTableFromTableTab: 'Table',
    tableInsert: 'Rows & Columns',
    tableBorders: 'Borders',
    insertImageFromImageTab: 'Insert',
    imageBorderColor: 'Border',
    cropImage: 'Arrange',
    watermark: 'Page Design',
    clearPageDesign: 'Reset',
    tableOfContents: 'Table of Contents',
    insertFootnote: 'Footnotes',
    newComment: 'Comments',
    pageMargins: 'Page Setup',
    insertPageBreak: 'Breaks',
    printLayout: 'View',
    showPageBreaks: 'Show',
};

const splitIntoGroups = (
    items: RibbonItem[],
    labels: Record<string, string>
): { label?: string; items: RibbonItem[] }[] => {
    const groups: RibbonItem[][] = [[]];

    // Controls that carry their own name each stand in a group of their own, divider to divider.
    const named = (item: RibbonItem | undefined) => !!item && item.type != 'separator' && !!item.showLabel;

    for (const item of items) {
        if (item.type == 'separator') {
            groups.push([]);
            continue;
        }

        const group = groups[groups.length - 1];
        if (named(item) && !item.joinPrevious && named(group[group.length - 1])) groups.push([]);
        groups[groups.length - 1].push(item);
    }

    return groups
        .filter((group) => group.length > 0)
        .map((group) => ({ label: labels[group[0].key], items: group }));
};

const btnClass = (item: { accent?: boolean; filled?: boolean }, extra?: string): string =>
    [
        'kvmb-ae-btn',
        extra,
        item.accent && 'kvmb-ae-btn-accent',
        item.filled && 'kvmb-ae-btn-filled',
    ]
        .filter(Boolean)
        .join(' ');

// Import, export, save and generate run long enough to need an answer to "is it doing anything?":
// while isBusy holds, the control spins instead of only greying out.
const isItemBusy = (item: RibbonItem, context: RibbonContext | null): boolean =>
    item.type != 'separator' && !!context && !!item.isBusy?.(context);

const activeMenuKey = (
    item: RibbonMenuItemGroup | RibbonComboItem,
    context: RibbonContext | null,
    formatState: ContentModelFormatState
): string | undefined =>
    (item.type == 'combo'
        ? item.getSelectedKey?.(formatState, context)
        : item.getSelectedKey?.(formatState)) ??
    (item.type == 'menu' && context ? item.getActiveKey?.(context) : undefined);

/** A menu's or field's entries; a field may compute them from the document. */
const itemsOf = (
    item: RibbonMenuItemGroup | RibbonComboItem,
    context: RibbonContext | null
): RibbonMenuItem[] => (item.type == 'combo' && item.getItems?.(context)) || item.items;

const ColorPalette = ({
    item,
    context,
}: {
    item: RibbonColorItem;
    context: RibbonContext | null;
}) => {
    const { colors, clearLabel } = COLOR_PALETTES[item.palette];
    const active = context && item.getActiveColor?.(context)?.toLowerCase();
    const preview = (color: string | null) => context && item.onPreview?.(context, color);

    // The menu unmounts this palette when it closes, possibly mid-hover.
    const previewRef = React.useRef(preview);
    React.useEffect(() => {
        previewRef.current = preview;
    });
    React.useEffect(() => () => void previewRef.current(null), []);

    return (
        <>
            <div className="kvmb-ae-swatches" onMouseLeave={() => preview(null)}>
                {colors.map((color) => (
                    <button
                        key={color.key}
                        type="button"
                        title={color.label}
                        aria-label={color.label}
                        aria-pressed={active == color.color}
                        className="kvmb-ae-swatch"
                        data-selected={active == color.color || undefined}
                        style={{ backgroundColor: color.color }}
                        onMouseEnter={() => preview(color.color)}
                        onClick={() => {
                            preview(null);
                            if (context) item.onPick(context, color.color);
                        }}
                    />
                ))}
            </div>
            <Menu.Divider />
            <Menu.Item
                leftSection={<IconCircleOff size={14} />}
                onClick={() => context && item.onPick(context, '')}
            >
                <Text size="xs">{clearLabel}</Text>
            </Menu.Item>
        </>
    );
};

/** Mantine fixes a menu item's role to "menuitem" after any props, so a toggle's role is set on the element. */
const markAsCheckbox = (node: HTMLButtonElement | null) => node?.setAttribute('role', 'menuitemcheckbox');

const GalleryEntries = ({
    gallery,
    selectedKey,
    checkedKeys,
    disabledKeys,
    onPick,
}: {
    gallery: RibbonGallery;
    selectedKey?: string;
    checkedKeys?: string[];
    disabledKeys?: readonly string[];
    onPick(key: string): void;
}) => (
    <div className="kvmb-ae-gallery">
        {gallery.sections.map((section, index) => (
            <div key={section.label || index} className="kvmb-ae-gallery-section">
                {section.label && <div className="kvmb-ae-gallery-title">{section.label}</div>}
                <div
                    className="kvmb-ae-gallery-grid"
                    data-list={gallery.labels || undefined}
                    style={
                        gallery.labels
                            ? undefined
                            : { gridTemplateColumns: `repeat(${gallery.columns}, max-content)` }
                    }
                >
                    {section.entries.map((entry) => (
                        <Menu.Item
                            key={entry.key}
                            className="kvmb-ae-gallery-item"
                            title={entry.detail ? `${entry.label} — ${entry.detail}` : entry.label}
                            aria-label={entry.detail ? `${entry.label} — ${entry.detail}` : entry.label}
                            disabled={disabledKeys?.includes(entry.key)}
                            data-selected={selectedKey == entry.key || undefined}
                            data-checked={checkedKeys?.includes(entry.key) || undefined}
                            ref={checkedKeys ? markAsCheckbox : undefined}
                            aria-checked={checkedKeys ? checkedKeys.includes(entry.key) : undefined}
                            onClick={() => onPick(entry.key)}
                        >
                            {gallery.labels ? (
                                <>
                                    {entry.thumbnail}
                                    <span className="kvmb-ae-gallery-label">
                                        {entry.label}
                                        {entry.detail && (
                                            <span className="kvmb-ae-gallery-detail">{entry.detail}</span>
                                        )}
                                    </span>
                                    {checkedKeys && (
                                        <span className="kvmb-ae-gallery-check" aria-hidden="true">
                                            {checkedKeys.includes(entry.key) && <IconCheck size={14} />}
                                        </span>
                                    )}
                                </>
                            ) : (
                                entry.thumbnail
                            )}
                        </Menu.Item>
                    ))}
                </div>
            </div>
        ))}
    </div>
);

const menuEntries = (
    item: RibbonMenuItemGroup | RibbonComboItem,
    context: RibbonContext | null,
    selectedKey?: string,
    checkedKeys?: string[]
) =>
    item.type == 'menu' && item.gallery ? (
        <GalleryEntries
            gallery={item.gallery}
            selectedKey={selectedKey}
            checkedKeys={checkedKeys}
            disabledKeys={context ? item.getDisabledKeys?.(context) : undefined}
            onPick={(key) => context && item.onSelect(context, key)}
        />
    ) : (
    itemsOf(item, context).map((menuItem) =>
        menuItem.divider ? (
            <Menu.Divider key={menuItem.key} />
        ) : (
            <Menu.Item
                key={menuItem.key}
                onClick={() => context && item.onSelect(context, menuItem.key)}
                data-selected={selectedKey == menuItem.key || undefined}
                className="kvmb-ae-menu-item"
            >
                {menuItem.lineStyle ? (
                    <BorderStyleSample style={menuItem.lineStyle} label={menuItem.label} showLabel />
                ) : (
                    <Text size="xs" style={menuItem.labelStyle} lineClamp={1}>
                        {menuItem.label}
                    </Text>
                )}
            </Menu.Item>
        )
    ));

const ColorPickerControl = ({
    item,
    context,
    disabled,
}: {
    item: RibbonColorItem;
    context: RibbonContext | null;
    disabled: boolean;
}) => {
    const { colors, clearLabel } = COLOR_PALETTES[item.palette];
    const active = context && item.getActiveColor?.(context)?.toLowerCase();
    const [popoverOpened, setPopoverOpened] = React.useState(false);
    const [resetToken, setResetToken] = React.useState(0);

    const buttonContent = item.showLabel ? (
        <Button
            variant="subtle"
            color="gray"
            size="compact-sm"
            disabled={disabled}
            leftSection={item.icon}
            rightSection={<IconChevronDown size={12} />}
            className="kvmb-ae-labelled"
            onClick={() => setPopoverOpened((o) => !o)}
        >
            {item.label}
        </Button>
    ) : (
        <Tooltip label={item.label} withArrow openDelay={400}>
            <ActionIcon
                variant="subtle"
                color={item.accent ? undefined : 'gray'}
                disabled={disabled}
                className={btnClass(item, 'kvmb-ae-btn-split')}
                aria-label={item.label}
                onClick={() => setPopoverOpened((o) => !o)}
            >
                {item.icon}
                <IconChevronDown size={10} className="kvmb-ae-caret" />
            </ActionIcon>
        </Tooltip>
    );

    return (
        <>
            <Popover
                position="bottom-start"
                shadow="md"
                withArrow={false}
                opened={popoverOpened}
                onChange={(opened) => {
                    setPopoverOpened(opened);
                    if (opened) setResetToken((t) => t + 1);
                    // Kept mounted, so a hovered swatch's preview is cleared here rather than on unmount.
                    else if (context) item.onPreview?.(context, null);
                }}
                keepMounted
            >
                <Popover.Target>{buttonContent}</Popover.Target>
                <Popover.Dropdown onMouseDown={(event) => {
                    const target = event.target as HTMLElement;
                    const isInput = target.tagName === 'INPUT' || target.closest('input');
                    const isButton = target.tagName === 'BUTTON' || target.closest('button');
                    if (!isInput && !isButton) {
                        event.preventDefault();
                    }
                }}>
                    <ColorPickerPanel
                        colors={colors}
                        clearLabel={clearLabel}
                        value={active || ''}
                        resetToken={resetToken}
                        onChange={(color) => {
                            if (context) item.onPick(context, color);
                        }}
                        onPreview={(color) => {
                            if (context) item.onPreview?.(context, color);
                        }}
                        onAfterChange={() => setPopoverOpened(false)}
                        onOpenFullPicker={() => setPopoverOpened(false)}
                        disabled={disabled}
                    />
                </Popover.Dropdown>
            </Popover>
        </>
    );
};

/**
 * A short run of underlined non-breaking spaces — text-decoration draws along a text run's baseline
 * even when it holds no visible glyphs, which is how Word's own style list previews a line without
 * spelling anything out.
 */
const UnderlineSample = ({ style, color }: { style: UnderlineStyleKey; color?: string }) => (
    <span
        aria-hidden="true"
        style={{ ...underlineSampleStyle(style, color || 'currentcolor'), display: 'inline-block', width: 64 }}
    >
        {' '.repeat(14)}
    </span>
);

/**
 * Lets inputs/buttons inside a Mantine Menu/Popover dropdown work normally (focus, click,
 * select-drag) while a stray mousedown elsewhere in the dropdown does not steal focus from the
 * editor's own selection.
 */
const preserveDropdownFocus = (event: React.MouseEvent) => {
    const target = event.target as HTMLElement;
    if (target.tagName != 'INPUT' && target.tagName != 'BUTTON' && !target.closest('input, button')) {
        event.preventDefault();
    }
};

/**
 * The style list, "None", "More Underlines…" and the Underline Color submenu — shared by the split
 * button's own dropdown and by its collapsed overflow-menu entry, so a narrow toolbar gets the same
 * functionality.
 */
const UnderlineMenuContent = ({
    context,
    onCloseMenu,
}: {
    context: RibbonContext | null;
    onCloseMenu?(): void;
}) => {
    const active = context?.underline;

    return (
        <>
            {UNDERLINE_STYLES.map((style) => (
                <Menu.Item
                    key={style.key}
                    className="kvmb-ae-menu-item"
                    data-selected={(active?.active && active.style == style.key) || undefined}
                    title={style.label}
                    onClick={() => context?.applyUnderlineStyle(style.key, active?.color ?? '')}
                >
                    <UnderlineSample style={style.key} color={active?.color} />
                </Menu.Item>
            ))}
            <Menu.Divider />
            <Menu.Item
                className="kvmb-ae-menu-item"
                data-selected={active?.active === false || undefined}
                onClick={() => context?.removeUnderline()}
            >
                <Text size="xs">None</Text>
            </Menu.Item>
            <Menu.Sub>
                <Menu.Sub.Target>
                    <Menu.Sub.Item className="kvmb-ae-menu-item">
                        <Text size="xs">Underline Color</Text>
                    </Menu.Sub.Item>
                </Menu.Sub.Target>
                <Menu.Sub.Dropdown onMouseDown={preserveDropdownFocus}>
                    <ColorPickerPanel
                        colors={COLOR_PALETTES.text.colors}
                        clearLabel="Automatic"
                        // An underline drawn in the text's own colour reads back as 'currentcolor': that is Automatic.
                        value={active?.color && active.color.toLowerCase() != 'currentcolor' ? active.color : ''}
                        onChange={(color) => context?.applyUnderlineColor(color)}
                        onPreview={(color) =>
                            context && previewUnderlineColor(context.editor, color, active?.style ?? 'single')
                        }
                        onAfterChange={onCloseMenu}
                        onOpenFullPicker={onCloseMenu}
                        width={230}
                        autoFocusHex={false}
                    />
                </Menu.Sub.Dropdown>
            </Menu.Sub>
        </>
    );
};

/**
 * Word's underline split button: the "U" applies the last style used (or removes it, if one is
 * already applied), the caret opens the style/color menu — two independent click targets rather
 * than the one-button-opens-a- popover shape the other split controls in this ribbon use.
 */
const UnderlineControl = ({
    item,
    context,
    disabled,
    checked,
}: {
    item: RibbonUnderlineItem;
    context: RibbonContext | null;
    disabled: boolean;
    checked: boolean;
}) => {
    const [menuOpened, setMenuOpened] = React.useState(false);

    return (
        <Tooltip.Group openDelay={400}>
            <div className="kvmb-ae-underline-split" data-checked={checked || undefined}>
                <Tooltip label={item.label} withArrow>
                    <ActionIcon
                        variant={checked ? 'light' : 'subtle'}
                        color={item.accent ? undefined : 'gray'}
                        disabled={disabled}
                        className={btnClass(item, 'kvmb-ae-underline-main')}
                        data-checked={checked || undefined}
                        aria-label={item.label}
                        aria-pressed={checked}
                        onClick={() => context?.toggleUnderline()}
                    >
                        {item.icon}
                    </ActionIcon>
                </Tooltip>
                <Menu
                    shadow="md"
                    position="bottom-start"
                    withinPortal
                    disabled={disabled}
                    opened={menuOpened}
                    onChange={setMenuOpened}
                >
                    <Menu.Target>
                        <Tooltip label="Underline options" withArrow>
                            <ActionIcon
                                variant={checked ? 'light' : 'subtle'}
                                color={item.accent ? undefined : 'gray'}
                                disabled={disabled}
                                className={btnClass(item, 'kvmb-ae-underline-arrow')}
                                data-checked={checked || undefined}
                                aria-label="Underline options"
                            >
                                <IconChevronDown size={10} className="kvmb-ae-caret" />
                            </ActionIcon>
                        </Tooltip>
                    </Menu.Target>
                    <Menu.Dropdown onMouseDown={preserveDropdownFocus}>
                        <UnderlineMenuContent context={context} onCloseMenu={() => setMenuOpened(false)} />
                    </Menu.Dropdown>
                </Menu>
            </div>
        </Tooltip.Group>
    );
};

// Keep ColorSwatches for backward compatibility (now uses ColorPicker internally)
const ColorSwatches = ({
    item,
    context,
    disabled,
}: {
    item: RibbonColorItem;
    context: RibbonContext | null;
    disabled: boolean;
}) => <ColorPickerControl item={item} context={context} disabled={disabled} />;

const DropdownMenu = ({
    item,
    context,
    disabled,
    selectedKey,
    checkedKeys,
}: {
    item: RibbonMenuItemGroup;
    context: RibbonContext | null;
    disabled: boolean;
    selectedKey?: string;
    checkedKeys?: string[];
}) => {
    const menuItems = menuEntries(item, context, selectedKey, checkedKeys);
    const checked = !!context && !!item.isActive?.(context);

    if (item.onMain && !item.showLabel) {
        return (
            <Tooltip.Group openDelay={400}>
                <div className="kvmb-ae-underline-split" data-checked={checked || undefined}>
                    <Tooltip label={item.label} withArrow>
                        <ActionIcon
                            variant={checked ? 'light' : 'subtle'}
                            color={item.accent ? undefined : 'gray'}
                            disabled={disabled}
                            className={btnClass(item, 'kvmb-ae-underline-main')}
                            data-checked={checked || undefined}
                            aria-label={item.label}
                            onClick={() => context && item.onMain?.(context)}
                        >
                            {item.icon}
                        </ActionIcon>
                    </Tooltip>
                    <Menu shadow="md" position="bottom-start" withinPortal disabled={disabled}>
                        <Menu.Target>
                            <Tooltip label={`${item.label} options`} withArrow>
                                <ActionIcon
                                    variant={checked ? 'light' : 'subtle'}
                                    color={item.accent ? undefined : 'gray'}
                                    disabled={disabled}
                                    className={btnClass(item, 'kvmb-ae-underline-arrow')}
                                    data-checked={checked || undefined}
                                    aria-label={`${item.label} options`}
                                >
                                    <IconChevronDown size={10} className="kvmb-ae-caret" />
                                </ActionIcon>
                            </Tooltip>
                        </Menu.Target>
                        <Menu.Dropdown
                            style={item.menuWidth ? { width: item.menuWidth } : undefined}
                            onMouseDown={(event) => event.preventDefault()}
                        >
                            {menuItems}
                        </Menu.Dropdown>
                    </Menu>
                </div>
            </Tooltip.Group>
        );
    }

    return (
        <Menu shadow="md" position="bottom-start" withinPortal disabled={disabled}>
            <Menu.Target>
                {item.showLabel ? (
                    <Button
                        variant={checked ? 'light' : 'subtle'}
                        color="gray"
                        size="compact-sm"
                        disabled={disabled}
                        leftSection={item.icon}
                        rightSection={<IconChevronDown size={12} />}
                        className="kvmb-ae-labelled"
                    >
                        {item.label}
                    </Button>
                ) : (
                    <Tooltip label={item.label} withArrow openDelay={400}>
                        <ActionIcon
                            variant={checked ? 'light' : 'subtle'}
                            color={item.accent ? undefined : 'gray'}
                            disabled={disabled}
                            className={btnClass(item, 'kvmb-ae-btn-split')}
                            aria-label={item.label}
                            data-checked={checked || undefined}
                        >
                            {item.icon}
                            <IconChevronDown size={10} className="kvmb-ae-caret" />
                        </ActionIcon>
                    </Tooltip>
                )}
            </Menu.Target>
            <Menu.Dropdown
                style={item.menuWidth ? { width: item.menuWidth } : undefined}
                onMouseDown={(event) => event.preventDefault()}
            >
                {item.scrollable ? (
                    <ScrollArea.Autosize mah={item.menuMaxHeight ?? MENU_MAX_HEIGHT} type="auto">
                        {menuItems}
                    </ScrollArea.Autosize>
                ) : (
                    menuItems
                )}
            </Menu.Dropdown>
        </Menu>
    );
};

const ComboField = ({
    item,
    context,
    disabled,
    formatState,
}: {
    item: RibbonComboItem;
    context: RibbonContext | null;
    disabled: boolean;
    formatState: ContentModelFormatState;
}) => {
    const value = item.getDisplayValue(formatState, context);
    const selectedKey = item.getSelectedKey?.(formatState, context);
    const [opened, setOpened] = React.useState(false);
    const [focused, setFocused] = React.useState(false);
    const [draft, setDraft] = React.useState<string | null>(null);
    const draftRef = React.useRef<string | null>(null);
    const [highlighted, setHighlighted] = React.useState(-1);
    const itemRefs = React.useRef<(HTMLButtonElement | null)[]>([]);
    const inputRef = React.useRef<HTMLInputElement>(null);
    const selectOnMouseUp = React.useRef(false);
    const savedSelection = React.useRef<DOMSelection | null>(null);

    const options = itemsOf(item, context).filter((entry) => !entry.divider);
    const query = (draft ?? '').trim().toLowerCase();
    const filtering = !!item.searchable && !!query;
    const visible = filtering
        ? options.filter((option) => option.label.toLowerCase().includes(query))
        : options;

    const selectedIndex = visible.findIndex((option) => option.key == selectedKey);
    const activeIndex =
        highlighted >= 0 && highlighted < visible.length
            ? highlighted
            : filtering && visible.length
              ? 0
              : -1;

    React.useEffect(() => {
        if (!opened) return;
        const target = activeIndex >= 0 ? activeIndex : selectedIndex;
        itemRefs.current[target]?.scrollIntoView({ block: 'nearest' });
    }, [opened, activeIndex, selectedIndex]);

    const setTyped = (next: string | null) => {
        draftRef.current = next;
        setDraft(next);
    };

    const commit = (key: string | null, refocusEditor: boolean) => {
        setTyped(null);
        setHighlighted(-1);
        setOpened(false);
        if (key && context) {
            if (savedSelection.current) context.editor.setDOMSelection(savedSelection.current);
            item.onSelect(context, key);
        }
        if (refocusEditor) context?.editor.focus();
    };

    const typedKey = () => {
        const text = (draftRef.current ?? '').trim();
        if (!text) return null;
        const named = options.find((option) => option.label.toLowerCase() == text.toLowerCase());
        return named?.key ?? item.parseCustomValue?.(text, context) ?? null;
    };

    const moveHighlight = (delta: number) => {
        if (!visible.length) return;
        const from = activeIndex >= 0 ? activeIndex : selectedIndex;
        const next = from < 0 ? (delta > 0 ? 0 : visible.length - 1) : from + delta;
        setHighlighted(Math.max(0, Math.min(visible.length - 1, next)));
    };

    const handleKeyDown = (event: React.KeyboardEvent<HTMLInputElement>) => {
        if (event.key == 'ArrowDown' || event.key == 'ArrowUp') {
            event.preventDefault();
            setOpened(true);
            moveHighlight(event.key == 'ArrowDown' ? 1 : -1);
        } else if (event.key == 'Enter') {
            event.preventDefault();
            commit(activeIndex >= 0 ? visible[activeIndex].key : typedKey(), true);
        } else if (event.key == 'Escape') {
            event.preventDefault();
            setTyped(null);
            setHighlighted(-1);
            setOpened(false);
            context?.editor.focus();
        }
    };

    return (
        <Menu
            opened={opened && !disabled}
            onChange={setOpened}
            shadow="md"
            position="bottom-start"
            withinPortal
            trapFocus={false}
            withInitialFocusPlaceholder={false}
            disabled={disabled}
        >
            <Menu.Target>
                <div
                    className="kvmb-ae-combo-box"
                    style={{ width: item.width }}
                    title={item.label}
                    data-focused={focused ? 'true' : undefined}
                    data-disabled={disabled ? 'true' : undefined}
                >
                    <input
                        type="text"
                        inputMode={item.inputMode}
                        role="combobox"
                        aria-expanded={opened}
                        aria-label={item.label}
                        autoComplete="off"
                        spellCheck={false}
                        disabled={disabled}
                        className="kvmb-ae-combo-input"
                        placeholder={item.placeholder}
                        value={draft ?? value}
                        ref={inputRef}
                        onChange={(event) => {
                            const raw = event.target.value;
                            setTyped(item.filterInput ? item.filterInput(raw) : raw);
                            setHighlighted(-1);
                            setOpened(true);
                        }}
                        onKeyDown={handleKeyDown}
                        onFocus={(event) => {
                            setFocused(true);
                            selectOnMouseUp.current = true;
                            savedSelection.current = context?.editor.getDOMSelection() ?? null;
                            event.currentTarget.select();
                        }}
                        onMouseUp={(event) => {
                            if (!selectOnMouseUp.current) return;
                            selectOnMouseUp.current = false;
                            event.preventDefault();
                        }}
                        onBlur={() => {
                            setFocused(false);
                            selectOnMouseUp.current = false;
                            if (draftRef.current != null) commit(typedKey(), false);
                        }}
                        onClick={(event) => {
                            event.stopPropagation();
                            setOpened(true);
                        }}
                    />
                    <button
                        type="button"
                        tabIndex={-1}
                        disabled={disabled}
                        aria-label={item.label + ' options'}
                        className="kvmb-ae-combo-chevron-btn"
                        onMouseDown={(event) => event.preventDefault()}
                        onClick={() => {
                            inputRef.current?.focus();
                            selectOnMouseUp.current = false;
                        }}
                    >
                        <IconChevronDown size={12} />
                    </button>
                </div>
            </Menu.Target>
            <Menu.Dropdown
                style={item.menuWidth ? { width: item.menuWidth } : undefined}
                onMouseDown={(event) => event.preventDefault()}
            >
                <ScrollArea.Autosize mah={MENU_MAX_HEIGHT} type="auto">
                    {visible.length ? (
                        visible.map((option, index) => (
                            <Menu.Item
                                key={option.key}
                                ref={(node: HTMLButtonElement | null) => {
                                    itemRefs.current[index] = node;
                                }}
                                className="kvmb-ae-menu-item"
                                data-selected={option.key == selectedKey || undefined}
                                data-highlighted={index == activeIndex ? 'true' : undefined}
                                onClick={() => commit(option.key, true)}
                            >
                                <Text size="xs" style={option.labelStyle} lineClamp={1}>
                                    {option.label}
                                </Text>
                            </Menu.Item>
                        ))
                    ) : (
                        <Text size="xs" c="dimmed" px={8} py={6}>
                            No matches
                        </Text>
                    )}
                </ScrollArea.Autosize>
            </Menu.Dropdown>
        </Menu>
    );
};

// Exported for the right-click floating toolbar (ContextMenu.tsx), which wants the exact same icon
// buttons without re-implementing busy/disabled/ checked handling.
export const RibbonItemView = ({
    item,
    context,
    formatState,
}: {
    item: RibbonItem;
    context: RibbonContext | null;
    formatState: ContentModelFormatState;
}) => {
    if (item.type == 'separator') {
        return <Divider orientation="vertical" className="kvmb-ae-divider" />;
    }

    const busy = isItemBusy(item, context);
    const disabled =
        busy ||
        !context ||
        !!item.isDisabled?.(formatState) ||
        !!(context && item.isDisabledByContext?.(context)) ||
        !!(context?.readOnly && item.lockedWhenReadOnly);

    if (item.type == 'color') {
        return <ColorSwatches item={item} context={context} disabled={disabled} />;
    }

    if (item.type == 'combo') {
        const field = (
            <ComboField
                item={item}
                context={context}
                disabled={disabled}
                formatState={formatState}
            />
        );

        return item.caption ? (
            <span className="kvmb-ae-combo-captioned" data-disabled={disabled || undefined}>
                <span className="kvmb-ae-combo-caption">{item.caption}</span>
                {field}
            </span>
        ) : (
            field
        );
    }

    if (item.type == 'menu') {
        return (
            <DropdownMenu
                item={item}
                context={context}
                disabled={disabled}
                selectedKey={activeMenuKey(item, context, formatState)}
                checkedKeys={item.getCheckedKeys?.(formatState)}
            />
        );
    }

    if (item.type == 'underline') {
        return (
            <UnderlineControl
                item={item}
                context={context}
                disabled={disabled}
                checked={!!item.isChecked?.(formatState)}
            />
        );
    }

    const checked = !!item.isChecked?.(formatState) || (!!context && !!item.isActive?.(context));
    const icon = checked ? (item.activeIcon ?? item.icon) : item.icon;
    const label = checked ? (item.activeLabel ?? item.label) : item.label;

    if (item.showLabel) {
        return (
            <Button
                variant={checked || item.danger ? 'light' : 'subtle'}
                color={item.danger ? 'red' : 'gray'}
                size="compact-sm"
                disabled={disabled}
                loading={busy}
                leftSection={icon}
                className="kvmb-ae-labelled"
                data-danger={item.danger || undefined}
                aria-label={label}
                aria-pressed={item.isActive || item.isChecked ? checked : undefined}
                onClick={() => context && item.onClick(context)}
            >
                {label}
            </Button>
        );
    }

    return (
        <Tooltip
            label={busy ? (item.busyLabel ?? `${item.label}…`) : item.label}
            opened={busy && item.busyLabel ? true : undefined}
            color={busy && item.busyLabel ? 'var(--mantine-primary-color-filled)' : undefined}
            // The "being generated" notice always hangs below the button, never flipped above it.
            position={busy && item.busyLabel ? 'bottom' : undefined}
            middlewares={busy && item.busyLabel ? { flip: false, shift: true } : undefined}
            withArrow
            openDelay={400}
        >
            <ActionIcon
                variant={checked || item.danger || item.filledWhenActive ? 'light' : 'subtle'}
                color={item.danger ? 'red' : item.accent ? undefined : 'gray'}
                disabled={disabled}
                loading={busy}
                loaderProps={{ size: 16 }}
                className={btnClass(item, item.filledWhenActive && checked ? 'kvmb-ae-btn-filled' : undefined)}
                data-checked={checked || undefined}
                data-light-icon={item.filledWhenActive || undefined}
                data-danger={item.danger || undefined}
                aria-label={item.label}
                aria-pressed={checked}
                aria-busy={busy || undefined}
                onClick={() => context && item.onClick(context)}
            >
                {icon}
            </ActionIcon>
        </Tooltip>
    );
};

// Exported for the right-click menu (ContextMenu.tsx), which lists its entries the same way the
// ribbon's own "…" overflow menu does.
export const OverflowEntry = ({
    item,
    context,
    formatState,
}: {
    item: RibbonItem;
    context: RibbonContext | null;
    formatState: ContentModelFormatState;
}) => {
    if (item.type == 'separator') {
        return <Menu.Divider />;
    }

    const busy = isItemBusy(item, context);
    const disabled =
        busy ||
        !context ||
        !!item.isDisabled?.(formatState) ||
        !!(context && item.isDisabledByContext?.(context)) ||
        !!(context?.readOnly && item.lockedWhenReadOnly);
    const label = (
        <Text size="xs" lineClamp={1}>
            {item.label}
        </Text>
    );
    const checked = !!item.isChecked?.(formatState) || (!!context && !!item.isActive?.(context));
    const icon = busy ? (
        <Loader size={14} color="var(--mantine-primary-color-filled)" />
    ) : checked ? (
        (item.activeIcon ?? item.icon)
    ) : (
        item.icon
    );

    if (item.type == 'button' || disabled) {
        return (
            <Menu.Item
                leftSection={icon}
                disabled={disabled}
                data-selected={item.isChecked?.(formatState) || undefined}
                className="kvmb-ae-menu-item"
                onClick={() => context && item.type == 'button' && item.onClick(context)}
            >
                {label}
            </Menu.Item>
        );
    }

    if (item.type == 'underline') {
        return (
            <Menu.Sub>
                <Menu.Sub.Target>
                    <Menu.Sub.Item leftSection={icon}>{label}</Menu.Sub.Item>
                </Menu.Sub.Target>
                <Menu.Sub.Dropdown onMouseDown={(event) => event.preventDefault()}>
                    <UnderlineMenuContent context={context} />
                </Menu.Sub.Dropdown>
            </Menu.Sub>
        );
    }

    return (
        <Menu.Sub>
            <Menu.Sub.Target>
                <Menu.Sub.Item leftSection={icon}>{label}</Menu.Sub.Item>
            </Menu.Sub.Target>
            <Menu.Sub.Dropdown
                style={'menuWidth' in item && item.menuWidth ? { width: item.menuWidth } : undefined}
                onMouseDown={(event) => event.preventDefault()}
            >
                {item.type == 'color' ? (
                    <ColorPalette item={item} context={context} />
                ) : item.type == 'combo' || item.scrollable ? (
                    <ScrollArea.Autosize
                        mah={(item.type == 'menu' && item.menuMaxHeight) || MENU_MAX_HEIGHT}
                        type="auto"
                    >
                        {menuEntries(
                            item,
                            context,
                            activeMenuKey(item, context, formatState),
                            item.type == 'menu' ? item.getCheckedKeys?.(formatState) : undefined
                        )}
                    </ScrollArea.Autosize>
                ) : (
                    menuEntries(
                        item,
                        context,
                        activeMenuKey(item, context, formatState),
                        item.type == 'menu' ? item.getCheckedKeys?.(formatState) : undefined
                    )
                )}
            </Menu.Sub.Dropdown>
        </Menu.Sub>
    );
};

const OverflowMenu = ({
    items,
    context,
    formatState,
}: {
    items: RibbonItem[];
    context: RibbonContext | null;
    formatState: ContentModelFormatState;
}) => (
    <Menu shadow="md" position="bottom-end" withinPortal>
        <Menu.Target>
            <Tooltip label="More commands" withArrow openDelay={400}>
                <ActionIcon
                    variant="subtle"
                    color="gray"
                    className="kvmb-ae-btn"
                    aria-label="More commands"
                >
                    <IconDots size={18} />
                </ActionIcon>
            </Tooltip>
        </Menu.Target>
        <Menu.Dropdown
            className="kvmb-ae-overflow-dropdown"
            onMouseDown={(event) => event.preventDefault()}
        >
            <ScrollArea.Autosize mah={MENU_MAX_HEIGHT} type="auto">
                {items.map((item) => (
                    <OverflowEntry
                        key={item.key}
                        item={item}
                        context={context}
                        formatState={formatState}
                    />
                ))}
            </ScrollArea.Autosize>
        </Menu.Dropdown>
    </Menu>
);

export const Ribbon = ({
    activeTab,
    onTabChange,
    tabs = RIBBON_TABS,
    items,
    quickItems,
    trailingItems,
    overflowItems,
    headerStatus,
    formatState,
    context,
}: RibbonProps) => {
    const [quickOpen, setQuickOpen] = React.useState(readStoredQuickOpen);

    const toggleQuick = () => {
        setQuickOpen((open) => {
            storeQuickOpen(!open);
            return !open;
        });
    };

    const commandGroups = splitIntoGroups(items, COMMAND_GROUP_LABELS);

    const cmdTrackRef = React.useRef<HTMLDivElement>(null);
    const [cmdScroll, setCmdScroll] = React.useState({ left: false, right: false });

    const updateCmdScroll = React.useCallback(() => {
        const el = cmdTrackRef.current;
        if (!el) return;

        const { scrollLeft, scrollWidth, clientWidth } = el;
        const left = scrollLeft > 1;
        const right = scrollLeft + clientWidth < scrollWidth - 1;

        setCmdScroll((current) =>
            current.left == left && current.right == right ? current : { left, right }
        );
    }, []);

    React.useEffect(() => {
        const el = cmdTrackRef.current;
        if (!el) return;

        updateCmdScroll();
        el.addEventListener('scroll', updateCmdScroll, { passive: true });
        const observer = new ResizeObserver(updateCmdScroll);
        observer.observe(el);
        for (const child of Array.from(el.children)) observer.observe(child);

        return () => {
            el.removeEventListener('scroll', updateCmdScroll);
            observer.disconnect();
        };
    }, [updateCmdScroll, activeTab, items]);

    const scrollCommands = (direction: -1 | 1) =>
        cmdTrackRef.current?.scrollBy({ left: direction * CMD_SCROLL_STEP, behavior: 'smooth' });

    const cmdOverflowing = cmdScroll.left || cmdScroll.right;

    return (
        <div
            className="kvmb-ae-ribbon"
            onMouseDown={(event) => {
                const target = event.target instanceof Element ? event.target : null;
                if (!target?.closest('input, textarea')) event.preventDefault();
            }}
        >
            <div className="kvmb-ae-tabs" role="tablist">
                {tabs.map((tab) => (
                    <button
                        key={tab.id}
                        type="button"
                        role="tab"
                        aria-selected={activeTab == tab.id}
                        className={`kvmb-ae-tab${activeTab == tab.id ? ' kvmb-ae-tab-active' : ''}`}
                        onClick={() => onTabChange(tab.id)}
                    >
                        {tab.label}
                    </button>
                ))}

                {(quickItems.length > 0 || headerStatus) && (
                    <div
                        className={`kvmb-ae-quick${headerStatus ? ' kvmb-ae-quick-has-status' : ''}`}
                        role="toolbar"
                        aria-label="Quick access controls"
                    >
                        {headerStatus && (
                            <div className="kvmb-ae-quick-status">{headerStatus}</div>
                        )}
                        {quickOpen &&
                            splitIntoGroups(quickItems, QUICK_GROUP_LABELS).map((group, index) => (
                                <div
                                    className="kvmb-ae-quick-group"
                                    key={group.items[0]?.key ?? index}
                                >
                                    <div className="kvmb-ae-quick-group-items">
                                        {group.items.map((item) => (
                                            <RibbonItemView
                                                key={item.key}
                                                item={item}
                                                context={context}
                                                formatState={formatState}
                                            />
                                        ))}
                                    </div>
                                </div>
                            ))}
                        {quickItems.length > 0 && (
                            <Tooltip
                                label={quickOpen ? 'Hide quick controls' : 'Show quick controls'}
                                withinPortal
                            >
                                <button
                                    type="button"
                                    className="kvmb-ae-quick-toggle"
                                    aria-label={
                                        quickOpen ? 'Hide quick controls' : 'Show quick controls'
                                    }
                                    aria-expanded={quickOpen}
                                    onClick={toggleQuick}
                                >
                                    {quickOpen ? (
                                        <IconChevronRight size={16} />
                                    ) : (
                                        <IconChevronLeft size={16} />
                                    )}
                                </button>
                            </Tooltip>
                        )}
                    </div>
                )}
            </div>

            <div
                className="kvmb-ae-commands"
                role="toolbar"
                aria-label="Formatting controls"
            >
                <div
                    className={`kvmb-ae-cmd-scroll${
                        cmdOverflowing ? ' kvmb-ae-cmd-scroll-overflowing' : ''
                    }`}
                >
                    {cmdScroll.left && (
                        <button
                            type="button"
                            className="kvmb-ae-cmd-arrow kvmb-ae-cmd-arrow-left"
                            aria-label="Scroll controls left"
                            onClick={() => scrollCommands(-1)}
                        >
                            <IconChevronLeft size={16} />
                        </button>
                    )}

                    <div className="kvmb-ae-cmd-track" ref={cmdTrackRef}>
                        {commandGroups.map((group, index) => (
                            <div className="kvmb-ae-cmd-group" key={group.items[0]?.key ?? index}>
                                <div className="kvmb-ae-cmd-group-items">
                                    {group.items.map((item) => (
                                        <RibbonItemView
                                            key={item.key}
                                            item={item}
                                            context={context}
                                            formatState={formatState}
                                        />
                                    ))}
                                </div>
                            </div>
                        ))}
                    </div>

                    {cmdScroll.right && (
                        <button
                            type="button"
                            className="kvmb-ae-cmd-arrow kvmb-ae-cmd-arrow-right"
                            aria-label="Scroll controls right"
                            onClick={() => scrollCommands(1)}
                        >
                            <IconChevronRight size={16} />
                        </button>
                    )}
                </div>

                <div className="kvmb-ae-overflow">
                    {trailingItems.map((item) => (
                        <RibbonItemView
                            key={item.key}
                            item={item}
                            context={context}
                            formatState={formatState}
                        />
                    ))}

                    {overflowItems.length > 0 && (
                        <OverflowMenu
                            items={overflowItems}
                            context={context}
                            formatState={formatState}
                        />
                    )}
                </div>
            </div>
        </div>
    );
};
