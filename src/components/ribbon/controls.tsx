import {
    IconAlignBoxCenterMiddle,
    IconAlignBoxLeftMiddle,
    IconAlignCenter,
    IconAlignJustified,
    IconAlignLeft,
    IconAlignRight,
    IconArrowBackUp,
    IconArrowBarDown,
    IconArrowBarUp,
    IconArrowForwardUp,
    IconArrowsMove,
    IconArrowsJoin,
    IconArrowsSplit,
    IconArticle,
    IconBlockquote,
    IconBold,
    IconBorderAll,
    IconBorderOuter,
    IconBorderStyle2,
    IconBoxMargin,
    IconColorPicker,
    IconCaretDownFilled,
    IconCaretUpFilled,
    IconClearFormatting,
    IconClipboard,
    IconClipboardText,
    IconCode,
    IconCopy,
    IconCrop,
    IconCut,
    IconDimensions,
    IconFile,
    IconFileExport,
    IconDownload,
    IconFileTypeDocx,
    IconFileOrientation,
    IconFlipHorizontal,
    IconHeading,
    IconHighlight,
    IconIndentDecrease,
    IconIndentIncrease,
    IconItalic,
    IconKeyboard,
    IconLayoutBottombar,
    IconLayoutNavbar,
    IconLetterCase,
    IconLetterSpacing,
    IconLineDashed,
    IconLineHeight,
    IconLink,
    IconList,
    IconListLetters,
    IconListNumbers,
    IconListSearch,
    IconListTree,
    IconMaximize,
    IconMinimize,
    IconMessagePlus,
    IconMoon,
    IconNumber123,
    IconNumbers,
    IconPageBreak,
    IconPaint,
    IconPaintFilled,
    IconPalette,
    IconPhotoCancel,
    IconPhotoEdit,
    IconPhotoPlus,
    IconRotate,
    IconRubberStamp,
    IconRulerMeasure,
    IconSearch,
    IconShadow,
    IconSquareX,
    IconStrikethrough,
    IconSubscript,
    IconSuperscript,
    IconTable,
    IconTableMinus,
    IconTableOptions,
    IconTablePlus,
    IconTextCaption,
    IconTextWrap,
    IconTextDecrease,
    IconTextDirectionLtr,
    IconTextDirectionRtl,
    IconTextIncrease,
    IconTextSize,
    IconTypography,
    IconUnderline,
    IconUnlink,
    IconVariable,
    IconVariablePlus,
    IconZoomIn,
} from '@tabler/icons-react';
import { paste } from 'roosterjs-content-model-core';
import {
    changeCapitalization,
    changeFontSize,
    changeImage,
    clearFormat,
    editTable,
    getFormatState,
    insertImage,
    removeLink,
    setAlignment,
    setBackgroundColor,
    setDirection,
    setFontName,
    setFontSize,
    setHeadingLevel,
    setImageBorder,
    setImageBoxShadow,
    setIndentation,
    setListStyle,
    setParagraphMargin,
    setSpacing,
    setTableCellShade,
    setTextColor,
    toggleBlockQuote,
    toggleBold,
    toggleBullet,
    toggleCode,
    toggleItalic,
    toggleStrikethrough,
    toggleSubscript,
    toggleSuperscript,
} from 'roosterjs-content-model-api';
import type {
    ContentModelFormatState,
    IEditor,
    PasteType,
    TableOperation,
} from 'roosterjs-content-model-types';

import {
    BORDER_STYLES,
    BULLET_LIST_STYLES,
    bulletGlyph,
    CAPITALIZATION_OPTIONS,
    FONTS,
    FONT_MENU_ITEMS,
    FONT_SIZE_MENU_ITEMS,
    HEADING_OPTIONS,
    IMAGE_BORDER_WIDTH_ITEMS,
    IMAGE_SHADOWS,
    LINE_SPACING_MENU_ITEMS,
    MULTILEVEL_LIST_STYLES,
    NORMAL_LINE_HEIGHT,
    PARAGRAPH_SPACING_MENU_ITEMS,
    NUMBERED_LIST_STYLES,
    ZOOM_OPTIONS,
    findClosestSpacing,
    lineSpacingLabel,
    paragraphSpacingPoints,
} from '../../core/editor.constants';
import { continueNumbering, setListStart, toggleNumberedList } from '../../features/numbering/listContinuation';
import { getMultilevelNumbering, setMultilevelNumbering } from '../../features/numbering/multilevelNumbering';
import { nudgeListLevelIndent } from '../../features/numbering/listLevelStyle';
import {
    LONGEST_PAPER_SIDE,
    MARGIN_PRESETS,
    MARGIN_PRESET_LABELS,
    PAGE_SIZES,
    describePageSize,
    findMarginPreset,
    formatLength,
} from '../../features/pagination/pageGeometry';
import type { MeasurementUnit } from '../../features/pagination/pageGeometry';
import { PAGES_FIELD, PAGE_FIELD, hasRunningContent, runningHtmlAt, runningHtmls } from '../../features/header-footer/headerFooter';
import type { HeaderFooterState, RunningSlot } from '../../features/header-footer/headerFooter';
import { REMOVALS, confirmRemoval } from '../dialogs/confirmRemoval';
import { confirmOrientationChange } from '../dialogs/confirmOrientation';
import type { PageOrientation } from '../dialogs/confirmOrientation';
import {
    NO_PAGE_BORDER,
    WATERMARK_PRESETS,
    createWatermarkRule,
    hasPageBorder,
    hasWatermarks,
    matchWatermarkPreset,
    resolvePageWatermark,
    watermarkFromPreset,
} from '../../features/page-design/pageDesign';
import type { ReactNode } from 'react';

import { separator } from '../../core/editor.types';
import { ROW_ADDING_KEYS, isTableRowLocked } from '../../features/tables/tableRowLock';
import {
    BorderWidthThumb,
    CasePictogram,
    BulletPictogram,
    ImagePictogram,
    MarginPictogram,
    PagePictogram,
    PageNumberPictogram,
    PageSizePictogram,
    RunningPictogram,
    ShadowThumb,
    TablePictogram,
    TableStyleThumb,
} from '../diagrams';
import type {
    CaseKind,
    ImagePictogramKind,
    NumberAlign,
    NumberStyle,
    PictogramKind,
    RunningBand,
    RunningKind,
} from '../diagrams';
import {
    TABLE_STYLE_GROUPS,
    findTableStyle,
    findTableStyleKey,
    formatTableStyle,
} from '../../features/tables/tableStyles';

import type {
    HtmlExportKind,
    RibbonContext,
    RibbonGallery,
    RibbonItem,
    RibbonMenuItem,
    RibbonTabId,
} from '../../core/editor.types';
import { compressImage } from '../../features/images/compressImage';
import { redoStep, undoStep } from '../../features/history/undoHistory';
import { alsoFormatVariables, steppedFontSize, toggleWithVariables } from '../../features/variables/variableFormat';
import { previewColor, previewPageColor } from '../../features/selection/selectionPreview';
import {
    CHARACTER_SPACING_MENU_ITEMS,
    characterSpacingDisplay,
    characterSpacingKey,
    characterSpacingValue,
    parseCharacterSpacing,
    setCharacterSpacing,
} from '../../features/formatting/characterSpacing';

/** Whether the header or footer that Remove would clear (the one printed on its target page) holds anything. */
const onRunningTarget = (ctx: RibbonContext, slot: RunningSlot) =>
    hasRunningContent(runningHtmlAt(ctx.headerFooter, slot, ctx.runningTargetPage(slot), ctx.pageCount));

const hasPageNumbers = (state: HeaderFooterState) =>
    runningHtmls(state).some((html) => html.includes(PAGE_FIELD) || html.includes(PAGES_FIELD));

const ICON = 16;
const runNativeCommand = (editor: IEditor, command: 'cut' | 'copy') => {
    editor.focus();
    editor.getDocument().execCommand(command);
};

const toDataUri = (file: File): Promise<string | undefined> =>
    new Promise((resolve) => {
        const reader = new FileReader();

        reader.onload = () => resolve(typeof reader.result == 'string' ? reader.result : undefined);
        reader.onerror = () => resolve(undefined);
        reader.readAsDataURL(file);
    });

// Read clipboard via async API since there's no paste event available.
const pasteFromClipboard = async (editor: IEditor, pasteType: PasteType) => {
    if (!navigator.clipboard?.read) return;

    const types: string[] = [];
    let html: string | null = null;
    let text = '';
    let image: File | null = null;

    try {
        for (const item of await navigator.clipboard.read()) {
            for (const type of item.types) {
                types.push(type);

                if (type == 'text/plain') {
                    text = await (await item.getType(type)).text();
                } else if (type == 'text/html') {
                    html = (await (await item.getType(type)).text()) || null;
                } else if (type.indexOf('image/') == 0) {
                    image = await compressImage(new File([await item.getType(type)], 'image', { type }));
                }
            }
        }
    } catch {
        return;
    }

    const imageDataUri = image ? ((await toDataUri(image)) ?? null) : null;

    if (editor.isDisposed() || (!html && !text && !image)) return;

    editor.focus();
    paste(
        editor,
        {
            types,
            text,
            rawHtml: html,
            image,
            imageDataUri,
            files: image ? [image] : [],
            customValues: {},
        },
        pasteType
    );
};

const pickImageFiles = (editor: IEditor, handler: (file: File) => void, multiple: boolean) => {
    const doc = editor.getDocument();
    const input = doc.createElement('input');

    input.type = 'file';
    input.accept = 'image/*';
    input.multiple = multiple;
    input.style.display = 'none';
    doc.body.appendChild(input);

    input.addEventListener('change', () => {
        const files = Array.from(input.files ?? []);

        input.remove();
        // Large photos are shrunk first, so the template does not carry multi-megabyte pictures.
        // Shrunk together, inserted in the order they were picked.
        void Promise.all(files.map((file) => compressImage(file).catch(() => file))).then((pictures) => {
            if (!editor.isDisposed()) pictures.forEach(handler);
        });
    });

    input.click();
};

const historyItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'undo',
        label: 'Undo',
        icon: <IconArrowBackUp size={ICON} />,
        isDisabled: (state) => !state.canUndo,
        onClick: ({ editor }) => undoStep(editor),
    },
    {
        type: 'button',
        key: 'redo',
        label: 'Redo',
        icon: <IconArrowForwardUp size={ICON} />,
        isDisabled: (state) => !state.canRedo,
        onClick: ({ editor }) => redoStep(editor),
    },
];

const clipboardItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'cut',
        label: 'Cut',
        icon: <IconCut size={ICON} />,
        onClick: ({ editor }) => runNativeCommand(editor, 'cut'),
    },
    {
        type: 'button',
        key: 'copy',
        label: 'Copy',
        icon: <IconCopy size={ICON} />,
        onClick: ({ editor }) => runNativeCommand(editor, 'copy'),
    },
    {
        type: 'button',
        key: 'paste',
        label: 'Paste',
        icon: <IconClipboard size={ICON} />,
        onClick: ({ editor }) => {
            void pasteFromClipboard(editor, 'normal');
        },
    },
    {
        type: 'menu',
        key: 'pasteSpecial',
        label: 'Paste special',
        icon: <IconClipboardText size={ICON} />,
        items: [
            { key: 'normal', label: 'Keep source formatting' },
            { key: 'mergeFormat', label: 'Merge formatting' },
            { key: 'asPlainText', label: 'Keep text only' },
            { key: 'asImage', label: 'Paste as image' },
            { key: 'asMarkdown', label: 'Paste as markdown' },
        ],
        onSelect: ({ editor }, key) => {
            void pasteFromClipboard(editor, key as PasteType);
        },
    },
];

// Copied once, then pasted onto as many selections as the author likes.
const copyFormattingItem: RibbonItem = {
    type: 'button',
    key: 'copyFormatting',
    label: 'Copy formatting (from the text at the cursor)',
    icon: <IconColorPicker size={ICON} />,
    onClick: (ctx) => {
        ctx.copyFormatting();
        ctx.editor.focus();
    },
};

const pasteFormattingItem: RibbonItem = {
    type: 'button',
    key: 'pasteFormatting',
    label: 'Paste formatting (onto the selected text)',
    icon: <IconPaintFilled size={ICON} />,
    isDisabledByContext: (ctx) => !ctx.hasCopiedFormatting,
    onClick: (ctx) => {
        ctx.pasteFormatting();
        ctx.editor.focus();
    },
};

const variablesPanelItem: RibbonItem = {
    type: 'button',
    key: 'variablesPanel',
    label: 'Variables',
    icon: <IconVariablePlus size={ICON} />,
    isActive: (ctx) => ctx.isVariablesPanelOpen,
    onClick: (ctx) => ctx.toggleVariablesPanel(),
};

const highlightVariableItem: RibbonItem = {
    type: 'button',
    key: 'highlightVariable',
    label: 'Highlight Variable',
    icon: <IconVariable size={ICON} />,
    filledWhenActive: true,
    isActive: (ctx) => ctx.showVariableHighlight,
    onClick: (ctx) => ctx.toggleVariableHighlight(),
};

const findItem: RibbonItem = {
    type: 'button',
    key: 'findReplace',
    label: 'Find and replace',
    icon: <IconSearch size={ICON} />,
    onClick: ({ dialogs }) => dialogs.findReplace(),
};

const viewItems: RibbonItem[] = [
    {
        type: 'menu',
        key: 'zoom',
        label: 'Zoom',
        icon: <IconZoomIn size={ICON} />,
        items: ZOOM_OPTIONS,
        onSelect: (ctx, key) => {
            if (key == 'fitPage' || key == 'fitWidth') {
                ctx.fitZoom(key == 'fitPage' ? 'page' : 'width');
            } else {
                ctx.setZoom(+key);
            }
        },
        getActiveKey: (ctx) => String(ctx.zoom),
    },
    {
        type: 'button',
        key: 'darkMode',
        label: 'Dark mode',
        icon: <IconMoon size={ICON} />,
        isChecked: (state) => !!state.isDarkMode,
        onClick: (ctx) => ctx.toggleDarkMode(),
    },
    {
        type: 'button',
        key: 'fullscreen',
        label: 'Full screen',
        icon: <IconMaximize size={ICON} />,
        activeIcon: <IconMinimize size={ICON} />,
        isActive: (ctx) => ctx.isFullscreen,
        onClick: (ctx) => ctx.toggleFullscreen(),
    },
    {
        type: 'button',
        key: 'htmlSource',
        label: 'HTML source',
        icon: <IconCode size={ICON} />,
        onClick: ({ dialogs }) => dialogs.htmlSource(),
    },
    {
        type: 'button',
        key: 'importWord',
        lockedWhenReadOnly: true,
        label: 'Import Word (.docx)',
        icon: <IconDownload size={ICON} />,
        accent: true,
        filled: true,
        isBusy: (ctx) => ctx.isImportingWord,
        onClick: (ctx) => ctx.importWord(),
    },
    {
        type: 'button',
        key: 'exportWord',
        label: 'Export Word (.docx)',
        icon: <IconFileTypeDocx size={ICON} color="var(--mantine-color-blue-6)" />,
        accent: true,
        isBusy: (ctx) => ctx.isExportingWord,
        busyLabel: 'Word document is being generated, please wait…',
        onClick: (ctx) => ctx.exportWord(),
    },
    {
        type: 'menu',
        key: 'exportHtml',
        label: 'Export HTML',
        icon: <IconFileExport size={ICON} />,
        accent: true,
        items: [
            { key: 'complete', label: 'Complete document' },
            { key: 'canonical', label: 'Canonical export' },
            { key: 'document', label: 'Content only' },
        ],
        menuWidth: 200,
        onSelect: (ctx, key) => ctx.exportHtml(key as HtmlExportKind),
    },
    {
        type: 'button',
        key: 'shortcuts',
        label: 'Keyboard shortcuts',
        icon: <IconKeyboard size={ICON} />,
        onClick: ({ dialogs }) => dialogs.shortcuts(),
    },
];

// Throws on typo at module load.
const pickFrom = (source: RibbonItem[], ...keys: string[]): RibbonItem[] =>
    keys.map((key) => {
        const item = source.find((candidate) => candidate.type != 'separator' && candidate.key == key);

        if (!item) throw new Error(`Unknown ribbon item "${key}"`);

        return item;
    });

const primaryFamily = (fontName?: string) =>
    (fontName ?? '').split(',')[0].replace(/["']/g, '').trim();

const matchFontFamily = (fontName?: string) => {
    const primary = primaryFamily(fontName).toLowerCase();

    return primary
        ? FONTS.find((font) => primaryFamily(font.family).toLowerCase() == primary)?.family
        : undefined;
};

// Edit this list to put a control back in the quick-items row.
const HIDDEN_QUICK_KEYS = new Set([
    'exportHtml',
    'cut',
    'copy',
    'paste',
    'pasteSpecial',
    'copyFormatting',
    'pasteFormatting',
    'quick-2',
    'darkMode',
]);

const fontDisplayName = (fontName?: string) => {
    const primary = primaryFamily(fontName);
    if (!primary) return '';

    const known = FONTS.find(
        (font) => primaryFamily(font.family).toLowerCase() == primary.toLowerCase()
    );

    return known?.name ?? primary;
};

const fontSizeDisplay = (fontSize?: string) => (fontSize ?? '').replace(/pt$/i, '').trim();

/** A menu of commands as rows of picture and label; each inner list is a group set off by a rule. */
const pictureRows = (groups: [string, string, ReactNode][][]): RibbonGallery => ({
    columns: 1,
    labels: true,
    sections: groups.map((entries) => ({
        label: '',
        entries: entries.map(([key, label, thumbnail]) => ({ key, label, thumbnail })),
    })),
});

const pictureList = (groups: [PictogramKind, string][][]): RibbonGallery =>
    pictureRows(
        groups.map((entries) =>
            entries.map(([key, label]): [string, string, ReactNode] => [
                key,
                label,
                <TablePictogram kind={key} />,
            ])
        )
    );

const runningPictures = (band: RunningBand, groups: [RunningKind, string][][]): RibbonGallery =>
    pictureRows(
        groups.map((entries) =>
            entries.map(([kind, label]): [string, string, ReactNode] => [
                kind,
                label,
                <RunningPictogram band={band} kind={kind} />,
            ])
        )
    );

/** A page-number choice is keyed "place:align:style", so its picture is read from the key. */
const pageNumberRow = (key: string, label: string): [string, string, ReactNode] => {
    const [place, align, style] = key.split(':');

    return [
        key,
        label,
        key == 'remove' || key == 'format' ? (
            <PageNumberPictogram place="footer" align="center" style={key} />
        ) : (
            <PageNumberPictogram
                place={place as RunningBand}
                align={align as NumberAlign}
                style={style as NumberStyle}
            />
        ),
    ];
};

const imagePictures = (entries: [ImagePictogramKind, string, string][]): RibbonGallery =>
    pictureRows([
        entries.map(([kind, key, label]): [string, string, ReactNode] => [
            key,
            label,
            <ImagePictogram kind={kind} />,
        ]),
    ]);

const CASE_EXAMPLES: Record<string, string> = {
    sentence: 'The quick brown fox',
    lowerCase: 'the quick brown fox',
    upperCase: 'THE QUICK BROWN FOX',
    capitalize: 'The Quick Brown Fox',
};

const CAPITALIZATION_GALLERY: RibbonGallery = {
    columns: 1,
    labels: true,
    sections: [
        {
            label: '',
            entries: CAPITALIZATION_OPTIONS.map((option) => ({
                key: option.key,
                label: option.label,
                detail: CASE_EXAMPLES[option.key],
                thumbnail: <CasePictogram kind={option.key as CaseKind} />,
            })),
        },
    ],
};

const textItems: RibbonItem[] = [
    copyFormattingItem,
    pasteFormattingItem,
    separator('text-1'),
    {
        type: 'button',
        key: 'bold',
        label: 'Bold',
        icon: <IconBold size={ICON} />,
        isChecked: (state) => !!state.isBold,
        onClick: (ctx) =>
            toggleWithVariables(ctx.editor, 'boldVariable', () => toggleBold(ctx.editor), 'fontWeight', (state) => !!state.isBold),
    },
    {
        type: 'button',
        key: 'italic',
        label: 'Italic',
        icon: <IconItalic size={ICON} />,
        isChecked: (state) => !!state.isItalic,
        onClick: (ctx) =>
            toggleWithVariables(ctx.editor, 'italicVariable', () => toggleItalic(ctx.editor), 'italic', (state) => !!state.isItalic),
    },
    {
        type: 'underline',
        key: 'underline',
        label: 'Underline',
        icon: <IconUnderline size={ICON} />,
        isChecked: (state) => !!state.isUnderline,
    },
    separator('text-2'),
    {
        type: 'combo',
        key: 'font',
        label: 'Font',
        icon: <IconTypography size={ICON} />,
        items: FONT_MENU_ITEMS,
        width: 126,
        menuWidth: 230,
        placeholder: 'Font',
        searchable: true,
        getDisplayValue: (state) => fontDisplayName(state.fontName),
        getSelectedKey: (state) => matchFontFamily(state.fontName) ?? state.fontName,
        onSelect: (ctx, key) =>
            alsoFormatVariables(ctx.editor, 'fontNameVariable', () => setFontName(ctx.editor, key), () => ({ fontFamily: key })),
        filterInput: (input) => input.replace(/[0-9]/g, ''),
        parseCustomValue: (input) => {
            const trimmed = input.trim();
            if (!trimmed) return null;
            const known = FONTS.find(
                (f) =>
                    f.name.toLowerCase() === trimmed.toLowerCase() ||
                    primaryFamily(f.family).toLowerCase() === trimmed.toLowerCase()
            );
            if (known) return known.family;
            return `'${trimmed}', sans-serif`;
        },
    },
    {
        type: 'combo',
        key: 'fontSize',
        label: 'Font size',
        icon: <IconTextSize size={ICON} />,
        items: FONT_SIZE_MENU_ITEMS,
        width: 64,
        menuWidth: 110,
        placeholder: 'Size',
        getDisplayValue: (state) => fontSizeDisplay(state.fontSize),
        getSelectedKey: (state) => state.fontSize,
        onSelect: (ctx, key) =>
            alsoFormatVariables(ctx.editor, 'fontSizeVariable', () => setFontSize(ctx.editor, key), () => ({ fontSize: key })),
        filterInput: (input) => input.replace(/[^\d.]/g, ''),
        inputMode: 'decimal',
        parseCustomValue: (input) => {
            const clean = input.replace(/pt$/i, '').trim();
            const num = parseFloat(clean);
            if (isNaN(num) || num <= 0 || num > 500) return null;
            const rounded = Math.round(num * 10) / 10;
            return `${rounded}pt`;
        },
    },
    {
        type: 'button',
        key: 'increaseFontSize',
        label: 'Increase font size',
        icon: <IconTextIncrease size={ICON} />,
        onClick: (ctx) =>
            alsoFormatVariables(ctx.editor, 'increaseFontSizeVariable', () => changeFontSize(ctx.editor, 'increase'), (current) => {
                const next = steppedFontSize(current.fontSize, 'increase');
                return next ? { fontSize: next } : null;
            }),
    },
    {
        type: 'button',
        key: 'decreaseFontSize',
        label: 'Decrease font size',
        icon: <IconTextDecrease size={ICON} />,
        onClick: (ctx) =>
            alsoFormatVariables(ctx.editor, 'decreaseFontSizeVariable', () => changeFontSize(ctx.editor, 'decrease'), (current) => {
                const next = steppedFontSize(current.fontSize, 'decrease');
                return next ? { fontSize: next } : null;
            }),
    },
    {
        type: 'combo',
        key: 'characterSpacing',
        label: 'Character spacing (pt between letters)',
        icon: <IconLetterSpacing size={ICON} />,
        items: CHARACTER_SPACING_MENU_ITEMS,
        width: 76,
        menuWidth: 110,
        placeholder: 'Spacing',
        getDisplayValue: (state) => characterSpacingDisplay(state.letterSpacing),
        getSelectedKey: (state) => characterSpacingKey(state.letterSpacing),
        onSelect: (ctx, key) =>
            alsoFormatVariables(
                ctx.editor,
                'characterSpacingVariable',
                () => setCharacterSpacing(ctx.editor, Number(key)),
                () => ({ letterSpacing: characterSpacingValue(Number(key)) })
            ),
        filterInput: (input) => input.replace(/[^\d.\-−+]/g, ''),
        inputMode: 'decimal',
        parseCustomValue: parseCharacterSpacing,
    },
    separator('text-3'),
    {
        type: 'color',
        key: 'textColor',
        label: 'Text color',
        icon: <IconPalette size={ICON} />,
        palette: 'text',
        onPick: (ctx, color) =>
            alsoFormatVariables(ctx.editor, 'textColorVariable', () => setTextColor(ctx.editor, color || null), () => ({ textColor: color || undefined })),
        onPreview: (ctx, color) => previewColor(ctx.editor, 'text', color),
    },
    {
        type: 'color',
        key: 'backgroundColor',
        label: 'Highlight color',
        icon: <IconHighlight size={ICON} />,
        palette: 'background',
        onPick: (ctx, color) =>
            alsoFormatVariables(ctx.editor, 'backgroundColorVariable', () => setBackgroundColor(ctx.editor, color || null), () => ({ backgroundColor: color || undefined })),
        onPreview: (ctx, color) => previewColor(ctx.editor, 'highlight', color),
    },
    separator('text-4'),
    {
        type: 'button',
        key: 'superscript',
        label: 'Superscript',
        icon: <IconSuperscript size={ICON} />,
        isChecked: (state) => !!state.isSuperscript,
        onClick: ({ editor }) => toggleSuperscript(editor),
    },
    {
        type: 'button',
        key: 'subscript',
        label: 'Subscript',
        icon: <IconSubscript size={ICON} />,
        isChecked: (state) => !!state.isSubscript,
        onClick: ({ editor }) => toggleSubscript(editor),
    },
    {
        type: 'button',
        key: 'strikethrough',
        label: 'Strikethrough',
        icon: <IconStrikethrough size={ICON} />,
        isChecked: (state) => !!state.isStrikeThrough,
        onClick: (ctx) =>
            toggleWithVariables(ctx.editor, 'strikethroughVariable', () => toggleStrikethrough(ctx.editor), 'strikethrough', (state) => !!state.isStrikeThrough),
    },
    {
        type: 'menu',
        key: 'changeCapitalization',
        label: 'Change capitalization',
        icon: <IconLetterCase size={ICON} />,
        items: [],
        gallery: CAPITALIZATION_GALLERY,
        menuWidth: 230,
        onSelect: ({ editor }, key) =>
            changeCapitalization(editor, key as 'sentence' | 'lowerCase' | 'upperCase' | 'capitalize'),
    },
];

const INDENT_STEP_INCHES = 0.25;

/** Indent that works inside an outline list. */
const indentOutlineOrBlock = (editor: IEditor, direction: 'indent' | 'outdent') => {
    const delta = direction == 'indent' ? INDENT_STEP_INCHES : -INDENT_STEP_INCHES;

    if (nudgeListLevelIndent(editor, delta)) return;

    setIndentation(editor, direction);
};

const paragraphItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'bulletedList',
        label: 'Bulleted list',
        icon: <IconList size={ICON} />,
        isChecked: (state) => !!state.isBullet,
        onClick: ({ editor }) => toggleBullet(editor),
    },
    {
        type: 'button',
        key: 'numberedList',
        label: 'Numbered list',
        icon: <IconListNumbers size={ICON} />,
        isChecked: (state) => !!state.isNumbering,
        onClick: ({ editor }) => toggleNumberedList(editor),
    },
    {
        type: 'menu',
        key: 'bulletedListStyle',
        label: 'Bulleted list style',
        icon: <IconList size={ICON} />,
        items: BULLET_LIST_STYLES,
        gallery: pictureRows([
            BULLET_LIST_STYLES.map(({ key, label }) => [key, label, <BulletPictogram glyph={bulletGlyph(key)} />]),
        ]),
        scrollable: true,
        isDisabled: (state) => !state.isBullet,
        onSelect: ({ editor }, key) => setListStyle(editor, { unorderedStyleType: parseInt(key) }),
    },
    {
        type: 'menu',
        key: 'numberedListStyle',
        label: 'Numbered list style',
        icon: <IconListNumbers size={ICON} />,
        items: NUMBERED_LIST_STYLES,
        scrollable: true,
        isDisabled: (state) => !state.isNumbering,
        onSelect: ({ editor }, key) => setListStyle(editor, { orderedStyleType: parseInt(key) }),
    },
    {
        type: 'menu',
        key: 'multilevelList',
        label: 'Multilevel list',
        icon: <IconListTree size={ICON} />,
        items: MULTILEVEL_LIST_STYLES,
        menuWidth: 280,
        getActiveKey: ({ editor }) => getMultilevelNumbering(editor) ?? 'none',
        onSelect: ({ editor }, key) =>
            setMultilevelNumbering(editor, key == 'none' ? null : key),
    },
    {
        type: 'button',
        key: 'listMarkerStyle',
        label: 'List marker stylist',
        icon: <IconListLetters size={ICON} />,
        isDisabled: (state) => !state.isBullet && !state.isNumbering,
        onClick: (ctx) => ctx.dialogs.listMarkerStyle(),
    },
    {
        type: 'menu',
        key: 'listStartNumber',
        label: 'Set list start number',
        icon: <IconNumbers size={ICON} />,
        items: [
            { key: 'restart', label: 'Restart at 1' },
            { key: 'continue', label: 'Continue numbering' },
            { key: 'custom', label: 'Start numbering value…' },
        ],
        isDisabled: (state) => !state.isNumbering,
        onSelect: (ctx, key) => {
            if (key == 'custom') {
                ctx.dialogs.listStartNumber();
            } else if (key == 'continue') {
                continueNumbering(ctx.editor);
            } else {
                setListStart(ctx.editor, 1);
            }
        },
    },
    separator('paragraph-1'),
    {
        type: 'button',
        key: 'decreaseIndent',
        label: 'Decrease indent',
        icon: <IconIndentDecrease size={ICON} />,
        onClick: ({ editor }) => indentOutlineOrBlock(editor, 'outdent'),
    },
    {
        type: 'button',
        key: 'increaseIndent',
        label: 'Increase indent',
        icon: <IconIndentIncrease size={ICON} />,
        onClick: ({ editor }) => indentOutlineOrBlock(editor, 'indent'),
    },
    separator('paragraph-2'),
    {
        type: 'button',
        key: 'alignLeft',
        label: 'Align left',
        icon: <IconAlignLeft size={ICON} />,
        isChecked: (state) => state.textAlign == 'start' || state.textAlign == 'left',
        onClick: ({ editor }) => setAlignment(editor, 'left'),
    },
    {
        type: 'button',
        key: 'alignCenter',
        label: 'Align center',
        icon: <IconAlignCenter size={ICON} />,
        isChecked: (state) => state.textAlign == 'center',
        onClick: ({ editor }) => setAlignment(editor, 'center'),
    },
    {
        type: 'button',
        key: 'alignRight',
        label: 'Align right',
        icon: <IconAlignRight size={ICON} />,
        isChecked: (state) => state.textAlign == 'end' || state.textAlign == 'right',
        onClick: ({ editor }) => setAlignment(editor, 'right'),
    },
    {
        type: 'button',
        key: 'alignJustify',
        label: 'Justify',
        icon: <IconAlignJustified size={ICON} />,
        isChecked: (state) => state.textAlign == 'justify',
        onClick: ({ editor }) => setAlignment(editor, 'justify'),
    },
    separator('paragraph-3'),
    {
        type: 'menu',
        key: 'headingLevel',
        label: 'Heading',
        icon: <IconHeading size={ICON} />,
        items: HEADING_OPTIONS,
        menuWidth: 190,
        getSelectedKey: (state) => String(state.headingLevel ?? 0),
        onSelect: ({ editor }, key) =>
            setHeadingLevel(editor, parseInt(key) as 0 | 1 | 2 | 3 | 4 | 5 | 6),
    },
    {
        type: 'combo',
        key: 'lineSpacing',
        label: 'Line spacing',
        icon: <IconLineHeight size={ICON} />,
        items: LINE_SPACING_MENU_ITEMS,
        width: 112,
        menuWidth: 120,
        placeholder: 'Line spacing',
        searchable: true,
        getDisplayValue: (state) => lineSpacingLabel(state.lineHeight),
        getSelectedKey: (state) => findClosestSpacing(state.lineHeight),
        onSelect: ({ editor }, key) => setSpacing(editor, +key * NORMAL_LINE_HEIGHT),
        parseCustomValue: (input) => {
            const ratio = parseFloat(input.replace(/^(single|double)$/i, (word) =>
                word.toLowerCase() == 'single' ? '1' : '2'
            ));

            return Number.isNaN(ratio) || ratio <= 0 || ratio > 10 ? null : String(ratio);
        },
    },
    {
        type: 'combo',
        key: 'paragraphSpacing',
        label: 'Paragraph spacing (pt after)',
        icon: <IconArrowBarDown size={ICON} />,
        items: PARAGRAPH_SPACING_MENU_ITEMS,
        width: 72,
        menuWidth: 110,
        placeholder: 'Space',
        getDisplayValue: (state) => paragraphSpacingPoints(state.marginBottom),
        getSelectedKey: (state) => paragraphSpacingPoints(state.marginBottom),
        onSelect: ({ editor }, key) => setParagraphMargin(editor, undefined, `${key}pt`),
        filterInput: (input) => input.replace(/[^\d.]/g, ''),
        inputMode: 'decimal',
        parseCustomValue: (input) => {
            const points = parseFloat(input.replace(/(pt|px)$/i, '').trim());

            return Number.isNaN(points) || points < 0 || points > 500
                ? null
                : String(Math.round(points));
        },
    },
    {
        type: 'button',
        key: 'spaceBefore',
        label: 'Add space before paragraph',
        icon: <IconArrowBarUp size={ICON} />,
        isChecked: (state) => parseInt(state.marginTop ?? '') > 0,
        onClick: ({ editor }) => {
            const marginTop = getFormatState(editor).marginTop;
            setParagraphMargin(editor, parseInt(marginTop ?? '') ? null : '12pt', undefined);
        },
    },
    {
        type: 'button',
        key: 'spaceAfter',
        label: 'Add space after paragraph',
        icon: <IconArrowBarDown size={ICON} />,
        isChecked: (state) => parseInt(state.marginBottom ?? '') > 0,
        onClick: ({ editor }) => {
            const marginBottom = getFormatState(editor).marginBottom;
            setParagraphMargin(editor, undefined, parseInt(marginBottom ?? '') ? null : '8pt');
        },
    },
    separator('paragraph-4'),
    {
        type: 'button',
        key: 'code',
        label: 'Code',
        icon: <IconCode size={ICON} />,
        isChecked: (state) => !!state.isCodeInline || !!state.isCodeBlock,
        onClick: ({ editor }) => toggleCode(editor),
    },
    {
        type: 'button',
        key: 'ltr',
        label: 'Left to right',
        icon: <IconTextDirectionLtr size={ICON} />,
        isChecked: (state) => state.direction == 'ltr',
        onClick: ({ editor }) => setDirection(editor, 'ltr'),
    },
    {
        type: 'button',
        key: 'rtl',
        label: 'Right to left',
        icon: <IconTextDirectionRtl size={ICON} />,
        isChecked: (state) => state.direction == 'rtl',
        onClick: ({ editor }) => setDirection(editor, 'rtl'),
    },
    {
        type: 'button',
        key: 'clearFormat',
        label: 'Clear formatting',
        danger: true,
        icon: <IconClearFormatting size={ICON} />,
        onClick: ({ editor }) => clearFormat(editor),
    },
];

// A view setting, so it stays usable in a read-only document; see lockWhenReadOnly below.
const showPageBreaksItem: RibbonItem = {
    type: 'button',
    key: 'showPageBreaks',
    label: 'Show page breaks',
    activeLabel: 'Hide page breaks',
    icon: <IconPageBreak size={ICON} />,
    showLabel: true,
    isActive: (ctx) => ctx.showPageBreaks,
    onClick: (ctx) => ctx.toggleShowPageBreaks(),
};

paragraphItems.push(separator('paragraph-5'), showPageBreaksItem);

const insertItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'insertLink',
        label: 'Insert link',
        icon: <IconLink size={ICON} />,
        onClick: ({ dialogs }) => dialogs.insertLink(),
    },
    {
        type: 'button',
        key: 'removeLink',
        label: 'Remove link',
        icon: <IconUnlink size={ICON} />,
        isDisabled: (state) => !state.canUnlink,
        onClick: ({ editor }) => removeLink(editor),
    },
    separator('insert-unlink'),
    {
        type: 'button',
        key: 'insertTable',
        label: 'Insert table',
        icon: <IconTable size={ICON} />,
        onClick: ({ dialogs }) => dialogs.insertTable(),
    },
    separator('insert-table'),
    {
        type: 'menu',
        key: 'insertImage',
        label: 'Insert image',
        icon: <IconPhotoPlus size={ICON} />,
        items: [],
        gallery: imagePictures([
            ['file', 'file', 'From file…'],
            ['url', 'url', 'From URL…'],
        ]),
        menuWidth: 190,
        onMain: ({ editor }) => pickImageFiles(editor, (file) => insertImage(editor, file), true),
        onSelect: ({ editor, dialogs }, choice) =>
            choice == 'url'
                ? dialogs.insertImageByUrl()
                : pickImageFiles(editor, (file) => insertImage(editor, file), true),
    },
    separator('insert-image'),
    {
        type: 'button',
        key: 'blockQuote',
        label: 'Quote',
        icon: <IconBlockquote size={ICON} />,
        isChecked: (state) => !!state.isBlockQuote,
        onClick: ({ editor }) => toggleBlockQuote(editor),
    },
    separator('insert-quote'),
    {
        type: 'button',
        key: 'insertTextBox',
        lockedWhenReadOnly: true,
        label: 'Text Box',
        icon: <IconTextCaption size={ICON} />,
        isDisabledByContext: (ctx) => !ctx.editingRunning,
        onClick: (ctx) => ctx.insertTextBox(),
    },
    separator('insert-textbox'),
    {
        type: 'button',
        key: 'insertPageBreak',
        lockedWhenReadOnly: true,
        label: 'Page break',
        icon: <IconPageBreak size={ICON} />,
        onClick: (ctx) => ctx.insertPageBreak(),
    },
    separator('insert-toc-start'),
    {
        type: 'button',
        key: 'tableOfContents',
        label: 'Table of Contents',
        icon: <IconListSearch size={ICON} />,
        showLabel: true,
        isActive: (ctx) => ctx.hasToc,
        onClick: ({ dialogs }) => dialogs.tableOfContents(),
    },
    {
        type: 'button',
        key: 'removeToc',
        label: 'Remove table of contents',
        danger: true,
        icon: <IconSquareX size={ICON} />,
        isDisabledByContext: (ctx) => !ctx.hasToc,
        onClick: (ctx) => confirmRemoval(REMOVALS.toc, () => ctx.removeToc()),
    },
    separator('insert-toc'),
    {
        type: 'button',
        key: 'insertFootnote',
        label: 'Insert Footnote',
        icon: <IconSuperscript size={ICON} />,
        showLabel: true,
        onClick: (ctx) => ctx.insertFootnote(),
    },
    {
        type: 'button',
        key: 'previousFootnote',
        label: 'Previous footnote',
        icon: <IconCaretUpFilled size={ICON} />,
        isDisabledByContext: (ctx) => ctx.footnoteCount === 0,
        onClick: (ctx) => ctx.gotoPreviousFootnote(),
    },
    {
        type: 'button',
        key: 'nextFootnote',
        label: 'Next footnote',
        icon: <IconCaretDownFilled size={ICON} />,
        isDisabledByContext: (ctx) => ctx.footnoteCount === 0,
        onClick: (ctx) => ctx.gotoNextFootnote(),
    },
    separator('insert-1'),
    {
        type: 'menu',
        key: 'header',
        lockedWhenReadOnly: true,
        label: 'Header',
        icon: <IconLayoutNavbar size={ICON} />,
        showLabel: true,
        menuWidth: 220,
        items: [],
        gallery: runningPictures('header', [
            [
                ['blank', 'Blank'],
                ['threeColumns', 'Blank (Three Columns)'],
            ],
            [
                ['edit', 'Edit Header…'],
                ['remove', 'Remove Header'],
            ],
            [['byPage', 'Different on Some Pages…']],
        ]),
        isActive: (ctx) => hasRunningContent(ctx.headerFooter.header),
        onSelect: (ctx, key) => {
            if (key == 'byPage') return ctx.dialogs.runningPages();
            if (key != 'remove') return ctx.applyRunningPreset('header', key);

            confirmRemoval(
                REMOVALS.header,
                () => ctx.applyRunningPreset('header', key),
                onRunningTarget(ctx, 'header')
            );
        },
    },
    {
        type: 'menu',
        key: 'footer',
        lockedWhenReadOnly: true,
        label: 'Footer',
        joinPrevious: true,
        icon: <IconLayoutBottombar size={ICON} />,
        showLabel: true,
        menuWidth: 220,
        items: [],
        gallery: runningPictures('footer', [
            [
                ['blank', 'Blank'],
                ['threeColumns', 'Blank (Three Columns)'],
            ],
            [
                ['edit', 'Edit Footer…'],
                ['remove', 'Remove Footer'],
            ],
            [['byPage', 'Different on Some Pages…']],
        ]),
        isActive: (ctx) => hasRunningContent(ctx.headerFooter.footer),
        onSelect: (ctx, key) => {
            if (key == 'byPage') return ctx.dialogs.runningPages();
            if (key != 'remove') return ctx.applyRunningPreset('footer', key);

            confirmRemoval(
                REMOVALS.footer,
                () => ctx.applyRunningPreset('footer', key),
                onRunningTarget(ctx, 'footer')
            );
        },
    },
    {
        type: 'menu',
        key: 'pageNumber',
        lockedWhenReadOnly: true,
        label: 'Page Number',
        joinPrevious: true,
        icon: <IconNumber123 size={ICON} />,
        showLabel: true,
        menuWidth: 260,
        items: [],
        gallery: pictureRows([
            [
                pageNumberRow('header:left:plain', 'Top of page — left'),
                pageNumberRow('header:center:plain', 'Top of page — centre'),
                pageNumberRow('header:right:plain', 'Top of page — right'),
            ],
            [
                pageNumberRow('footer:left:plain', 'Bottom of page — left'),
                pageNumberRow('footer:center:plain', 'Bottom of page — centre'),
                pageNumberRow('footer:right:plain', 'Bottom of page — right'),
            ],
            [
                pageNumberRow('footer:center:pageOf', 'Bottom — Page X of Y'),
                pageNumberRow('footer:right:accentBar', 'Bottom — 1 | Page'),
            ],
            [pageNumberRow('format', 'Page Number Format…')],
            [pageNumberRow('remove', 'Remove Page Numbers')],
        ]),
        onSelect: (ctx, key) => {
            if (key == 'format') return ctx.dialogs.pageNumbers();

            return key == 'remove'
                ? confirmRemoval(
                      REMOVALS.pageNumbers,
                      () => ctx.applyPageNumber(key),
                      hasPageNumbers(ctx.headerFooter)
                  )
                : ctx.applyPageNumber(key);
        },
    },
    {
        type: 'button',
        key: 'closeRunning',
        label: 'Close Header/Footer',
        icon: <IconSquareX size={ICON} />,
        isActive: (ctx) => !!ctx.editingRunning,
        isDisabledByContext: (ctx) => !ctx.editingRunning,
        onClick: (ctx) => ctx.closeRunning(),
    },
];

const inTable = (state: { isInTable?: boolean }) => !state.isInTable;

const TABLE_OPTION_KEYS = ['hasHeaderRow', 'hasFirstColumn', 'hasBandedColumns', 'hasBandedRows'] as const;

const TABLE_STYLE_GALLERY: RibbonGallery = {
    columns: 7,
    sections: TABLE_STYLE_GROUPS.map((group) => ({
        label: group.label,
        entries: group.styles.map((tableStyle) => ({
            key: tableStyle.key,
            label: tableStyle.label,
            thumbnail: <TableStyleThumb format={tableStyle.format} />,
        })),
    })),
};

const tableItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'insertTableFromTableTab',
        label: 'Insert table',
        icon: <IconTable size={ICON} />,
        onClick: ({ dialogs }) => dialogs.insertTable(),
    },
    separator('table-0a'),
    {
        type: 'menu',
        key: 'formatTable',
        label: 'Format table',
        icon: <IconBorderAll size={ICON} />,
        items: [],
        gallery: TABLE_STYLE_GALLERY,
        menuWidth: 448,
        menuMaxHeight: 460,
        scrollable: true,
        isDisabled: inTable,
        getSelectedKey: (state) => findTableStyleKey(state.tableFormat),
        onSelect: ({ editor }, key) => {
            const tableStyle = findTableStyle(key);
            if (tableStyle) formatTableStyle(editor, tableStyle.format);
        },
    },
    {
        type: 'color',
        key: 'tableCellShade',
        label: 'Cell shading',
        icon: <IconHighlight size={ICON} />,
        palette: 'background',
        isDisabled: inTable,
        onPick: ({ editor }, color) => setTableCellShade(editor, color || null),
        onPreview: ({ editor }, color) => previewColor(editor, 'cellShade', color),
    },
    separator('table-0b'),
    {
        type: 'button',
        key: 'tableTitle',
        label: 'Table title',
        icon: <IconTextCaption size={ICON} />,
        isDisabled: inTable,
        onClick: ({ dialogs }) => dialogs.tableTitle(),
    },
    {
        type: 'menu',
        key: 'tableOptions',
        label: 'Options',
        icon: <IconTableOptions size={ICON} />,
        showLabel: true,
        items: [],
        gallery: pictureList([
            [
                ['hasHeaderRow', 'Header row'],
                ['hasFirstColumn', 'First column'],
                ['hasBandedColumns', 'Banded columns'],
                ['hasBandedRows', 'Banded rows'],
            ],
        ]),
        menuWidth: 210,
        isDisabled: inTable,
        getCheckedKeys: (state) => TABLE_OPTION_KEYS.filter((key) => !!state.tableFormat?.[key]),
        onSelect: ({ editor }, key) => {
            const tableFormat = getFormatState(editor).tableFormat ?? {};
            const property = key as (typeof TABLE_OPTION_KEYS)[number];

            formatTableStyle(editor, { [property]: !tableFormat[property] }, true);
        },
    },
    separator('table-1'),
    {
        type: 'menu',
        key: 'tableInsert',
        getDisabledKeys: ({ editor }) => (isTableRowLocked(editor) ? ROW_ADDING_KEYS : []),
        label: 'Insert',
        icon: <IconTablePlus size={ICON} />,
        items: [],
        gallery: pictureList([
            [
                ['insertAbove', 'Insert above'],
                ['insertBelow', 'Insert below'],
                ['insertLeft', 'Insert left'],
                ['insertRight', 'Insert right'],
            ],
        ]),
        menuWidth: 190,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    {
        type: 'menu',
        key: 'tableDelete',
        label: 'Delete',
        icon: <IconTableMinus size={ICON} />,
        items: [],
        gallery: pictureList([
            [
                ['deleteColumn', 'Delete column'],
                ['deleteRow', 'Delete row'],
                ['deleteTable', 'Delete table'],
            ],
            [
                ['shiftCellsUp', 'Shift cells up'],
                ['shiftCellsLeft', 'Shift cells left'],
            ],
        ]),
        menuWidth: 200,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    separator('table-1b'),
    {
        type: 'menu',
        key: 'tableMerge',
        label: 'Merge',
        icon: <IconArrowsJoin size={ICON} />,
        showLabel: true,
        items: [],
        gallery: pictureList([
            [
                ['mergeAbove', 'Merge above'],
                ['mergeBelow', 'Merge below'],
                ['mergeLeft', 'Merge left'],
                ['mergeRight', 'Merge right'],
            ],
            [['mergeCells', 'Merge selected cells']],
        ]),
        menuWidth: 220,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    {
        type: 'menu',
        key: 'tableSplit',
        getDisabledKeys: ({ editor }) => (isTableRowLocked(editor) ? ROW_ADDING_KEYS : []),
        label: 'Split',
        joinPrevious: true,
        icon: <IconArrowsSplit size={ICON} />,
        showLabel: true,
        items: [],
        gallery: pictureList([
            [
                ['splitHorizontally', 'Split horizontally'],
                ['splitVertically', 'Split vertically'],
            ],
        ]),
        menuWidth: 210,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    {
        type: 'menu',
        key: 'tableAlignCell',
        label: 'Align cell',
        icon: <IconAlignBoxLeftMiddle size={ICON} />,
        showLabel: true,
        items: [],
        gallery: pictureList([
            [
                ['alignCellLeft', 'Align left'],
                ['alignCellCenter', 'Align center'],
                ['alignCellRight', 'Align right'],
            ],
            [
                ['alignCellTop', 'Align top'],
                ['alignCellMiddle', 'Align middle'],
                ['alignCellBottom', 'Align bottom'],
            ],
        ]),
        menuWidth: 190,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    {
        type: 'menu',
        key: 'tableAlignTable',
        label: 'Align table',
        joinPrevious: true,
        icon: <IconAlignBoxCenterMiddle size={ICON} />,
        showLabel: true,
        items: [],
        gallery: pictureList([
            [
                ['alignLeft', 'Align left'],
                ['alignCenter', 'Align center'],
                ['alignRight', 'Align right'],
            ],
        ]),
        menuWidth: 190,
        isDisabled: inTable,
        onSelect: ({ editor }, key) => editTable(editor, key as TableOperation),
    },
    separator('table-2'),
    {
        type: 'button',
        key: 'tableBorders',
        label: 'Table borders',
        icon: <IconBorderAll size={ICON} />,
        isDisabled: inTable,
        onClick: ({ dialogs }) => dialogs.tableBorders(),
    },
];

const noImage = (state: { canAddImageAltText?: boolean }) => !state.canAddImageAltText;

const imageItems: RibbonItem[] = [
    {
        type: 'menu',
        key: 'insertImageFromImageTab',
        label: 'Insert image',
        icon: <IconPhotoPlus size={ICON} />,
        items: [],
        gallery: imagePictures([
            ['file', 'file', 'From file…'],
            ['url', 'url', 'From URL…'],
        ]),
        menuWidth: 190,
        onMain: ({ editor }) => pickImageFiles(editor, (file) => insertImage(editor, file), true),
        onSelect: ({ editor, dialogs }, choice) =>
            choice == 'url'
                ? dialogs.insertImageByUrl()
                : pickImageFiles(editor, (file) => insertImage(editor, file), true),
    },
    {
        type: 'button',
        key: 'changeImage',
        label: 'Change image',
        icon: <IconPhotoEdit size={ICON} />,
        isDisabled: noImage,
        onClick: ({ editor }) => pickImageFiles(editor, (file) => changeImage(editor, file), false),
    },
    {
        type: 'button',
        key: 'imageAltText',
        label: 'Alt text',
        icon: <IconTextCaption size={ICON} />,
        isDisabled: noImage,
        onClick: ({ dialogs }) => dialogs.imageAltText(),
    },
    separator('image-position'),
    {
        type: 'button',
        key: 'imageInFront',
        label: 'In front of text',
        icon: <IconArrowsMove size={ICON} />,
        showLabel: true,
        isDisabled: noImage,
        isDisabledByContext: (ctx) => !ctx.canFloatImage,
        onClick: (ctx) => ctx.floatImage(),
    },
    {
        type: 'button',
        key: 'imageInLine',
        label: 'In line with text',
        icon: <IconTextWrap size={ICON} />,
        showLabel: true,
        isDisabledByContext: (ctx) => !ctx.canInlineImage,
        onClick: (ctx) => ctx.inlineImage(),
    },
    separator('image-1'),
    {
        type: 'color',
        key: 'imageBorderColor',
        label: 'Image border color',
        icon: <IconPalette size={ICON} />,
        palette: 'text',
        isDisabled: noImage,
        onPick: ({ editor }, color) => setImageBorder(editor, { color }, '5px'),
        onPreview: ({ editor }, color) => previewColor(editor, 'imageBorder', color),
    },
    {
        type: 'menu',
        key: 'imageBorderWidth',
        label: 'Image border width',
        icon: <IconBorderStyle2 size={ICON} />,
        items: [],
        gallery: pictureRows([
            IMAGE_BORDER_WIDTH_ITEMS.map((width): [string, string, ReactNode] => [
                width.key,
                width.label,
                <BorderWidthThumb pixels={Number.parseFloat(width.key)} />,
            ]),
        ]),
        menuWidth: 150,
        isDisabled: noImage,
        onSelect: ({ editor }, key) => setImageBorder(editor, { width: key }, '5px'),
    },
    {
        type: 'menu',
        key: 'imageBorderStyle',
        label: 'Image border style',
        icon: <IconLineDashed size={ICON} />,
        items: BORDER_STYLES,
        menuWidth: 190,
        isDisabled: noImage,
        onSelect: ({ editor }, key) => setImageBorder(editor, { style: key }, '5px'),
    },
    {
        type: 'button',
        key: 'imageBorderRemove',
        label: 'Remove image border',
        icon: <IconPhotoCancel size={ICON} />,
        isDisabled: noImage,
        onClick: ({ editor }) => setImageBorder(editor, null),
    },
    {
        type: 'menu',
        key: 'imageBoxShadow',
        label: 'Image shadow',
        icon: <IconShadow size={ICON} />,
        items: [],
        gallery: pictureRows([
            IMAGE_SHADOWS.map((shadow): [string, string, ReactNode] => [
                shadow.key,
                shadow.label,
                <ShadowThumb shadow={shadow.value} />,
            ]),
        ]),
        menuWidth: 190,
        menuMaxHeight: 420,
        scrollable: true,
        isDisabled: noImage,
        onSelect: ({ editor }, key) => {
            const shadow = IMAGE_SHADOWS.find((item) => item.key == key);
            if (shadow) setImageBoxShadow(editor, shadow.value, shadow.value ? '4px' : null);
        },
    },
    separator('image-2'),
    {
        type: 'button',
        key: 'cropImage',
        label: 'Crop image',
        icon: <IconCrop size={ICON} />,
        isDisabled: noImage,
        onClick: ({ imageEditor }) => imageEditor.cropImage(),
    },
    {
        type: 'menu',
        key: 'rotateImage',
        label: 'Rotate image',
        icon: <IconRotate size={ICON} />,
        items: [],
        gallery: imagePictures([
            ['left', 'left', 'Rotate left'],
            ['right', 'right', 'Rotate right'],
        ]),
        menuWidth: 190,
        isDisabled: noImage,
        onSelect: ({ imageEditor }, key) =>
            imageEditor.rotateImage(((key == 'left' ? 270 : 90) * Math.PI) / 180),
    },
    {
        type: 'menu',
        key: 'flipImage',
        label: 'Flip image',
        icon: <IconFlipHorizontal size={ICON} />,
        items: [],
        gallery: imagePictures([
            ['horizontal', 'horizontal', 'Flip horizontally'],
            ['vertical', 'vertical', 'Flip vertically'],
        ]),
        menuWidth: 200,
        isDisabled: noImage,
        onSelect: ({ imageEditor }, key) => imageEditor.flipImage(key as 'horizontal' | 'vertical'),
    },
];

const watermarkMenuItems = (): RibbonMenuItem[] => {
    const items: RibbonMenuItem[] = [];
    let group = '';

    for (const preset of WATERMARK_PRESETS) {
        if (group && preset.group != group) {
            items.push({ key: `watermark-divider-${preset.group}`, label: '', divider: true });
        }

        group = preset.group;
        items.push({ key: preset.key, label: preset.label });
    }

    return [
        ...items,
        { key: 'watermark-divider-custom', label: '', divider: true },
        { key: 'custom', label: 'Custom Watermarks…' },
        { key: 'watermark-divider-remove', label: '', divider: true },
        { key: 'remove', label: 'Remove Watermark On This Page' },
        { key: 'removeAll', label: 'Remove All Watermarks' },
    ];
};

const designItems: RibbonItem[] = [
    {
        type: 'menu',
        key: 'watermark',
        lockedWhenReadOnly: true,
        label: 'Watermark',
        icon: <IconRubberStamp size={ICON} />,
        showLabel: true,
        menuWidth: 240,
        scrollable: true,
        items: watermarkMenuItems(),
        getActiveKey: (ctx) => {
            const { watermarks } = ctx.pageDesign;
            const here = resolvePageWatermark(watermarks, ctx.currentPage - 1, ctx.pageCount);

            return here ? matchWatermarkPreset(here) : undefined;
        },
        isActive: (ctx) => hasWatermarks(ctx.pageDesign.watermarks),
        onSelect: (ctx, key) => {
            const { watermarks } = ctx.pageDesign;
            const here = resolvePageWatermark(watermarks, ctx.currentPage - 1, ctx.pageCount);

            if (key == 'custom') {
                ctx.dialogs.watermark();
                return;
            }

            if (key == 'removeAll') {
                confirmRemoval(
                    REMOVALS.allWatermarks,
                    () => ctx.applyPageDesign({ watermarks: { rules: [] } }),
                    watermarks.rules.length > 0
                );
                return;
            }

            if (key == 'remove') {
                if (!here) return;

                confirmRemoval(REMOVALS.pageWatermark, () =>
                    ctx.applyPageDesign({
                        watermarks: { rules: watermarks.rules.filter((rule) => rule.id != here.id) },
                    })
                );
                return;
            }

            const preset = watermarkFromPreset(key);
            if (!preset) return;

            // Restyles the watermark on this page; with none, it fills every page left bare.
            ctx.applyPageDesign({
                watermarks: {
                    rules: here
                        ? watermarks.rules.map((rule) =>
                              rule.id == here.id ? { ...rule, ...preset } : rule
                          )
                        : [createWatermarkRule(preset), ...watermarks.rules],
                },
            });
        },
    },
    {
        type: 'color',
        key: 'pageColor',
        lockedWhenReadOnly: true,
        label: 'Page Color',
        icon: <IconPaint size={ICON} />,
        showLabel: true,
        palette: 'page',
        getActiveColor: (ctx) => ctx.pageDesign.background,
        onPreview: (_ctx, color) => previewPageColor(color),
        // "No color" ('') removes the colour from every page, so it asks; picking a colour does not.
        onPick: (ctx, color) =>
            color
                ? ctx.applyPageDesign({ background: color })
                : confirmRemoval(
                      REMOVALS.pageColor,
                      () => ctx.applyPageDesign({ background: '' }),
                      !!ctx.pageDesign.background
                  ),
    },
    {
        type: 'button',
        key: 'pageBorders',
        lockedWhenReadOnly: true,
        label: 'Page Borders',
        icon: <IconBorderOuter size={ICON} />,
        showLabel: true,
        isActive: (ctx) => hasPageBorder(ctx.pageDesign.border),
        onClick: ({ dialogs }) => dialogs.pageBorders(),
    },
    separator('design-1'),
    {
        type: 'button',
        key: 'clearPageDesign',
        lockedWhenReadOnly: true,
        label: 'Clear page design',
        danger: true,
        icon: <IconClearFormatting size={ICON} />,
        showLabel: true,
        onClick: (ctx) =>
            confirmRemoval(
                REMOVALS.pageDesign,
                () =>
                    ctx.applyPageDesign({
                        background: '',
                        watermarks: { rules: [] },
                        border: { ...NO_PAGE_BORDER, edges: { ...NO_PAGE_BORDER.edges } },
                    }),
                !!ctx.pageDesign.background ||
                    ctx.pageDesign.watermarks.rules.length > 0 ||
                    hasPageBorder(ctx.pageDesign.border)
            ),
    },
];

const referencesItems: RibbonItem[] = [
    {
        type: 'button',
        key: 'newComment',
        label: 'New Comment',
        icon: <IconMessagePlus size={ICON} />,
        showLabel: true,
        isDisabledByContext: (ctx) => !ctx.hasCommentSelection,
        onClick: (ctx) => ctx.addComment(),
    },
    {
        type: 'button',
        key: 'showComments',
        label: 'Show Comments',
        activeLabel: 'Hide Comments',
        icon: <IconListNumbers size={ICON} />,
        showLabel: true,
        isActive: (ctx) => ctx.isCommentsPanelOpen,
        onClick: (ctx) => ctx.toggleCommentsPanel(),
    },
    {
        type: 'button',
        key: 'previousComment',
        label: 'Previous comment',
        icon: <IconCaretUpFilled size={ICON} />,
        isDisabledByContext: (ctx) => ctx.commentCount === 0,
        onClick: (ctx) => ctx.gotoPreviousComment(),
    },
    {
        type: 'button',
        key: 'nextComment',
        label: 'Next comment',
        icon: <IconCaretDownFilled size={ICON} />,
        isDisabledByContext: (ctx) => ctx.commentCount === 0,
        onClick: (ctx) => ctx.gotoNextComment(),
    },
];

const pageSizeGallery = (unit: MeasurementUnit): RibbonGallery => ({
    columns: 1,
    labels: true,
    sections: [
        {
            label: '',
            entries: PAGE_SIZES.map((size) => ({
                key: size.id,
                label: size.label,
                detail: describePageSize(size, 'portrait', unit),
                thumbnail: (
                    <PageSizePictogram
                        width={size.width}
                        height={size.height}
                        largest={LONGEST_PAPER_SIDE}
                    />
                ),
            })),
        },
        {
            label: '',
            entries: [{ key: 'custom', label: 'More paper sizes…', thumbnail: <PagePictogram kind="custom" /> }],
        },
    ],
});

const marginGallery = (unit: MeasurementUnit): RibbonGallery => ({
    columns: 1,
    labels: true,
    sections: [
        {
            label: '',
            entries: (Object.keys(MARGIN_PRESETS) as (keyof typeof MARGIN_PRESETS)[]).map((preset) => {
                const margins = MARGIN_PRESETS[preset];

                return {
                    key: preset,
                    label: MARGIN_PRESET_LABELS[preset],
                    detail:
                        `Top ${formatLength(margins.top, unit)} · Bottom ${formatLength(margins.bottom, unit)}\n` +
                        `Left ${formatLength(margins.left, unit)} · Right ${formatLength(margins.right, unit)}`,
                    thumbnail: <MarginPictogram margins={margins} />,
                };
            }),
        },
        {
            label: '',
            entries: [{ key: 'custom', label: 'Custom margins…', thumbnail: <PagePictogram kind="custom" /> }],
        },
    ],
});

const buildLayoutItems = (unit: MeasurementUnit): RibbonItem[] => [
    {
        type: 'menu',
        key: 'pageMargins',
        lockedWhenReadOnly: true,
        label: 'Margins',
        icon: <IconBoxMargin size={ICON} />,
        showLabel: true,
        menuWidth: 270,
        items: [],
        gallery: marginGallery(unit),
        getActiveKey: (ctx) => findMarginPreset(ctx.pageSetup.margins),
        onSelect: (ctx, key) => {
            if (key == 'custom') {
                ctx.dialogs.pageSetup();
            } else {
                ctx.applyPageSetup({
                    margins: { ...MARGIN_PRESETS[key as keyof typeof MARGIN_PRESETS] },
                });
            }
        },
    },
    {
        type: 'menu',
        key: 'pageOrientation',
        lockedWhenReadOnly: true,
        label: 'Orientation',
        icon: <IconFileOrientation size={ICON} />,
        showLabel: true,
        menuWidth: 190,
        items: [],
        gallery: pictureRows([
            [
                ['portrait', 'Portrait', <PagePictogram kind="portrait" />],
                ['landscape', 'Landscape', <PagePictogram kind="landscape" />],
            ],
        ]),
        getActiveKey: (ctx) => ctx.pageSetup.orientation,
        onSelect: (ctx, key) =>
            confirmOrientationChange(ctx.pageSetup.orientation, key as PageOrientation, () =>
                ctx.applyPageSetup({ orientation: key as PageOrientation })
            ),
    },
    {
        type: 'menu',
        key: 'pageSize',
        lockedWhenReadOnly: true,
        label: 'Size',
        icon: <IconDimensions size={ICON} />,
        showLabel: true,
        menuWidth: 230,
        menuMaxHeight: 520,
        scrollable: true,
        items: [],
        gallery: pageSizeGallery(unit),
        getActiveKey: (ctx) => ctx.pageSetup.sizeId,
        onSelect: (ctx, key) => {
            if (key == 'custom') {
                ctx.dialogs.pageSetup();
            } else {
                ctx.applyPageSetup({ sizeId: key as (typeof PAGE_SIZES)[number]['id'] });
            }
        },
    },
    separator('layout-1'),
    {
        type: 'button',
        key: 'pageSetupDialog',
        lockedWhenReadOnly: true,
        label: 'Page setup',
        icon: <IconFile size={ICON} />,
        showLabel: true,
        onClick: ({ dialogs }) => dialogs.pageSetup(),
    },
    separator('layout-2'),
    {
        type: 'button',
        key: 'printLayout',
        label: 'Document view',
        icon: <IconArticle size={ICON} />,
        showLabel: true,
        isActive: (ctx) => ctx.isPrintLayout,
        onClick: (ctx) => ctx.togglePrintLayout(),
    },
    {
        type: 'button',
        key: 'marginGuides',
        label: 'Margin guides',
        icon: <IconRulerMeasure size={ICON} />,
        showLabel: true,
        isActive: (ctx) => ctx.showMarginGuides,
        onClick: (ctx) => ctx.toggleMarginGuides(),
    },
    // Units switch by double-clicking the page size in the status bar (StatusBar.tsx).
];

const LAYOUT_ITEMS_BY_UNIT: Record<MeasurementUnit, RibbonItem[]> = {
    cm: buildLayoutItems('cm'),
    in: buildLayoutItems('in'),
};

// A read-only host disables every control that writes to the document; reading and navigating stay live.
const lockWhenReadOnly = (items: RibbonItem[]) => {
    for (const item of items) {
        if (item.type != 'separator') item.lockedWhenReadOnly = true;
    }
};

lockWhenReadOnly([
    ...historyItems,
    ...textItems.filter((item) => item !== copyFormattingItem),
    ...paragraphItems.filter((item) => item !== showPageBreaksItem),
    ...tableItems,
    ...imageItems,
    ...pickFrom(clipboardItems, 'cut', 'paste', 'pasteSpecial'),
    ...pickFrom(
        insertItems,
        'insertLink',
        'removeLink',
        'insertTable',
        'insertImage',
        'blockQuote',
        'tableOfContents',
        'removeToc',
        'insertFootnote'
    ),
]);

const withoutSeparators = (items: RibbonItem[]): RibbonItem[] =>
    items.filter((item) => item.type != 'separator');

const MAIN_SOURCE = withoutSeparators([...textItems, ...paragraphItems, ...insertItems]);

const pick = (...keys: string[]): RibbonItem[] => pickFrom(MAIN_SOURCE, ...keys);

// Fixed home on right; same on all tabs.
const quickItems: RibbonItem[] = [
    ...historyItems,
    separator('quick-1'),
    ...clipboardItems,
    separator('quick-2'),
    ...pickFrom(viewItems, 'zoom', 'darkMode', 'fullscreen'),
    separator('quick-3'),
    ...pickFrom(viewItems, 'importWord', 'htmlSource', 'exportWord', 'exportHtml'),
    separator('quick-4'),
    ...pickFrom(viewItems, 'shortcuts'),
    separator('quick-5'),
    findItem,
];

// One curated row of everyday controls.
const mainItems: RibbonItem[] = [
    ...pick('copyFormatting', 'pasteFormatting'),
    separator('main-1'),
    ...pick('bold', 'italic', 'underline'),
    separator('main-2'),
    ...pick('font', 'fontSize', 'increaseFontSize', 'decreaseFontSize'),
    ...pick('headingLevel'),
    separator('main-3'),
    ...pick('textColor', 'backgroundColor'),
    separator('main-4'),
    ...pick(
        'bulletedList',
        'numberedList',
        'bulletedListStyle',
        'numberedListStyle',
        'multilevelList',
        'listStartNumber',
        'listMarkerStyle'
    ),
    separator('main-4b'),
    ...pick('decreaseIndent', 'increaseIndent'),
    separator('main-5'),
    ...pick('lineSpacing', 'paragraphSpacing', 'characterSpacing'),
    separator('main-5b'),
    ...pick('alignLeft', 'alignCenter', 'alignRight', 'alignJustify'),
    separator('main-6'),
    ...pick('insertLink', 'removeLink', 'insertTable', 'insertImage'),
];

const ITEMS_BY_TAB: Record<RibbonTabId, RibbonItem[]> = {
    main: mainItems,
    text: textItems,
    paragraph: paragraphItems,
    design: designItems,
    layout: LAYOUT_ITEMS_BY_UNIT.cm,
    references: referencesItems,
    insert: insertItems,
    table: tableItems,
    image: imageItems,
};

export const getRibbonItems = (tab: RibbonTabId, unit: MeasurementUnit = 'cm'): RibbonItem[] =>
    tab == 'layout' ? LAYOUT_ITEMS_BY_UNIT[unit] : ITEMS_BY_TAB[tab];

export const getRibbonQuickItems = (): RibbonItem[] =>
    quickItems.filter((item) => !HIDDEN_QUICK_KEYS.has(item.key));

export const getRibbonTrailingItems = (): RibbonItem[] => [variablesPanelItem, highlightVariableItem];

/** Keyboard shortcuts go through the ribbon's own handlers, so a key and its button cannot drift apart. */
export const runRibbonControl = (ctx: RibbonContext, key: string, menuKey?: string) => {
    const item = [...textItems, ...paragraphItems, ...insertItems, ...referencesItems].find(
        (candidate) => candidate.type != 'separator' && candidate.key == key
    );

    if (!item || item.type == 'separator') throw new Error(`Unknown ribbon item "${key}"`);
    if ((ctx.readOnly && item.lockedWhenReadOnly) || item.isDisabledByContext?.(ctx)) return;

    if (item.type == 'button') item.onClick(ctx);
    else if ((item.type == 'menu' || item.type == 'combo') && menuKey !== undefined) item.onSelect(ctx, menuKey);
};

/** A ribbon row without the named controls — how a host says a control does not apply to it. */
export const withoutRibbonKeys = (
    items: RibbonItem[],
    hidden: ReadonlySet<string>
): RibbonItem[] => {
    if (hidden.size == 0) return items;

    const tidy: RibbonItem[] = [];

    for (const item of items) {
        if (item.type != 'separator' && hidden.has(item.key)) continue;

        const previous = tidy[tidy.length - 1];
        if (item.type == 'separator' && (!previous || previous.type == 'separator')) continue;

        tidy.push(item);
    }

    while (tidy.length > 0 && tidy[tidy.length - 1].type == 'separator') tidy.pop();

    return tidy;
};

// Right-click floating toolbar: the handful of formatting controls Word surfaces above its context
// menu.
const miniToolbarItems: RibbonItem[] = [
    ...pick('bold', 'italic', 'underline'),
    separator('mini-1'),
    ...pick('font', 'fontSize'),
    separator('mini-2'),
    ...pick('textColor', 'backgroundColor'),
    separator('mini-3'),
    ...pick('bulletedList', 'numberedList'),
    separator('mini-4'),
    ...pick('alignLeft', 'alignCenter', 'alignRight'),
];

export const getMiniToolbarItems = (): RibbonItem[] => miniToolbarItems;

// Right-click menu: clipboard first (as in every native menu), then the things worth a shortcut
// here — link, comment, find — then, only with the caret in a table, the row/column/merge
// operations.
const mapVariableItem: RibbonItem = {
    type: 'button',
    key: 'mapVariable',
    label: 'Map with variable',
    icon: <IconVariable size={ICON} />,
    showLabel: true,
    lockedWhenReadOnly: true,
    isDisabledByContext: (ctx) => !ctx.hasTextSelection,
    onClick: (ctx) => ctx.dialogs.mapVariable(),
};

const contextMenuItems: RibbonItem[] = [
    ...clipboardItems,
    separator('ctx-1'),
    mapVariableItem,
    separator('ctx-map'),
    ...pick('insertLink', 'removeLink'),
    findItem,
    ...pickFrom(referencesItems, 'newComment'),
];

const tableContextMenuItems: RibbonItem[] = pickFrom(
    tableItems,
    'tableInsert',
    'tableDelete',
    'tableMerge'
);

export const getContextMenuItems = (formatState: ContentModelFormatState): RibbonItem[] =>
    formatState.isInTable
        ? [...contextMenuItems, separator('ctx-2'), ...tableContextMenuItems]
        : contextMenuItems;
