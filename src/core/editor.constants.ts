// Values mirror RoosterJS so the content model round-trips unchanged.
import { BulletListType, NumberingListType, UnorderedListStyleMap } from 'roosterjs-content-model-dom';

import { COMPANY_GREY, COMPANY_INK, COMPANY_ORANGE } from '../features/formatting/companyColors';
import { OUTLINE_SCHEMES } from '../features/numbering/multilevelNumbering';
import type { OutlineCategory } from '../features/numbering/multilevelNumbering';
import type { RibbonMenuItem, RibbonPalette } from './editor.types';

export const FONTS: { name: string; family: string }[] = [
    { name: 'Arial', family: 'Arial,Helvetica,sans-serif' },
    { name: 'Arial Black', family: "'Arial Black',Arial,sans-serif" },
    { name: 'Calibri', family: 'Calibri,Helvetica,sans-serif' },
    { name: 'Calibri Light', family: "'Calibri Light','Helvetica Light',sans-serif" },
    { name: 'Cambria', family: 'Cambria,Georgia,serif' },
    { name: 'Cambria Math', family: "'Cambria Math',Cambria,Georgia,serif" },
    { name: 'Candara', family: 'Candara,Optima,sans-serif' },
    // Essential for imported memos; missing → renders via fallback stack
    { name: 'Century', family: "Century,'Century Schoolbook',Georgia,serif" },
    { name: 'Century Gothic', family: "'Century Gothic',sans-serif" },
    { name: 'Century Schoolbook', family: "'Century Schoolbook',Century,Georgia,serif" },
    { name: 'Comic Sans MS', family: "'Comic Sans MS',Chalkboard,cursive" },
    { name: 'Consolas', family: 'Consolas,Courier,monospace' },
    { name: 'Constantia', family: "Constantia,'Hoefler Text',serif" },
    { name: 'Corbel', family: 'Corbel,Skia,sans-serif' },
    { name: 'Courier New', family: "'Courier New',monospace" },
    { name: 'Franklin Gothic Book', family: "'Franklin Gothic Book','Avenir Next Condensed',sans-serif" },
    { name: 'Garamond', family: 'Garamond,Georgia,serif' },
    { name: 'Georgia', family: 'Georgia,serif' },
    { name: 'Impact', family: 'Impact,Charcoal,sans-serif' },
    { name: 'Lucida Console', family: "'Lucida Console',Monaco,monospace" },
    { name: 'Lucida Handwriting', family: "'Lucida Handwriting','Apple Chancery',cursive" },
    { name: 'Lucida Sans Unicode', family: "'Lucida Sans Unicode','Lucida Grande',sans-serif" },
    { name: 'Palatino Linotype', family: "'Palatino Linotype','Book Antiqua',Palatino,serif" },
    { name: 'Segoe UI', family: "'Segoe UI','Helvetica Neue',sans-serif" },
    { name: 'Sitka Heading', family: "'Sitka Heading',Cochin,serif" },
    { name: 'Sitka Text', family: "'Sitka Text',Cochin,serif" },
    { name: 'Tahoma', family: 'Tahoma,Geneva,sans-serif' },
    { name: 'Times New Roman', family: "'Times New Roman',Times,serif" },
    { name: 'Trebuchet MS', family: "'Trebuchet MS',Trebuchet,sans-serif" },
    { name: 'Verdana', family: 'Verdana,Geneva,sans-serif' },
];

export const FONT_MENU_ITEMS: RibbonMenuItem[] = FONTS.map((font) => ({
    key: font.family,
    label: font.name,
    labelStyle: { fontFamily: font.family },
}));

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export const FONT_SIZE_MENU_ITEMS: RibbonMenuItem[] = FONT_SIZES.map((size) => ({
    key: `${size}pt`,
    label: `${size}`,
}));

export interface PaletteColor {
    key: string;
    label: string;
    color: string;
}

const TEXT_COLORS: PaletteColor[] = [
    { key: 'lightBlue', label: 'Light blue', color: '#51a7f9' },
    { key: 'lightGreen', label: 'Light green', color: '#6fc040' },
    { key: 'lightYellow', label: 'Light yellow', color: '#f5d427' },
    { key: 'lightOrange', label: 'Light orange', color: '#f3901d' },
    { key: 'lightRed', label: 'Light red', color: '#ed5c57' },
    { key: 'lightPurple', label: 'Light purple', color: '#b36ae2' },
    { key: 'blue', label: 'Blue', color: '#0c64c0' },
    { key: 'green', label: 'Green', color: '#0c882a' },
    { key: 'yellow', label: 'Yellow', color: '#dcbe22' },
    { key: 'orange', label: 'Orange', color: '#de6a19' },
    { key: 'red', label: 'Red', color: '#c82613' },
    { key: 'purple', label: 'Purple', color: '#763e9b' },
    { key: 'darkBlue', label: 'Dark blue', color: '#174e86' },
    { key: 'darkGreen', label: 'Dark green', color: '#0f5c1a' },
    { key: 'darkYellow', label: 'Dark yellow', color: '#c3971d' },
    { key: 'darkOrange', label: 'Dark orange', color: '#be5b17' },
    { key: 'darkRed', label: 'Dark red', color: '#861106' },
    { key: 'darkPurple', label: 'Dark purple', color: '#5e327c' },
    { key: 'darkerBlue', label: 'Darker blue', color: '#002451' },
    { key: 'darkerGreen', label: 'Darker green', color: '#06400c' },
    { key: 'darkerYellow', label: 'Darker yellow', color: '#a37519' },
    { key: 'darkerOrange', label: 'Darker orange', color: '#934511' },
    { key: 'darkerRed', label: 'Darker red', color: '#570606' },
    { key: 'darkerPurple', label: 'Darker purple', color: '#3b204d' },
    { key: 'white', label: 'White', color: '#ffffff' },
    { key: 'lightGray', label: 'Light gray', color: '#cccccc' },
    { key: 'gray', label: 'Gray', color: '#999999' },
    { key: 'darkGray', label: 'Dark gray', color: '#666666' },
    { key: 'darkerGray', label: 'Darker gray', color: '#333333' },
    { key: 'black', label: 'Black', color: '#000000' },
];

const BACKGROUND_COLORS: PaletteColor[] = [
    { key: 'cyan', label: 'Cyan', color: '#00ffff' },
    { key: 'green', label: 'Green', color: '#00ff00' },
    { key: 'yellow', label: 'Yellow', color: '#ffff00' },
    { key: 'orange', label: 'Orange', color: '#ff8000' },
    { key: 'red', label: 'Red', color: '#ff0000' },
    { key: 'magenta', label: 'Magenta', color: '#ff00ff' },
    { key: 'lightCyan', label: 'Light cyan', color: '#80ffff' },
    { key: 'lightGreen', label: 'Light green', color: '#80ff80' },
    { key: 'lightYellow', label: 'Light yellow', color: '#ffff80' },
    { key: 'lightOrange', label: 'Light orange', color: '#ffc080' },
    { key: 'lightRed', label: 'Light red', color: '#ff8080' },
    { key: 'lightMagenta', label: 'Light magenta', color: '#ff80ff' },
    { key: 'white', label: 'White', color: '#ffffff' },
    { key: 'lightGray', label: 'Light gray', color: '#cccccc' },
    { key: 'gray', label: 'Gray', color: '#999999' },
    { key: 'darkGray', label: 'Dark gray', color: '#666666' },
    { key: 'darkerGray', label: 'Darker gray', color: '#333333' },
    { key: 'black', label: 'Black', color: '#000000' },
];

// Office theme colors for page tinting; deliberately paler than highlight palette
export const PAGE_COLORS: PaletteColor[] = [
    { key: 'white', label: 'White', color: '#ffffff' },
    { key: 'black', label: 'Black', color: '#000000' },
    { key: 'themeGray', label: 'Light gray', color: '#e7e6e6' },
    { key: 'darkBlue', label: 'Dark blue', color: '#44546a' },
    { key: 'blue', label: 'Blue', color: '#4472c4' },
    { key: 'orange', label: 'Orange', color: '#ed7d31' },
    { key: 'gray', label: 'Gray', color: '#a5a5a5' },
    { key: 'gold', label: 'Gold', color: '#ffc000' },
    { key: 'lightBlue', label: 'Light blue', color: '#5b9bd5' },
    { key: 'green', label: 'Green', color: '#70ad47' },
    { key: 'darkerBlue', label: 'Darker blue', color: '#264478' },
    { key: 'darkerOrange', label: 'Darker orange', color: '#9e480e' },
    { key: 'white5', label: 'White, darker 5%', color: '#f2f2f2' },
    { key: 'white15', label: 'White, darker 15%', color: '#d9d9d9' },
    { key: 'grayLighter', label: 'Gray, lighter 50%', color: '#ededed' },
    { key: 'darkBlueLighter', label: 'Dark blue, lighter 80%', color: '#d6dce4' },
    { key: 'blueLighter', label: 'Blue, lighter 80%', color: '#d9e2f3' },
    { key: 'orangeLighter', label: 'Orange, lighter 80%', color: '#fbe5d5' },
    { key: 'white10', label: 'White, darker 10%', color: '#e6e6e6' },
    { key: 'white25', label: 'White, darker 25%', color: '#c0c0c0' },
    { key: 'grayLight', label: 'Gray, lighter 40%', color: '#dbdbdb' },
    { key: 'darkBlueLight', label: 'Dark blue, lighter 60%', color: '#adb9ca' },
    { key: 'blueLight', label: 'Blue, lighter 60%', color: '#b4c6e7' },
    { key: 'orangeLight', label: 'Orange, lighter 60%', color: '#f7cbac' },
    { key: 'darkRed', label: 'Dark red', color: '#c00000' },
    { key: 'red', label: 'Red', color: '#ff0000' },
    { key: 'yellow', label: 'Yellow', color: '#ffff00' },
    { key: 'lightGreen', label: 'Light green', color: '#92d050' },
    { key: 'skyBlue', label: 'Light blue', color: '#00b0f0' },
    { key: 'purple', label: 'Purple', color: '#7030a0' },
];

const COMPANY_PALETTE: PaletteColor[] = [
    { key: 'kvmbOrange', label: 'Brand orange', color: COMPANY_ORANGE.toLowerCase() },
    { key: 'kvmbGrey', label: 'Brand grey', color: COMPANY_GREY.toLowerCase() },
    { key: 'kvmbBlack', label: 'Brand black', color: COMPANY_INK.toLowerCase() },
];

/** The company colours first, then the rest of the palette without a second copy of any of them. */
const withCompanyColors = (colors: PaletteColor[]): PaletteColor[] => [
    ...COMPANY_PALETTE,
    ...colors.filter((entry) => !COMPANY_PALETTE.some((own) => own.color == entry.color.toLowerCase())),
];

export const COLOR_PALETTES: Record<
    RibbonPalette,
    { colors: PaletteColor[]; clearLabel: string }
> = {
    text: { colors: withCompanyColors(TEXT_COLORS), clearLabel: 'Automatic' },
    background: { colors: withCompanyColors(BACKGROUND_COLORS), clearLabel: 'No color' },
    page: { colors: withCompanyColors(PAGE_COLORS), clearLabel: 'No color' },
};

export const BULLET_LIST_STYLES: RibbonMenuItem[] = [
    { key: String(BulletListType.Disc), label: 'Disc' },
    { key: String(BulletListType.Dash), label: 'Dash' },
    { key: String(BulletListType.Square), label: 'Square' },
    { key: String(BulletListType.ShortArrow), label: 'Short arrow' },
    { key: String(BulletListType.LongArrow), label: 'Long arrow' },
    { key: String(BulletListType.UnfilledArrow), label: 'Unfilled arrow' },
    { key: String(BulletListType.Hyphen), label: 'Hyphen' },
    { key: String(BulletListType.DoubleLongArrow), label: 'Double long arrow' },
    { key: String(BulletListType.Circle), label: 'Circle' },
    { key: String(BulletListType.BoxShadow), label: 'Box shadow' },
    { key: String(BulletListType.Xrhombus), label: 'X rhombus' },
    { key: String(BulletListType.CheckMark), label: 'Check mark' },
];

/** The CSS list-style keywords among the bullet styles, as the glyph each one draws. */
const KEYWORD_GLYPHS: Record<string, string> = { disc: '•', square: '▪', circle: '○' };

/** The marker a bullet style draws, for the style menu's samples; read from RoosterJS's own map. */
export const bulletGlyph = (key: string): string => {
    const style = UnorderedListStyleMap[Number(key)] ?? '';
    return KEYWORD_GLYPHS[style] ?? style.replace(/^"|\s*"$/g, '');
};

export const NUMBERED_LIST_STYLES: RibbonMenuItem[] = [
    { key: String(NumberingListType.Decimal), label: '1. 2. 3.' },
    { key: String(NumberingListType.DecimalDash), label: '1 - 2 - 3 -' },
    { key: String(NumberingListType.DecimalParenthesis), label: '1) 2) 3)' },
    { key: String(NumberingListType.DecimalDoubleParenthesis), label: '(1) (2) (3)' },
    { key: String(NumberingListType.LowerAlpha), label: 'a. b. c.' },
    { key: String(NumberingListType.LowerAlphaParenthesis), label: 'a) b) c)' },
    { key: String(NumberingListType.LowerAlphaDoubleParenthesis), label: '(a) (b) (c)' },
    { key: String(NumberingListType.LowerAlphaDash), label: 'a - b - c -' },
    { key: String(NumberingListType.UpperAlpha), label: 'A. B. C.' },
    { key: String(NumberingListType.UpperAlphaParenthesis), label: 'A) B) C)' },
    { key: String(NumberingListType.UpperAlphaDoubleParenthesis), label: '(A) (B) (C)' },
    { key: String(NumberingListType.UpperAlphaDash), label: 'A - B - C -' },
    { key: String(NumberingListType.LowerRoman), label: 'i. ii. iii.' },
    { key: String(NumberingListType.LowerRomanParenthesis), label: 'i) ii) iii)' },
    { key: String(NumberingListType.LowerRomanDoubleParenthesis), label: '(i) (ii) (iii)' },
    { key: String(NumberingListType.LowerRomanDash), label: 'i - ii - iii -' },
    { key: String(NumberingListType.UpperRoman), label: 'I. II. III.' },
    { key: String(NumberingListType.UpperRomanParenthesis), label: 'I) II) III)' },
    { key: String(NumberingListType.UpperRomanDoubleParenthesis), label: '(I) (II) (III)' },
    { key: String(NumberingListType.UpperRomanDash), label: 'I - II - III -' },
];

// Chooses numbering scheme for whole list, not marker style for one level
export const MULTILEVEL_LIST_STYLES: RibbonMenuItem[] = [
    ...(['number', 'bullet', 'mixed'] as OutlineCategory[]).flatMap((category, index) => {
        const inCategory = OUTLINE_SCHEMES.filter((scheme) => scheme.category == category);

        if (!inCategory.length) return [];

        return [
            ...(index > 0
                ? [{ key: `divider-${category}`, label: '', divider: true }]
                : []),
            ...inCategory.map((scheme) => ({
                key: scheme.id,
                label: `${scheme.preview}   ·   ${scheme.label}`,
            })),
        ];
    }),
    { key: 'divider-none', label: '', divider: true },
    { key: 'none', label: 'No multilevel list' },
];

export const NORMAL_LINE_HEIGHT = 1.2; // RoosterJS baseline
export const LINE_SPACING_OPTIONS = ['1.0', '1.15', '1.5', '2.0'];

export const findClosestSpacing = (lineHeight?: string): string | undefined => {
    if (!lineHeight || Number.isNaN(+lineHeight)) return undefined;
    const query = +lineHeight / NORMAL_LINE_HEIGHT;
    return LINE_SPACING_OPTIONS.find((option) => Math.abs(query - +option) < 0.05);
};

/** Word's names for the two ratios that have them; the rest read as numbers. */
const LINE_SPACING_LABELS: Record<string, string> = { '1.0': 'Single', '2.0': 'Double' };

export const LINE_SPACING_MENU_ITEMS: RibbonMenuItem[] = LINE_SPACING_OPTIONS.map((option) => ({
    key: option,
    label: LINE_SPACING_LABELS[option] ?? option,
}));

export const lineSpacingLabel = (lineHeight?: string): string => {
    const option = findClosestSpacing(lineHeight);
    return option ? (LINE_SPACING_LABELS[option] ?? option) : '';
};

/** Space after a paragraph, in points — the unit the rest of the ribbon uses. */
export const PARAGRAPH_SPACING_MENU_ITEMS: RibbonMenuItem[] = [
    '0',
    '4',
    '6',
    '8',
    '10',
    '12',
    '16',
    '24',
].map((points) => ({ key: points, label: points }));

/**
 * A paragraph's bottom margin as whole points, whatever unit the model holds it
 * in. Imported Word content arrives in pt, typed CSS often in px (1pt = 1.333px).
 */
export const paragraphSpacingPoints = (margin?: string): string => {
    if (!margin) return '';

    const value = parseFloat(margin);
    if (Number.isNaN(value)) return '';

    return String(Math.round(/px$/i.test(margin) ? value * 0.75 : value));
};

export const BORDER_STYLES: RibbonMenuItem[] = [
    { key: 'solid', label: 'Solid', lineStyle: 'solid' },
    { key: 'dashed', label: 'Dashed', lineStyle: 'dashed' },
    { key: 'dotted', label: 'Dotted', lineStyle: 'dotted' },
    { key: 'double', label: 'Double', lineStyle: 'double' },
    { key: 'groove', label: 'Groove', lineStyle: 'groove' },
    { key: 'ridge', label: 'Ridge', lineStyle: 'ridge' },
    { key: 'inset', label: 'Inset', lineStyle: 'inset' },
    { key: 'outset', label: 'Outset', lineStyle: 'outset' },
    { key: 'none', label: 'None' },
];

export const TABLE_BORDER_WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

export const TABLE_BORDER_WIDTH_ITEMS: RibbonMenuItem[] = TABLE_BORDER_WIDTHS.map((width) => ({
    key: `${width}pt`,
    label: `${width} pt`,
}));

export const IMAGE_BORDER_WIDTH_ITEMS: RibbonMenuItem[] = [1, 2, 3, 4, 5, 6, 8, 10, 12].map((width) => ({
    key: `${width}px`,
    label: `${width} px`,
}));

export const TABLE_BORDER_OPERATIONS: RibbonMenuItem[] = [
    { key: 'allBorders', label: 'All borders' },
    { key: 'noBorders', label: 'No borders' },
    { key: 'outsideBorders', label: 'Outside borders' },
    { key: 'insideBorders', label: 'Inside borders' },
    { key: 'divider-1', label: '', divider: true },
    { key: 'leftBorders', label: 'Left borders' },
    { key: 'rightBorders', label: 'Right borders' },
    { key: 'topBorders', label: 'Top borders' },
    { key: 'bottomBorders', label: 'Bottom borders' },
];

export const IMAGE_SHADOWS: { key: string; label: string; value: string }[] = [
    { key: 'noShadow', label: 'No shadow', value: '' },
    { key: 'bottomRight', label: 'Bottom right', value: '4px 4px 3px #aaaaaa' },
    { key: 'bottom', label: 'Bottom', value: '0px 4px  3px 0px #aaaaaa' },
    { key: 'bottomLeft', label: 'Bottom left', value: '-4px 4px 3px 3px #aaaaaa' },
    { key: 'right', label: 'Right', value: '4px 0px 3px 0px #aaaaaa' },
    { key: 'center', label: 'Center', value: '0px 0px 3px 3px #aaaaaa' },
    { key: 'left', label: 'Left', value: '-4px 0px 3px 0px #aaaaaa' },
    { key: 'topRight', label: 'Top right', value: '4px -4px 3px 3px #aaaaaa' },
    { key: 'top', label: 'Top', value: '0px -4px 3px 0px #aaaaaa' },
    { key: 'topLeft', label: 'Top left', value: '-4px -4px 3px 0px #aaaaaa' },
];

export const ZOOM_LEVELS = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3];

export const ZOOM_OPTIONS: RibbonMenuItem[] = [
    ...ZOOM_LEVELS.map((level) => ({ key: String(level), label: `${Math.round(level * 100)}%` })),
    { key: 'zoom-divider', label: '', divider: true },
    { key: 'fitPage', label: 'Fit page' },
    { key: 'fitWidth', label: 'Fit width' },
];

export const CAPITALIZATION_OPTIONS: RibbonMenuItem[] = [
    { key: 'sentence', label: 'Sentence case' },
    { key: 'lowerCase', label: 'lowercase' },
    { key: 'upperCase', label: 'UPPERCASE' },
    { key: 'capitalize', label: 'Capitalize Each Word' },
];

export const HEADING_OPTIONS: RibbonMenuItem[] = [
    { key: '0', label: 'Normal text' },
    { key: '1', label: 'Heading 1', labelStyle: { fontSize: '1.6em', fontWeight: 700 } },
    { key: '2', label: 'Heading 2', labelStyle: { fontSize: '1.4em', fontWeight: 700 } },
    { key: '3', label: 'Heading 3', labelStyle: { fontSize: '1.25em', fontWeight: 700 } },
    { key: '4', label: 'Heading 4', labelStyle: { fontSize: '1.1em', fontWeight: 700 } },
    { key: '5', label: 'Heading 5', labelStyle: { fontSize: '1em', fontWeight: 700 } },
    { key: '6', label: 'Heading 6', labelStyle: { fontSize: '0.9em', fontWeight: 700 } },
];
