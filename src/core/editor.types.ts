// A ribbon model of our own rather than roosterjs-react: rendered in Mantine, driving the RoosterJS
// APIs directly.
import type { CSSProperties, ReactNode } from 'react';
import type { ContentModelFormatState, IEditor, ImageEditor } from 'roosterjs-content-model-types';
import type { FindReplaceContext } from 'roosterjs-content-model-plugins';
import type { ImageEditPlugin } from 'roosterjs-content-model-plugins';

import type { MeasurementUnit, PageSetup } from '../features/pagination/pageGeometry';
import type { HeaderFooterState, RunningSlot } from '../features/header-footer/headerFooter';
import type { PageDesign } from '../features/page-design/pageDesign';
import type { UnderlineStyleKey } from '../features/formatting/underlineFormat';

// What the Export HTML menu can download.
export type HtmlExportKind = 'document' | 'complete' | 'canonical';

// RoosterJS's own tabs (Main holds all of them) plus Design and Layout, which act on the page
// rather than the selection.
export type RibbonTabId =
    | 'main'
    | 'text'
    | 'paragraph'
    | 'design'
    | 'layout'
    | 'references'
    | 'insert'
    | 'table'
    | 'image';

export const RIBBON_TABS: { id: RibbonTabId; label: string }[] = [
    { id: 'main', label: 'Main' },
    { id: 'text', label: 'Text' },
    { id: 'paragraph', label: 'Paragraph' },
    { id: 'design', label: 'Design' },
    { id: 'layout', label: 'Layout' },
    { id: 'references', label: 'References' },
    { id: 'insert', label: 'Insert' },
    { id: 'table', label: 'Table' },
    { id: 'image', label: 'Image' },
];

// One per editing surface (body, header, footer); ribbon points to whichever holds the caret.
export interface EditorBundle {
    editor: IEditor;
    imageEditor: ImageEditPlugin;
    findContext: FindReplaceContext;
}

// Ribbon state, not model state: the last line the Table borders dialog applied, so it reopens on
// that choice rather than back at the default.
export interface TableBorderState {
    color: string;
    width: string;
    style: string;
}

interface RibbonDialogs {
    insertLink(): void;
    insertTable(): void;
    insertImageByUrl(): void;
    imageAltText(): void;
    listStartNumber(): void;
    listMarkerStyle(): void;
    tableTitle(): void;
    footnote(): void;
    comment(): void;
    findReplace(): void;
    htmlSource(): void;
    shortcuts(): void;
    pageSetup(): void;
    watermark(): void;
    runningPages(): void;
    pageNumbers(): void;
    pageBorders(): void;
    tableBorders(): void;
    tableOfContents(): void;
    mapVariable(): void;
}

export interface RibbonContext {
    editor: IEditor;
    imageEditor: ImageEditor;
    tableBorder: TableBorderState;
    dialogs: RibbonDialogs;
    zoom: number;
    setZoom(scale: number): void;
    isDarkMode: boolean;
    toggleDarkMode(): void;
    isFullscreen: boolean;
    toggleFullscreen(): void;
    isVariablesPanelOpen: boolean;
    toggleVariablesPanel(): void;
    hasTextSelection: boolean;
    exportHtml(kind: HtmlExportKind): void;
    exportWord(): void;
    isExportingWord: boolean;
    importWord(): void;
    isImportingWord: boolean;
    copyFormatting(): void;
    pasteFormatting(): void;
    hasCopiedFormatting: boolean;
    /** True while the host has locked the document; items flagged `lockedWhenReadOnly` disable. */
    readOnly: boolean;

    pageSetup: PageSetup;
    applyPageSetup(patch: Partial<PageSetup>): void;
    unit: MeasurementUnit;
    setUnit(unit: MeasurementUnit): void;
    insertPageBreak(): void;
    insertTextBox(): void;
    floatImage(): void;
    inlineImage(): void;
    canFloatImage: boolean;
    canInlineImage: boolean;

    pageDesign: PageDesign;
    applyPageDesign(patch: Partial<PageDesign>): void;

    showMarginGuides: boolean;
    toggleMarginGuides(): void;
    isPrintLayout: boolean;
    togglePrintLayout(): void;
    /** Page Break / Section Break markers on the canvas; presentation only, never in the document. */
    showPageBreaks: boolean;
    toggleShowPageBreaks(): void;

    showVariableHighlight: boolean;
    toggleVariableHighlight(): void;

    headerFooter: HeaderFooterState;
    /** The page a header/footer preset applies to: the one being edited, else the current one. */
    runningTargetPage(slot: RunningSlot): number;
    applyRunningPreset(slot: RunningSlot, preset: string): void;
    applyPageNumber(key: string): void;
    editingRunning: RunningSlot | null;
    closeRunning(): void;
    pageCount: number;
    currentPage: number;
    fitZoom(mode: 'page' | 'width'): void;

    footnoteCount: number;
    insertFootnote(): void;
    gotoPreviousFootnote(): void;
    gotoNextFootnote(): void;
    commentCount: number;
    gotoPreviousComment(): void;
    gotoNextComment(): void;
    addComment(): void;
    hasCommentSelection: boolean;
    hasToc: boolean;
    removeToc(): void;
    isCommentsPanelOpen: boolean;
    toggleCommentsPanel(): void;

    underline: { style: UnderlineStyleKey; color: string; active: boolean };
    applyUnderlineStyle(style: UnderlineStyleKey, color: string): void;
    applyUnderlineColor(color: string): void;
    toggleUnderline(): void;
    removeUnderline(): void;
}

export interface RibbonMenuItem {
    key: string;
    label: string;
    divider?: boolean;
    labelStyle?: CSSProperties;
    /** A CSS border style to draw as a line in place of the label ("none" keeps the label). */
    lineStyle?: string;
}

interface RibbonItemBase {
    key: string;
    label: string;
    /** Shown in place of `label` while the item is active, e.g. Show Comments → Hide Comments. */
    activeLabel?: string;
    icon?: ReactNode;
    activeIcon?: ReactNode;
    showLabel?: boolean;
    accent?: boolean;
    filled?: boolean;
    /** Subtle while off, solid theme fill while on (a view toggle such as Highlight Variable). */
    filledWhenActive?: boolean;
    /** A host item is placed just before the built-in quick or trailing item with this key. */
    placeBefore?: string;
    /** A destructive control (clear, remove): a light red button. */
    danger?: boolean;
    /** Changes the document or its layout, so it disables while the context is read-only. */
    lockedWhenReadOnly?: boolean;
    /** Stays in the previous control's group instead of starting a group of its own. */
    joinPrevious?: boolean;
    isChecked?(state: ContentModelFormatState): boolean;
    isActive?(ctx: RibbonContext): boolean;
    isDisabled?(state: ContentModelFormatState): boolean;
    isDisabledByContext?(ctx: RibbonContext): boolean;
    isBusy?(ctx: RibbonContext): boolean;
    /** Shown in a tooltip that stays open for as long as isBusy holds, e.g. "PDF is being generated, please wait…". */
    busyLabel?: string;
}

interface RibbonButtonItem extends RibbonItemBase {
    type: 'button';
    onClick(ctx: RibbonContext): void;
}

export interface RibbonGalleryEntry {
    key: string;
    label: string;
    /** A second, dimmer line under the label, such as a paper's dimensions. */
    detail?: string;
    thumbnail: ReactNode;
}

export interface RibbonGallery {
    /** A section with an empty label has no heading, only a rule above it. */
    sections: { label: string; entries: RibbonGalleryEntry[] }[];
    columns: number;
    /** One labelled row per entry, picture first, instead of a grid of bare thumbnails. */
    labels?: boolean;
}

export interface RibbonMenuItemGroup extends RibbonItemBase {
    type: 'menu';
    items: RibbonMenuItem[];
    /** Thumbnails in labelled sections, shown in place of the text list. */
    gallery?: RibbonGallery;
    /** How tall the dropdown grows before it scrolls, where the default is too short. */
    menuMaxHeight?: number;
    onSelect(ctx: RibbonContext, key: string): void;
    /** Entries that are switched on, ticked in a gallery, for menus of independent toggles. */
    getCheckedKeys?(state: ContentModelFormatState): string[];
    getSelectedKey?(state: ContentModelFormatState): string | undefined;
    /** Gallery entries shown greyed and not pickable, read each time the menu opens. */
    getDisabledKeys?(ctx: RibbonContext): readonly string[];
    getActiveKey?(ctx: RibbonContext): string | undefined;
    menuWidth?: number;
    scrollable?: boolean;
    /** Makes a split button: the icon runs this directly, the arrow opens the menu. */
    onMain?(ctx: RibbonContext): void;
}

// A Word-style field: the value sits in a bordered box that opens the menu, for font name and size,
// where reading the current value back matters.
export interface RibbonComboItem extends RibbonItemBase {
    type: 'combo';
    items: RibbonMenuItem[];
    getItems?(ctx: RibbonContext | null): RibbonMenuItem[];
    onSelect(ctx: RibbonContext, key: string): void;
    getDisplayValue(state: ContentModelFormatState, ctx: RibbonContext | null): string;
    getSelectedKey?(state: ContentModelFormatState, ctx: RibbonContext | null): string | undefined;
    caption?: string;
    width: number;
    menuWidth?: number;
    placeholder?: string;
    searchable?: boolean;
    filterInput?(input: string): string;
    inputMode?: 'text' | 'decimal';
    parseCustomValue?(input: string, ctx: RibbonContext | null): string | null;
}

export type RibbonPalette = 'text' | 'background' | 'page';

export interface RibbonColorItem extends RibbonItemBase {
    type: 'color';
    palette: RibbonPalette;
    getActiveColor?(ctx: RibbonContext): string | undefined;
    onPick(ctx: RibbonContext, color: string): void;
    /** Shows a hovered swatch on the document without applying it; null clears. */
    onPreview?(ctx: RibbonContext, color: string | null): void;
}

interface RibbonSeparatorItem {
    type: 'separator';
    key: string;
}

// Word's underline split button: the "U" toggles the last style used, the arrow opens the
// style/color menu.
export interface RibbonUnderlineItem extends RibbonItemBase {
    type: 'underline';
}

export type RibbonItem =
    | RibbonButtonItem
    | RibbonMenuItemGroup
    | RibbonComboItem
    | RibbonColorItem
    | RibbonUnderlineItem
    | RibbonSeparatorItem;

export const separator = (key: string): RibbonSeparatorItem => ({ type: 'separator', key });
