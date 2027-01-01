/*
 * Word's effective paragraph properties as Word resolves them: direct formatting, then the style chain,
 * then the document defaults, each property on its own. docx-preview flattens or drops these.
 */
import type { DocxPackage } from './wordDocument';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export type LineRule = 'auto' | 'exact' | 'atLeast';

export interface MarkFont {
    /** Latin font family, or null to use the paragraph's own. */
    family: string | null;
    sizePt: number | null;
}

export interface WordParagraphFormat {
    styleId: string;
    /** Twips; null when nothing in the chain sets it. */
    line: number | null;
    lineRule: LineRule;
    contextualSpacing: boolean;
    /** Word's widow/orphan control. On unless the chain turns it off. */
    widowControl: boolean;
    /** The paragraph mark's own font: the last line's, and a blank line's only one. */
    mark: MarkFont;
}

interface OwnProps {
    line?: number;
    lineRule?: LineRule;
    contextualSpacing?: boolean;
    widowControl?: boolean;
}

interface StyleEntry {
    basedOn: string | null;
    own: OwnProps;
}

const child = (parent: Element | null | undefined, name: string): Element | null => {
    if (!parent) return null;

    for (const node of Array.from(parent.children)) {
        if (node.namespaceURI == W_NS && node.localName == name) return node;
    }

    return null;
};

const wAttr = (el: Element | null, name: string): string | null =>
    el?.getAttributeNS(W_NS, name) ?? null;

/** An OOXML on/off element: present means on unless its value says otherwise. */
const onOff = (el: Element | null): boolean | undefined => {
    if (!el) return undefined;

    const value = wAttr(el, 'val');
    return value == null || !(value == '0' || value == 'false' || value == 'off');
};

const readOwn = (pPr: Element | null): OwnProps => {
    const own: OwnProps = {};
    const spacing = child(pPr, 'spacing');
    const line = wAttr(spacing, 'line');

    if (line != null && Number.isFinite(Number(line))) {
        own.line = Number(line);
        const rule = wAttr(spacing, 'lineRule');
        own.lineRule = rule == 'exact' || rule == 'atLeast' ? rule : 'auto';
    }

    const contextual = onOff(child(pPr, 'contextualSpacing'));
    if (contextual != undefined) own.contextualSpacing = contextual;

    const widow = onOff(child(pPr, 'widowControl'));
    if (widow != undefined) own.widowControl = widow;

    return own;
};

const themeFonts = (pkg: DocxPackage): { major: string | null; minor: string | null } => {
    const theme = pkg.xml('word/theme/theme1.xml');
    const latin = (scheme: string) =>
        theme
            ?.getElementsByTagNameNS(A_NS, scheme)[0]
            ?.getElementsByTagNameNS(A_NS, 'latin')[0]
            ?.getAttribute('typeface') ?? null;

    return { major: latin('majorFont'), minor: latin('minorFont') };
};

/** The font a run-properties element names directly, without inheritance. */
const readMark = (
    rPr: Element | null,
    theme: { major: string | null; minor: string | null }
): MarkFont => {
    const fonts = child(rPr, 'rFonts');
    const themed = wAttr(fonts, 'asciiTheme');
    const family =
        wAttr(fonts, 'ascii') ??
        (themed ? (themed.startsWith('major') ? theme.major : theme.minor) : null);
    const halfPoints = Number(wAttr(child(rPr, 'sz'), 'val'));

    return {
        family,
        sizePt: Number.isFinite(halfPoints) && halfPoints > 0 ? halfPoints / 2 : null,
    };
};

export type ParagraphFormatResolver = (paragraph: Element) => WordParagraphFormat;

export const createParagraphFormatResolver = (pkg: DocxPackage): ParagraphFormatResolver => {
    const styles = pkg.xml('word/styles.xml');
    const theme = themeFonts(pkg);
    const entries = new Map<string, StyleEntry>();
    let defaultStyle = 'Normal';

    for (const style of Array.from(styles?.getElementsByTagNameNS(W_NS, 'style') ?? [])) {
        if (wAttr(style, 'type') != 'paragraph') continue;

        const id = wAttr(style, 'styleId');
        if (!id) continue;

        const isDefault = wAttr(style, 'default');
        if (isDefault == '1' || isDefault == 'true') defaultStyle = id;

        entries.set(id, {
            basedOn: wAttr(child(style, 'basedOn'), 'val'),
            own: readOwn(child(style, 'pPr')),
        });
    }

    const docDefaults = readOwn(
        child(child(child(styles?.documentElement, 'docDefaults'), 'pPrDefault'), 'pPr')
    );

    const chainCache = new Map<string, OwnProps>();

    /** A style's properties with its base styles' filled in underneath. */
    const resolved = (id: string, seen = new Set<string>()): OwnProps => {
        const cached = chainCache.get(id);
        if (cached) return cached;

        const entry = entries.get(id);
        if (!entry || seen.has(id)) return docDefaults;

        seen.add(id);
        const base = entry.basedOn ? resolved(entry.basedOn, seen) : docDefaults;
        const merged: OwnProps = { ...base, ...defined(entry.own) };

        // Line and its rule travel together: a style naming only a rule keeps its base's value.
        if (entry.own.line == undefined) {
            merged.line = base.line;
            merged.lineRule = base.lineRule;
        }

        chainCache.set(id, merged);
        return merged;
    };

    return (paragraph) => {
        const pPr = child(paragraph, 'pPr');
        const styleId = wAttr(child(pPr, 'pStyle'), 'val') ?? defaultStyle;
        const base = resolved(styleId);
        const own = readOwn(pPr);

        return {
            styleId,
            line: own.line ?? base.line ?? null,
            lineRule: own.line != undefined ? own.lineRule! : (base.lineRule ?? 'auto'),
            contextualSpacing: own.contextualSpacing ?? base.contextualSpacing ?? false,
            widowControl: own.widowControl ?? base.widowControl ?? true,
            mark: readMark(child(pPr, 'rPr'), theme),
        };
    };
};

const defined = (props: OwnProps): OwnProps =>
    Object.fromEntries(Object.entries(props).filter(([, value]) => value !== undefined));
