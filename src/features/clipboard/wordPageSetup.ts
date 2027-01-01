/*
 * Word's page geometry, read from the clipboard.
 *
 * Word states the page it laid its content out on in an `@page` rule:
 *
 *   @page WordSection1
 *       {size:595.3pt 841.9pt;
 *        margin:69.45pt 54.7pt 76.0pt 56.7pt;
 *        mso-header-margin:36.0pt;
 *        mso-footer-margin:36.0pt;}
 *
 * Nothing downstream ever sees it. RoosterJS collects the clipboard's global CSS
 * with `retrieveCssRules`, which keeps only `CSSRule.STYLE_RULE` entries, so an
 * `@page` rule — a `CSSPageRule` — is dropped before any plugin is offered it.
 * The paste then lays the content out on the editor's own page instead, and a
 * column even slightly narrower than Word's rewraps every paragraph and walks
 * the page boundaries out of step with the source document.
 *
 * This reads that rule straight from the clipboard HTML and returns it as the
 * editor's own PageSetup, which is the same shape the DOCX importer produces
 * from `w:pgSz`/`w:pgMar`. The importer is not touched: it has its own reader
 * for the package, and this one only ever looks at a clipboard string.
 */
import { PAGE_SIZES } from '../pagination/pageGeometry';
import type { Margins, Orientation, PageSetup, PageSizeId, Twips } from '../pagination/pageGeometry';

/** Word writes these lengths in points; the editor keeps twips. */
const TWIPS_PER_POINT = 20;

const UNIT_TO_POINTS: Record<string, number> = {
    pt: 1,
    in: 72,
    cm: 72 / 2.54,
    mm: 72 / 25.4,
    pc: 12,
    px: 72 / 96,
};

const LENGTH = /^(-?(?:\d+\.?\d*|\.\d+))\s*(pt|in|cm|mm|pc|px)?$/i;

/** A CSS length as twips, or null when it is not one. */
const toTwips = (value: string | undefined): Twips | null => {
    const match = LENGTH.exec((value ?? '').trim());
    if (!match) return null;

    const number = Number.parseFloat(match[1]);
    if (!Number.isFinite(number)) return null;

    const points = number * (UNIT_TO_POINTS[(match[2] ?? 'pt').toLowerCase()] ?? 1);

    return Math.round(points * TWIPS_PER_POINT);
};

/**
 * The declarations of every `@page` rule in the clipboard HTML, in order.
 *
 * The rule is read out of the markup rather than a stylesheet because that is
 * the only place it survives: the browser parses it into a CSSPageRule that the
 * paste pipeline discards. Quoting is tracked so a value containing a brace or a
 * semicolon cannot end the block early.
 */
export const readPageRules = (html: string | null | undefined): Record<string, string>[] => {
    if (!html) return [];

    const rules: Record<string, string>[] = [];
    const start = /@page\b[^{]*\{/gi;

    for (let match = start.exec(html); match; match = start.exec(html)) {
        const body = readBlock(html, start.lastIndex - 1);
        if (!body) break;

        rules.push(readDeclarations(body.text));
        start.lastIndex = body.end + 1;
    }

    return rules;
};

const readBlock = (css: string, open: number): { text: string; end: number } | null => {
    let quote: string | null = null;

    for (let i = open; i < css.length; i++) {
        const char = css[i];

        if (quote) {
            if (char == '\\') i++;
            else if (char == quote) quote = null;
            continue;
        }

        if (char == '"' || char == "'") quote = char;
        else if (char == '}') return { text: css.slice(open + 1, i), end: i };
    }

    return null;
};

const readDeclarations = (body: string): Record<string, string> => {
    const out: Record<string, string> = {};

    for (const part of body.split(';')) {
        const colon = part.indexOf(':');
        if (colon < 0) continue;

        const name = part.slice(0, colon).trim().toLowerCase();
        const value = part.slice(colon + 1).trim();

        if (name && value) out[name] = value;
    }

    return out;
};

/** The four sides of a CSS `margin` shorthand, in CSS order. */
const readMargins = (value: string | undefined): Margins | null => {
    const parts = (value ?? '').trim().split(/\s+/).filter(Boolean);
    if (!parts.length) return null;

    const sides = [
        parts[0],
        parts[1] ?? parts[0],
        parts[2] ?? parts[0],
        parts[3] ?? parts[1] ?? parts[0],
    ].map(toTwips);

    if (sides.some((side) => side == null || side < 0)) return null;

    const [top, right, bottom, left] = sides as Twips[];

    return { top, right, bottom, left };
};

const PAGE_SIZE_TOLERANCE_TWIPS = 20;

/**
 * The named page size matching these dimensions, or a custom one. Mirrors what
 * the DOCX importer does with `w:pgSz` so a document opened either way lands on
 * the same named size rather than an equivalent custom one.
 */
const matchPageSize = (
    width: Twips,
    height: Twips,
    orientation: Orientation
): PageSizeId => {
    const [portraitWidth, portraitHeight] =
        orientation == 'landscape' ? [height, width] : [width, height];

    let best: { id: PageSizeId; delta: number } | null = null;

    for (const size of PAGE_SIZES) {
        const delta =
            Math.abs(size.width - portraitWidth) + Math.abs(size.height - portraitHeight);

        if (
            Math.abs(size.width - portraitWidth) <= PAGE_SIZE_TOLERANCE_TWIPS &&
            Math.abs(size.height - portraitHeight) <= PAGE_SIZE_TOLERANCE_TWIPS &&
            (!best || delta < best.delta)
        ) {
            best = { id: size.id, delta };
        }
    }

    return best?.id ?? 'custom';
};

export interface WordPageSetup {
    pageSetup: PageSetup;
    /** True when the clipboard declared more than one page geometry. */
    multipleSections: boolean;
}

/**
 * The page Word laid this clipboard content out on.
 *
 * Where the clipboard declares several pages — a document with more than one
 * section — the last one wins, which is the rule the DOCX importer already
 * applies for the same ambiguity, so both entry points resolve it the same way.
 * Returns null when the clipboard says nothing usable, leaving the editor's own
 * page setup alone.
 */
export const readWordPageSetup = (html: string | null | undefined): WordPageSetup | null => {
    const rules = readPageRules(html).filter((rule) => rule.size || rule.margin);
    const rule = rules[rules.length - 1];

    if (!rule) return null;

    const [rawWidth, rawHeight] = (rule.size ?? '').trim().split(/\s+/);
    const width = toTwips(rawWidth);
    const height = toTwips(rawHeight);
    const margins = readMargins(rule.margin);

    if (width == null || height == null || width <= 0 || height <= 0 || !margins) return null;

    const orientation: Orientation = width > height ? 'landscape' : 'portrait';
    const sizeId = matchPageSize(width, height, orientation);

    const [portraitWidth, portraitHeight] =
        orientation == 'landscape' ? [height, width] : [width, height];

    const header = toTwips(rule['mso-header-margin']);
    const footer = toTwips(rule['mso-footer-margin']);

    return {
        multipleSections: rules.length > 1,
        pageSetup: {
            sizeId,
            orientation,
            margins,
            ...(header == null ? {} : { headerDistance: header }),
            ...(footer == null ? {} : { footerDistance: footer }),
            ...(sizeId == 'custom'
                ? { customWidth: portraitWidth, customHeight: portraitHeight }
                : {}),
        },
    };
};
