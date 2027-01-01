// Running headers and footers store HTML and resolve page fields when each sheet is painted.
// The body template never includes running chrome; it is rendered separately per sheet.
import { createRuleId, describePageSpans, normalizeSpans, resolvePageRule } from '../page-design/pageDesign';
import type { PageSpan } from '../page-design/pageDesign';
import { PAGES_FIELD, PAGE_FIELD, parseNumbering, serializeNumbering } from '../page-numbers/pageNumbering';
import type { PageNumbering } from '../page-numbers/pageNumbering';

export { PAGES_FIELD, PAGE_FIELD };

export type RunningSlot = 'header' | 'footer';

/**
 * Pages with their own header or footer; later rules win where they overlap. A slot left unset
 * keeps the document's, and '' prints none there.
 */
export interface RunningRule {
    id: string;
    spans: PageSpan[];
    header?: string;
    footer?: string;
}

export interface HeaderFooterState {
    header: string;
    footer: string;
    rules?: RunningRule[];
    /** How the page numbers in the header and footer count; absent for 1, 2, 3 on every page. */
    numbering?: PageNumbering;
}

export const EMPTY_HEADER_FOOTER: HeaderFooterState = { header: '', footer: '' };

export const RUNNING_LABELS: Record<RunningSlot, string> = {
    header: 'Header',
    footer: 'Footer',
};

export const PAGE_NUMBER_FORMATS = {
    plain: PAGE_FIELD,
    pageOf: `Page ${PAGE_FIELD} of ${PAGES_FIELD}`,
    accentBar: `${PAGE_FIELD} | Page`,
} as const;

export type PageNumberFormat = keyof typeof PAGE_NUMBER_FORMATS;

export const BLANK_RUNNING = '<p></p>';

export const THREE_COLUMN_RUNNING =
    '<div><span data-kvmb-col="left">[Type here]</span><span data-kvmb-col="center">[Type here]</span>' +
    '<span data-kvmb-col="right">[Type here]</span></div>';

export const hasRunningContent = (html: string): boolean => {
    if (!html) return false;

    const stripped = html
        .replace(/<br\s*\/?>/gi, '')
        .replace(/&nbsp;/gi, ' ')
        .replace(/<[^>]+>/g, '')
        .trim();

    return stripped.length > 0 || /<(img|table|hr|svg)\b|data-kvmb-col/i.test(html);
};

export const runningInset = (margin: number): number => Math.max(4, Math.round(margin / 3));

export const RUNNING_SLOTS: readonly RunningSlot[] = ['header', 'footer'];

export const createRunningRule = (patch: Partial<RunningRule> = {}): RunningRule => ({
    id: createRuleId('hf'),
    spans: [],
    ...patch,
});

/** The rule whose own header or footer prints on a page, or null where the document's does. */
export const runningRuleAt = (
    state: HeaderFooterState,
    slot: RunningSlot,
    pageIndex: number,
    pageCount: number
): RunningRule | null =>
    resolvePageRule(state.rules ?? [], (rule) => rule[slot] !== undefined, pageIndex, pageCount);

/** What prints in a slot on one page, and the rule it comes from (null for the document's). */
export const runningOnPage = (
    state: HeaderFooterState,
    slot: RunningSlot,
    pageIndex: number,
    pageCount: number
): { html: string; rule: string | null } => {
    const rule = runningRuleAt(state, slot, pageIndex, pageCount);

    return { html: rule ? rule[slot] ?? '' : state[slot], rule: rule?.id ?? null };
};

export const runningHtmlAt = (
    state: HeaderFooterState,
    slot: RunningSlot,
    pageIndex: number,
    pageCount: number
): string => runningOnPage(state, slot, pageIndex, pageCount).html;

/** `state` with the header or footer that prints on the page replaced, whichever one that is. */
export const setRunningAt = (
    state: HeaderFooterState,
    slot: RunningSlot,
    pageIndex: number,
    pageCount: number,
    html: string
): HeaderFooterState => {
    const rule = runningRuleAt(state, slot, pageIndex, pageCount);

    return rule
        ? {
              ...state,
              rules: (state.rules ?? []).map((entry) =>
                  entry.id == rule.id ? { ...entry, [slot]: html } : entry
              ),
          }
        : { ...state, [slot]: html };
};

/** Every header and footer the document holds, the document's own and each rule's, through `map`. */
export const mapRunning = (
    state: HeaderFooterState,
    map: (html: string) => string
): HeaderFooterState => ({
    ...state,
    header: map(state.header),
    footer: map(state.footer),
    ...(state.rules
        ? {
              rules: state.rules.map((rule) => ({
                  ...rule,
                  ...(rule.header === undefined ? {} : { header: map(rule.header) }),
                  ...(rule.footer === undefined ? {} : { footer: map(rule.footer) }),
              })),
          }
        : {}),
});

/** The editing tag: which pages an edit to this header or footer reaches. */
export const runningEditLabel = (
    state: HeaderFooterState,
    slot: RunningSlot,
    rule: RunningRule | null,
    pageCount: number
): string => {
    if (rule) return `${RUNNING_LABELS[slot]} · ${describePageSpans(rule.spans, pageCount)}`;

    return state.rules?.some((entry) => entry[slot] !== undefined)
        ? `${RUNNING_LABELS[slot]} · Other pages`
        : RUNNING_LABELS[slot];
};

export const runningHtmls = (state: HeaderFooterState): string[] => [
    state.header,
    state.footer,
    ...(state.rules ?? []).flatMap((rule) => [rule.header ?? '', rule.footer ?? '']),
];

// The running regions are not part of the editable body, so they only survive a
// save if they travel with it — the same wrapper attributes the page setup uses.
const RUNNING_ATTRS: Record<RunningSlot, string> = {
    header: 'data-kvmb-header',
    footer: 'data-kvmb-footer',
};

const RULES_ATTR = 'data-kvmb-running-rules';

export const serializeHeaderFooter = (state: HeaderFooterState): Record<string, string> => {
    const attrs: Record<string, string> = {};

    for (const slot of RUNNING_SLOTS) {
        if (hasRunningContent(state[slot])) attrs[RUNNING_ATTRS[slot]] = state[slot];
    }

    if (state.rules?.length) attrs[RULES_ATTR] = JSON.stringify(state.rules);

    return { ...attrs, ...serializeNumbering(state.numbering) };
};

const readRules = (raw: string | null | undefined): RunningRule[] => {
    if (!raw) return [];

    try {
        const parsed: unknown = JSON.parse(raw);
        if (!Array.isArray(parsed)) return [];

        return parsed.flatMap((entry: Partial<RunningRule>) => {
            if (!entry || typeof entry != 'object' || !Array.isArray(entry.spans)) return [];

            return [
                createRunningRule({
                    ...(typeof entry.id == 'string' && entry.id ? { id: entry.id } : {}),
                    spans: normalizeSpans(entry.spans.filter((span) => span && typeof span.from == 'number')),
                    ...(typeof entry.header == 'string' ? { header: entry.header } : {}),
                    ...(typeof entry.footer == 'string' ? { footer: entry.footer } : {}),
                }),
            ];
        });
    } catch {
        return [];
    }
};

export const parseHeaderFooter = (source: Element | null): HeaderFooterState => {
    const rules = readRules(source?.getAttribute(RULES_ATTR));
    const numbering = parseNumbering(source);

    return {
        header: source?.getAttribute(RUNNING_ATTRS.header) ?? '',
        footer: source?.getAttribute(RUNNING_ATTRS.footer) ?? '',
        ...(rules.length ? { rules } : {}),
        ...(numbering ? { numbering } : {}),
    };
};
