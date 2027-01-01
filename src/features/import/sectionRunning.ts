/*
 * Headers and footers of a Word document with several sections. Each section prints its own (or the
 * previous section's, or none), but the editor holds one pair and rules for the pages that differ. The
 * pages a section covers are only known once the editor has laid the document out, so the import builds
 * the rules without them and `resolveSectionRunning` places them from where the section breaks landed.
 */
import { createRunningRule, hasRunningContent } from '../header-footer/headerFooter';
import type { RunningRule, RunningSlot } from '../header-footer/headerFooter';
import { createWatermarkRule, normalizeSpans } from '../page-design/pageDesign';
import type { PageSpan, WatermarkRule, WatermarkSetting } from '../page-design/pageDesign';
import type { FloatingObject } from '../floating/model';
import { isHardBreak, isSpacer } from '../pagination/blocks';
import { SECTION_START_ATTR } from './sectionBreaks';
import type { DocxSection } from './wordDocument';

const SLOTS: RunningSlot[] = ['header', 'footer'];

export interface PartRegion {
    html: string;
    objects: FloatingObject[];
    watermark: WatermarkSetting | null;
}

/** The pages of a section a header or footer covers: all of them, or with a different first page, that one and the rest. */
type Part = 'all' | 'first' | 'rest';

interface Unit {
    section: number;
    part: Part;
}

/** What waits for the layout: rules and watermarks with the sections they print on instead of pages. */
export interface PendingSectionRunning {
    rules: { rule: RunningRule; units: Unit[] }[];
    watermarks: { setting: WatermarkSetting; units: Unit[] }[];
}

export interface SectionRunningImport {
    /** The document's own header and footer: what the last section prints, and what a new page after it gets. */
    header: string;
    footer: string;
    objects: FloatingObject[];
    pending: PendingSectionRunning;
}

type References = { default?: string; first?: string };

/** What each section prints in a slot, with Word's inheritance: a section that declares none keeps the previous section's. */
const effectiveReferences = (sections: DocxSection[], slot: RunningSlot): References[] => {
    let inherited: References = {};

    return sections.map((section) => {
        const declared = slot == 'header' ? section.headers : section.footers;

        inherited = {
            default: declared.default ?? declared.even ?? inherited.default,
            first: declared.first ?? inherited.first,
        };

        return inherited;
    });
};

/**
 * Whether the sections do not all print the same thing, which is when one pair for the document is not
 * enough. A later section's own first page counts: only the document's first page has a rule of its own.
 */
export const hasSectionRunning = (sections: DocxSection[]): boolean => {
    if (sections.length < 2) return false;

    return SLOTS.some((slot) => {
        const references = effectiveReferences(sections, slot);

        return references.some(
            (entry, index) =>
                entry.default != references[0].default ||
                sections[index].titlePage != sections[0].titlePage ||
                (index > 0 && sections[index].titlePage) ||
                (sections[index].titlePage && entry.first != references[0].first)
        );
    });
};

interface SlotContent {
    key: string;
    region: PartRegion;
}

const BLANK: PartRegion = { html: '', objects: [], watermark: null };

/** Two slots print the same when they are the same part, or plain text that reads alike. */
const contentKey = (path: string | undefined, region: PartRegion): string =>
    region.objects.length || region.watermark ? `part:${path}` : `html:${hasRunningContent(region.html) ? region.html : ''}`;

export const importSectionRunning = async (
    sections: DocxSection[],
    load: (path: string, sectionIndex: number, slot: RunningSlot) => Promise<PartRegion>
): Promise<SectionRunningImport> => {
    const references = {
        header: effectiveReferences(sections, 'header'),
        footer: effectiveReferences(sections, 'footer'),
    };
    const loaded = new Map<string, Promise<PartRegion>>();

    const regionOf = (slot: RunningSlot, path: string | undefined, sectionIndex: number): Promise<PartRegion> => {
        if (!path) return Promise.resolve(BLANK);

        const id = `${slot}:${path}`;
        if (!loaded.has(id)) loaded.set(id, load(path, sectionIndex, slot));

        return loaded.get(id) as Promise<PartRegion>;
    };

    const groups = new Map<string, { units: Unit[]; content: Record<RunningSlot, SlotContent> }>();
    let last: string | undefined;

    for (const [index, section] of sections.entries()) {
        const parts: Part[] = section.titlePage ? ['first', 'rest'] : ['all'];

        for (const part of parts) {
            const content = {} as Record<RunningSlot, SlotContent>;

            for (const slot of SLOTS) {
                const entry = references[slot][index];
                const path = part == 'first' ? entry.first : entry.default;
                const region = await regionOf(slot, path, index);

                content[slot] = { key: contentKey(path, region), region };
            }

            last = `${content.header.key}|${content.footer.key}`;
            const group = groups.get(last) ?? { units: [], content };

            group.units.push({ section: index, part });
            groups.set(last, group);
        }
    }

    const base = groups.get(last as string)!;
    const objects: FloatingObject[] = [];
    const pending: PendingSectionRunning = { rules: [], watermarks: [] };

    for (const group of groups.values()) {
        const rule = createRunningRule();
        const own = group == base;

        for (const slot of SLOTS) {
            const { key, region } = group.content[slot];
            if (own || key != base.content[slot].key) {
                if (!own) rule[slot] = hasRunningContent(region.html) || region.objects.length ? region.html : '';
                objects.push(...region.objects.map((object) => (own ? object : { ...object, runningRule: rule.id })));
            }
        }

        const setting = group.content.header.region.watermark ?? group.content.footer.region.watermark;

        if (setting) pending.watermarks.push({ setting, units: group.units });
        if (!own) pending.rules.push({ rule, units: group.units });
    }

    const clean = (slot: RunningSlot) => (hasRunningContent(base.content[slot].region.html) ? base.content[slot].region.html : '');

    return { header: clean('header'), footer: clean('footer'), objects, pending };
};

/** The pages a section covers, counting from 1. */
export interface PageRange {
    from: number;
    to: number;
}

/**
 * Where each Word section sits in the laid-out document, read from the page breaks the import tagged:
 * a section begins on the page of the first block after its break. A section whose break was lost has no range.
 */
export const sectionPageRanges = (
    content: HTMLElement,
    pageOf: (element: HTMLElement) => number,
    pageCount: number,
    sectionCount: number
): (PageRange | undefined)[] => {
    const starts: number[] = new Array(sectionCount).fill(0);
    starts[0] = 1;

    for (const mark of Array.from(content.querySelectorAll<HTMLElement>(`[${SECTION_START_ATTR}]`))) {
        const section = Number.parseInt(mark.getAttribute(SECTION_START_ATTR) ?? '', 10) - 1;
        if (!(section > 0 && section < sectionCount)) continue;

        let top: HTMLElement = mark;
        while (top.parentElement && top.parentElement != content) top = top.parentElement;

        let next = top.nextElementSibling as HTMLElement | null;
        while (next && (isSpacer(next) || isHardBreak(next))) next = next.nextElementSibling as HTMLElement | null;

        const page = pageOf(next ?? top);
        if (page > 0) starts[section] = page;
    }

    const ranges: (PageRange | undefined)[] = [];
    let previous = 0;

    for (let section = 0; section < sectionCount; section++) {
        if (!starts[section] || starts[section] <= previous || starts[section] > pageCount) {
            ranges.push(undefined);
            continue;
        }

        ranges.push({ from: starts[section], to: pageCount });
        previous = starts[section];
    }

    // Each section ends where the next one that has a place begins.
    let following: number | undefined;

    for (let section = sectionCount - 1; section >= 0; section--) {
        const range = ranges[section];
        if (!range) continue;

        if (following !== undefined) range.to = following - 1;
        following = range.from;
    }

    return ranges;
};

const spansOf = (units: Unit[], ranges: (PageRange | undefined)[]): PageSpan[] =>
    normalizeSpans(
        units.flatMap(({ section, part }) => {
            const range = ranges[section];
            if (!range) return [];

            const from = part == 'rest' ? range.from + 1 : range.from;
            const to = part == 'first' ? range.from : range.to;

            return from <= to ? [{ from, to }] : [];
        })
    );

/**
 * The rules and watermarks with their pages. One that reaches no page is left out: with no pages a rule
 * would stand for every page.
 */
export const resolveSectionRunning = (
    pending: PendingSectionRunning,
    ranges: (PageRange | undefined)[]
): { rules: RunningRule[]; watermarks: WatermarkRule[] } => ({
    rules: pending.rules
        .map(({ rule, units }) => ({ ...rule, spans: spansOf(units, ranges) }))
        .filter((rule) => rule.spans.length),
    watermarks: pending.watermarks
        .map(({ setting, units }) => createWatermarkRule({ ...setting, spans: spansOf(units, ranges) }))
        .filter((rule) => rule.spans.length),
});
