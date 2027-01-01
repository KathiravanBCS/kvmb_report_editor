/*
 * Layout-only elements the layout engine inserts to push following content onto
 * the next page. They never reach the content model (see
 * PAGINATION_DOM_TO_MODEL_OPTIONS). Each spacer's size lives in custom properties
 * on the spacer itself, written only inside protectModelCache: on the root they
 * were inherited by the whole document, and every write restyled all of it.
 *
 * Every offset is mirrored in the store, so the engine reads sizes from JS and
 * never from the CSSOM. That is what lets a pass batch all its writes after all
 * its reads.
 */
import { createDomToModelContext } from 'roosterjs-content-model-dom';

import { protectModelCacheAround } from '../content-model/modelCache';

import type { DomToModelOption, ElementProcessor } from 'roosterjs-content-model-types';

export const SPACER_ATTR = 'data-kvmb-pagebreak';

const SLOT_ATTR = 'data-kvmb-pagebreak-slot';

/*
 * A repeated table header row wears SPACER_ATTR too, so that every filter which
 * already drops pagination artifacts drops it as well (see
 * tables/repeatHeader.ts). It is not a spacer, though: it carries no slot and
 * its height is real content height rather than an offset the engine applies. So
 * every query in this file and in measure.ts selects on the kinds the store owns
 * rather than on the bare attribute — a clone adopted into the registry would be
 * handed a slot, then deleted by reconcile() for not having one.
 */
export const SPACER_SELECTOR =
    `[${SPACER_ATTR}="soft"],[${SPACER_ATTR}="line"],[${SPACER_ATTR}="row"]`;

export type SpacerKind = 'soft' | 'line' | 'row';

/** The `display` each spacer kind uses while it is carrying an offset. */
const ACTIVE_DISPLAY: Record<SpacerKind, string> = {
    soft: 'flow-root',
    // Intra-paragraph break: a float, so `clear: both` pushes the next line box down.
    line: 'block',
    row: 'flow-root',
};

const SPACER_BASE =
    'margin:0;padding:0;border:0;background:transparent;user-select:none;pointer-events:none';

const heightVar = (slot: number) => `--kvmb-pb-${slot}`;
const displayVar = (slot: number) => `--kvmb-pb-${slot}-d`;
/** Line spacers only: where the excluded band begins within the spacer's box. */
const bandVar = (slot: number) => `--kvmb-pb-${slot}-y`;

interface SpacerState {
    slot: number;
    kind: SpacerKind;
    /** Layout height the spacer currently contributes, in CSS px. */
    offset: number;
    /** Line spacers only: distance from the spacer's top to the excluded band. */
    band: number;
    /** Line spacers only: how far the lines below really move, half a leading more than `offset`. */
    shift?: number;
}

const slotOf = (spacer: HTMLElement): number => Number(spacer.getAttribute(SLOT_ATTR) ?? -1);

/**
 * One registry per editor root. Owns slot recycling and the authoritative copy
 * of every spacer's size.
 */
export class SpacerStore {
    private readonly state = new WeakMap<HTMLElement, SpacerState>();
    private readonly allocated = new Set<number>();
    private readonly free: number[] = [];
    private next = 0;

    constructor(private readonly root: HTMLElement) {}

    /** Layout height `spacer` contributes right now. Reads no DOM. */
    offsetOf(spacer: HTMLElement): number {
        return this.state.get(spacer)?.offset ?? 0;
    }

    /** How far `spacer` moves the content after it; for a line spacer, see SpacerState.shift. */
    shiftOf(spacer: HTMLElement): number {
        const state = this.state.get(spacer);
        return state?.shift ?? state?.offset ?? 0;
    }

    bandOf(spacer: HTMLElement): number {
        return this.state.get(spacer)?.band ?? 0;
    }

    kindOf(spacer: HTMLElement): SpacerKind {
        return this.state.get(spacer)?.kind ?? 'soft';
    }

    /** Every live spacer, in document order. One query, no layout. */
    inDocumentOrder(): HTMLElement[] {
        return Array.from(this.root.querySelectorAll<HTMLElement>(SPACER_SELECTOR));
    }

    createSoft(): HTMLElement {
        return this.prepare(this.root.ownerDocument.createElement('span'), 'soft', '');
    }

    /*
     * An intra-paragraph break as a shaped float, not a text-node split.
     * Splitting the node would put the paragraph into the content model as two
     * Text segments where it held one. A float can sit at the paragraph start
     * and use shape-outside to exclude the band [y, y+gap], reproducing one gap
     * at a chosen line without touching a character; clear:both stacks one float
     * per break, so a paragraph spanning several pages composes.
     */
    createLine(): HTMLElement {
        const spacer = this.root.ownerDocument.createElement('span');
        const slot = this.claim();

        this.mark(spacer, slot, 'line');
        spacer.setAttribute(
            'style',
            'float:left;clear:both;width:100%;' +
                `display:var(${displayVar(slot)},none);` +
                `height:calc(var(${bandVar(slot)},0px) + var(${heightVar(slot)},0px));` +
                `shape-outside:polygon(0 var(${bandVar(slot)},0px), ` +
                `100% var(${bandVar(slot)},0px), 100% 100%, 0 100%);` +
                SPACER_BASE
        );

        return spacer;
    }

    /*
     * A table row break is an empty tbody, not a spacer tr: tableProcessor
     * builds its model from tableElement.rows, which lists tr only, so an empty
     * tbody contributes no model rows while a spacer tr would parse as a real
     * empty one. A tbody also survives the innerHTML round-trip that undo
     * snapshots perform, where a div gets foster-parented out.
     */
    createRow(): HTMLElement {
        return this.prepare(this.root.ownerDocument.createElement('tbody'), 'row', '');
    }

    /** Write-only. `px <= 0` takes the spacer out of layout entirely. */
    setOffset(spacer: HTMLElement, px: number): void {
        const state = this.state.get(spacer);
        if (!state) return;

        const next = Math.max(0, px);
        state.shift = undefined;
        if (state.offset == next && state.band == 0) return;

        state.offset = next;
        state.band = 0;

        if (next > 0) {
            this.write(spacer, displayVar(state.slot), ACTIVE_DISPLAY[state.kind]);
            this.write(spacer, heightVar(state.slot), `${next}px`);
            this.write(spacer, bandVar(state.slot), '0px');
        } else {
            this.write(spacer, displayVar(state.slot), 'none');
            this.write(spacer, heightVar(state.slot), '0px');
            this.write(spacer, bandVar(state.slot), '0px');
        }
    }

    /**
     * Positions a line spacer's excluded band. `y` is the distance from the
     * spacer's own top to the first line that has to move; `gap` is how far that
     * line travels. Write-only.
     */
    setLineBand(spacer: HTMLElement, y: number, gap: number, shift = gap): void {
        const state = this.state.get(spacer);
        if (!state) return;

        const band = Math.max(0, y);
        const offset = Math.max(0, gap);
        state.shift = Math.max(0, shift);
        if (state.band == band && state.offset == offset) return;

        state.band = band;
        state.offset = offset;

        this.write(spacer, displayVar(state.slot), ACTIVE_DISPLAY.line);
        this.write(spacer, bandVar(state.slot), `${band}px`);
        this.write(spacer, heightVar(state.slot), `${offset}px`);
    }

    /** Frees a spacer's slot. Call before removing it. */
    release(spacer: HTMLElement): void {
        const state = this.state.get(spacer);
        if (!state) return;

        this.state.delete(spacer);

        // Return it once only, or the same slot is handed to two spacers.
        if (this.allocated.delete(state.slot)) this.free.push(state.slot);
    }

    /*
     * Re-derives the registry from the spacers that actually exist. A spacer is
     * absent from the content model, so any model-to-DOM write deletes it
     * without the engine seeing it, leaking its slot and its root properties for
     * the life of the session. On a settled document this touches nothing.
     */
    reconcile(): void {
        const live = new Map<number, HTMLElement>();

        for (const spacer of this.inDocumentOrder()) {
            const slot = slotOf(spacer);

            if (!Number.isInteger(slot) || slot < 0 || live.has(slot)) {
                spacer.remove();
                continue;
            }

            live.set(slot, spacer);

            if (!this.state.has(spacer)) {
                // Survived a DOM round-trip: adopt it, with the size it carries.
                this.state.set(spacer, {
                    slot,
                    kind: (spacer.getAttribute(SPACER_ATTR) as SpacerKind) || 'soft',
                    offset: parseFloat(spacer.style.getPropertyValue(heightVar(slot))) || 0,
                    band: parseFloat(spacer.style.getPropertyValue(bandVar(slot))) || 0,
                });
            }
        }

        for (const slot of Array.from(this.allocated)) {
            if (live.has(slot)) continue;

            this.allocated.delete(slot);
            this.free.push(slot);
        }

        for (const slot of live.keys()) {
            if (this.allocated.has(slot)) continue;

            this.allocated.add(slot);

            const queued = this.free.indexOf(slot);
            if (queued >= 0) this.free.splice(queued, 1);
            if (slot >= this.next) this.next = slot + 1;
        }
    }

    /** Slot registry counters, for diagnostics. */
    stats(): { allocated: number; free: number; next: number } {
        return { allocated: this.allocated.size, free: this.free.length, next: this.next };
    }

    private write(spacer: HTMLElement, name: string, value: string) {
        if (spacer.style.getPropertyValue(name) == value) return;

        spacer.style.setProperty(name, value);
    }

    private claim(): number {
        const slot = this.free.pop() ?? this.next++;
        this.allocated.add(slot);
        return slot;
    }

    private mark(spacer: HTMLElement, slot: number, kind: SpacerKind) {
        spacer.setAttribute(SPACER_ATTR, kind);
        spacer.setAttribute(SLOT_ATTR, String(slot));
        spacer.setAttribute('contenteditable', 'false');
        spacer.setAttribute('aria-hidden', 'true');
        this.state.set(spacer, { slot, kind, offset: 0, band: 0 });
    }

    private prepare(spacer: HTMLElement, kind: SpacerKind, extra: string): HTMLElement {
        const slot = this.claim();

        this.mark(spacer, slot, kind);
        // Written once; later adjustments set the custom properties these resolve.
        spacer.setAttribute(
            'style',
            `display:var(${displayVar(slot)},none);height:var(${heightVar(slot)},0px);` +
                `${extra}${SPACER_BASE}`
        );

        return spacer;
    }
}

const stores = new WeakMap<HTMLElement, SpacerStore>();

export const getSpacerStore = (root: HTMLElement): SpacerStore => {
    let store = stores.get(root);
    if (!store) {
        store = new SpacerStore(root);
        stores.set(root, store);
    }
    return store;
};

/*
 * Stops a plain (non-entity) spacer span from being processed by
 * knownElementProcessor and landing in the model as an empty block that then
 * round-trips back to the DOM as content. createDomToModelContext exposes the
 * default processor map so the override can delegate for every non-spacer element.
 */
const DEFAULT_PROCESSORS = createDomToModelContext().elementProcessors;

const skipSpacers = <T extends HTMLElement>(
    fallback: ElementProcessor<T>
): ElementProcessor<T> => {
    return (group, element, context) => {
        if (element.hasAttribute(SPACER_ATTR)) return;
        fallback(group, element, context);
    };
};

/*
 * A repeated table header row is the one artifact the attribute cannot protect
 * on its own.
 *
 * tableProcessor builds its model straight from `tableElement.rows` and never
 * dispatches a <tr> through elementProcessors at all, so neither override below
 * can reach one — the same reason createRow() makes a row break an empty <tbody>
 * rather than a spacer <tr>. A clone left in place is therefore parsed as a real
 * row: it enters the content model, the undo stack and the Word round-trip, and
 * comes back out as content the user never typed, one per page break, growing
 * every time the model is rebuilt.
 *
 * So the clones are lifted out for the duration of the parse and put straight
 * back. The model sees the table the user actually has; the DOM is unchanged by
 * the time the processor returns. Nothing is lost by hiding them: they are
 * derived data, and the next layout pass rebuilds them from the breaks it finds.
 */
const skipHeaderClones = <T extends HTMLTableElement>(
    fallback: ElementProcessor<T>
): ElementProcessor<T> => {
    return (group, element, context) => {
        const lift = () => {
            const clones: { row: HTMLElement; parent: Node; next: Node | null }[] = [];

            for (const row of Array.from(element.rows)) {
                if (row.getAttribute(SPACER_ATTR) != 'header' || !row.parentNode) continue;

                clones.push({ row, parent: row.parentNode, next: row.nextSibling });
                row.parentNode.removeChild(row);
            }

            try {
                fallback(group, element, context);
            } finally {
                // Restored in reverse, so each row goes back before the sibling
                // that followed it and the original order is recovered exactly.
                for (let index = clones.length - 1; index >= 0; index--) {
                    const { row, parent, next } = clones[index];
                    parent.insertBefore(row, next);
                }
            }
        };

        /*
         * The lift and the restore cancel out, so the document RoosterJS's cache
         * observer would see is the one it started with — but it sees the two
         * halves, not the sum, and a row moving is a mutation it cannot account
         * for, so it drops the model. That reading happens INSIDE
         * createContentModel, just after its own flush, which is the worst
         * possible moment: the cache the parse is about to store is invalidated
         * by the parse itself, and the next structural edit rebuilds the whole
         * document. Hidden, for the same reason the layout pass's writes are.
         */
        protectModelCacheAround(element, lift);
    };
};

/*
 * `entity` is the override that matters: elementProcessor sends every readonly
 * element (a spacer is contenteditable="false" so the caret can't enter it and
 * strand typed text) to elementProcessors.entity before it consults the tag map,
 * so overriding it keeps the spacer out of the model and handleEntity never
 * emits a container or delimiter. `span` is the fallback for a spacer that has
 * somehow lost the attribute. `table` is the separate problem described above.
 */
export const PAGINATION_DOM_TO_MODEL_OPTIONS: DomToModelOption = {
    processorOverride: {
        entity: skipSpacers(DEFAULT_PROCESSORS.entity!),
        span: skipSpacers(DEFAULT_PROCESSORS.span!),
        table: skipHeaderClones(DEFAULT_PROCESSORS.table!),
    },
};
