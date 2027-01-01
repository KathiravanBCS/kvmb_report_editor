/*
 * Pairs Word's paragraphs with the blocks the converter rendered for them, so a
 * property docx-preview drops can be read from the package and written onto the
 * right block. Matched by text, then empty runs between two matches by position.
 */
import { MARKER_ATTR } from '../../export/word/importFromWord';

export const RENDERED_BLOCKS = 'p, h1, h2, h3, h4, h5, h6';

const LOOK_AHEAD = 40;

export const PT_TO_PX = 96 / 72;

const collapse = (text: string) => text.replace(/\s+/g, ' ').trim();

export const keyOf = (text: string) =>
    collapse(text)
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, ' ')
        .trim();

/** A `w:p`'s own text, without nested paragraphs or tables. */
export const textOf = (paragraph: Element): string => {
    let text = '';

    const walk = (node: Element) => {
        for (const child of Array.from(node.children)) {
            if (child.localName == 'p' || child.localName == 'tbl') continue;
            if (child.localName == 'delText' || child.localName == 'instrText') continue;

            if (child.localName == 't') {
                text += child.textContent ?? '';
                continue;
            }

            walk(child);
        }
    };

    walk(paragraph);

    return text;
};

/** A rendered block's text, without the numbering marker the converter materialised. */
export const renderedText = (el: Element): string => {
    let text = '';

    for (const node of Array.from(el.childNodes)) {
        if (node.nodeType == Node.TEXT_NODE) {
            text += node.textContent ?? '';
            continue;
        }

        if (node.nodeType != Node.ELEMENT_NODE) continue;
        if ((node as Element).hasAttribute(MARKER_ATTR)) continue;

        text += renderedText(node as Element);
    }

    return text;
};

/** [source index, rendered index] pairs. */
export const align = (source: { key: string }[], keys: string[]): [number, number][] => {
    const anchors: [number, number][] = [];
    let cursor = 0;

    for (let index = 0; index < source.length; index++) {
        const key = source[index].key;
        if (!key) continue;

        for (let probe = cursor; probe < keys.length && probe < cursor + LOOK_AHEAD; probe++) {
            if (keys[probe] == key) {
                anchors.push([index, probe]);
                cursor = probe + 1;
                break;
            }
        }
    }

    const pairs: [number, number][] = [...anchors];

    const gaps: [number, number, number, number][] = [];
    let previous: [number, number] = [-1, -1];

    for (const anchor of anchors) {
        gaps.push([previous[0] + 1, anchor[0], previous[1] + 1, anchor[1]]);
        previous = anchor;
    }

    gaps.push([previous[0] + 1, source.length, previous[1] + 1, keys.length]);

    for (const [sourceFrom, sourceTo, renderedFrom, renderedTo] of gaps) {
        if (sourceTo - sourceFrom != renderedTo - renderedFrom) continue;

        for (let offset = 0; offset < sourceTo - sourceFrom; offset++) {
            pairs.push([sourceFrom + offset, renderedFrom + offset]);
        }
    }

    return pairs;
};

/**
 * A CSS length in px. `font-size` arrives in pt and `line-height` in px from the
 * flattener, so the two must never be compared as bare numbers. Relative units
 * resolve against `basePx`; a unitless line-height is a multiple of it.
 */
export const cssLengthPx = (value: string, basePx = 16): number | null => {
    const match = /^(-?[\d.]+)(px|pt|em|rem|%)?$/.exec(value.trim());
    if (!match) return null;

    const amount = Number.parseFloat(match[1]);
    if (!Number.isFinite(amount)) return null;

    switch (match[2]) {
        case 'px':
            return amount;
        case 'pt':
            return amount * PT_TO_PX;
        case '%':
            return (amount / 100) * basePx;
        default:
            return amount * basePx;
    }
};
