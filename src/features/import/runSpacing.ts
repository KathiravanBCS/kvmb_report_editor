/*
 * Word's character spacing (Font > Advanced > Spacing, `w:spacing w:val` on a run, in twentieths of a point).
 * docx-preview reads that element for paragraphs only, so a letter-spaced "P R O P O S A L" arrived as plain
 * text. Before the render each such run is bracketed by two marker characters in its own text, which the
 * render and the flatten carry along like any letters; afterwards the text between them gets its spacing.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

// Zero-width characters only, so the render's tab-stop arithmetic measures the text and nothing else.
const OPEN = '\u2064';
const CLOSE = '\u2063';
const END = '\u2062';
const BIT_0 = '\u200C';
const BIT_1 = '\u200D';
const MINUS = '\u2060';

const MARKER = new RegExp(`${OPEN}((?:${BIT_0}|${BIT_1}|${MINUS})*)${CLOSE}|${END}`, 'g');

const TWIPS_PER_POINT = 20;

/** The spacing as zero-width bits: an optional minus, then the magnitude in binary. */
const encodeTwips = (twips: string): string => {
    const value = Number.parseInt(twips, 10);

    return (value < 0 ? MINUS : '') + Math.abs(value).toString(2).replaceAll('0', BIT_0).replaceAll('1', BIT_1);
};

const decodeTwips = (bits: string): string => {
    const magnitude = Number.parseInt(bits.replaceAll(MINUS, '').replaceAll(BIT_0, '0').replaceAll(BIT_1, '1'), 2);

    return String(bits.startsWith(MINUS) ? -magnitude : magnitude);
};

const startText = (twips: string) => `${OPEN}${encodeTwips(twips)}${CLOSE}`;

/** A run with character spacing and text of its own, as markup: its properties, then its children. */
const SPACED_RUN =
    /<w:r(\s[^>]*)?>(<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*?<w:spacing\b[^>]*?\bw:val="(-?\d+)"[^>]*?\/>(?:(?!<\/w:rPr>)[\s\S])*?<\/w:rPr>)([\s\S]*?)<\/w:r>/g;

const textRun = (text: string) => `<w:t xml:space="preserve">${text}</w:t>`;

/** Whether any run states a character spacing, which is when the rewrite is worth doing. */
export const hasRunSpacing = (documentXml: string | null): boolean => !!documentXml && /<w:spacing\s+w:val="/.test(documentXml);

/** `word/document.xml` with each spaced run's text bracketed by markers. Null when no run needed one. */
export const plantRunSpacing = (source: string): string | null => {
    let planted = 0;

    const marked = source.replace(SPACED_RUN, (match, attributes: string | undefined, properties: string, twips: string, rest: string) => {
        if (twips == '0' || !/<w:t[\s>]/.test(rest)) return match;

        planted += 1;

        return `<w:r${attributes ?? ''}>${properties}${textRun(startText(twips))}${rest}${textRun(END)}</w:r>`;
    });

    return planted ? marked : null;
};

/** The same for a header, footer or text box part that is already parsed. */
export const plantRunSpacingInPart = (part: Document): void => {
    for (const run of Array.from(part.getElementsByTagNameNS(W_NS, 'r'))) {
        const properties = Array.from(run.children).find((child) => child.localName == 'rPr' && child.namespaceURI == W_NS);
        const spacing = properties && Array.from(properties.children).find((child) => child.localName == 'spacing');
        const twips = spacing?.getAttributeNS(W_NS, 'val');

        if (!twips || !/^-?\d+$/.test(twips) || twips == '0') continue;

        const texts = Array.from(run.children).filter((child) => child.localName == 't' && child.namespaceURI == W_NS);
        // A part parsed once is shared, so a run already bracketed is left as it is.
        if (!texts.length || texts[0].textContent?.startsWith(OPEN)) continue;

        const make = (text: string) => {
            const element = part.createElementNS(W_NS, 'w:t');

            element.setAttribute('xml:space', 'preserve');
            element.textContent = text;

            return element;
        };

        run.insertBefore(make(startText(twips)), texts[0]);
        run.appendChild(make(END));
    }
};

const BLOCK = 'p, li, td, th, div, h1, h2, h3, h4, h5, h6';

/**
 * Each marked stretch of text under `root` given its letter-spacing and the markers taken out. Done on the
 * render itself, so a tab stop is measured with the spacing already in the text.
 */
export const applyRunSpacing = (root: Element): void => {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const texts: Text[] = [];

    for (let node = walker.nextNode(); node; node = walker.nextNode()) texts.push(node as Text);

    let active: string | null = null;
    let inBlock: Element | null = null;

    for (const text of texts) {
        const block = text.parentElement?.closest(BLOCK) ?? null;

        // A spacing never runs past its paragraph: an end marker the flatten lost must not spread.
        if (block != inBlock) active = null;
        inBlock = block;

        const value = text.data;
        if (!active && !value.includes(OPEN)) continue;

        const pieces = document.createDocumentFragment();
        let last = 0;

        const put = (piece: string) => {
            if (!piece) return;

            if (!active) {
                pieces.appendChild(document.createTextNode(piece));
                return;
            }

            const span = document.createElement('span');

            span.style.letterSpacing = `${Number(active) / TWIPS_PER_POINT}pt`;
            span.textContent = piece;
            pieces.appendChild(span);
        };

        for (const match of value.matchAll(MARKER)) {
            put(value.slice(last, match.index));
            active = match[1] != null ? decodeTwips(match[1]) : null;
            last = (match.index ?? 0) + match[0].length;
        }

        put(value.slice(last));
        text.replaceWith(pieces);
    }
};

/** The markup with each marked stretch of text given its letter-spacing and the markers taken out. */
export const resolveRunSpacing = (html: string): string => {
    if (!html.includes(OPEN)) return html;

    const holder = document.createElement('div');
    holder.innerHTML = html;
    applyRunSpacing(holder);

    return holder.innerHTML;
};
