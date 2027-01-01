/*
 * Font parity between the canvas and the renderer.
 *
 * The PDF is produced by a headless Chromium in a container, and the editor's
 * pagination is frozen into it as fixed pixel offsets. That only holds if the
 * renderer wraps text exactly as the browser did — one substituted font changes
 * every line break, and the frozen page boundaries then land mid-paragraph.
 *
 * `local()` alone cannot guarantee that: it resolves against fonts installed in
 * the container, and the stock Gotenberg image ships neither the Microsoft core
 * fonts nor their metric-compatible clones. So every font the document actually
 * uses is embedded here as a data URI, and anything that cannot be embedded is
 * reported rather than left to substitute silently.
 */
/** Font files the host registered, by lower-case family name. */
const registeredFonts: Record<string, string> = {};

/**
 * Registers font files (URL or data URI of a .ttf) to embed in PDF output, by family name:
 * `registerFonts({ 'My Brand Sans': '/fonts/brand.ttf' })`. Only register fonts you are licensed to embed.
 */
export const registerFonts = (fonts: Record<string, string>): void => {
    for (const [family, url] of Object.entries(fonts)) registeredFonts[normalise(family)] = url;
};

/**
 * Families Chromium resolves on its own in a stock container, so an absent file
 * is not a parity risk. Generic families and the monospace/serif stacks that
 * every system supplies.
 */
const SAFE_FAMILIES = new Set([
    'sans-serif',
    'serif',
    'monospace',
    'cursive',
    'fantasy',
    'system-ui',
    'ui-sans-serif',
    'ui-serif',
    'ui-monospace',
    'inherit',
    'initial',
    'unset',
]);

const normalise = (family: string): string =>
    family.trim().replace(/^['"]|['"]$/g, '').toLowerCase();

/** Every family named by a `font-family` declaration in `value`. */
const familiesIn = (value: string): string[] =>
    value
        .split(',')
        .map(normalise)
        .filter((family) => family.length > 0 && !SAFE_FAMILIES.has(family));

/**
 * Families the document actually asks for: the inline styles the editor writes
 * on its content, plus any `font-family` in the stylesheets going over with it.
 */
export const collectFontFamilies = (root: HTMLElement, stylesheets: string[]): Set<string> => {
    const families = new Set<string>();

    for (const element of Array.from(root.querySelectorAll<HTMLElement>('[style]'))) {
        for (const family of familiesIn(element.style.fontFamily)) families.add(family);
    }

    // The root itself carries the document default.
    for (const family of familiesIn(root.style.fontFamily)) families.add(family);

    for (const sheet of stylesheets) {
        for (const match of sheet.matchAll(/font-family\s*:\s*([^;}]+)/gi)) {
            for (const family of familiesIn(match[1])) families.add(family);
        }
    }

    return families;
};

/** The bundled file for a family, or null when this app ships none. */
export const fontFileFor = (family: string): string | null =>
    registeredFonts[normalise(family)] ?? null;

/** Every bundled file that `families` needs, for the asset inliner. */
export const fontUrlsFor = (families: Iterable<string>): string[] => {
    const urls: string[] = [];

    for (const family of families) {
        const url = fontFileFor(family);
        if (url) urls.push(url);
    }

    return [...new Set(urls)];
};

/**
 * `@font-face` rules carrying the font data itself, so the renderer cannot
 * substitute. Emitted before the editor's stylesheet so a document's own rules
 * still win on everything but the source.
 */
export const buildFontFaceCss = (
    families: Iterable<string>,
    assets: Map<string, string>
): string => {
    const rules: string[] = [];

    for (const family of families) {
        const url = fontFileFor(family);
        const dataUri = url?.startsWith('data:') ? url : url ? assets.get(url) : null;
        if (!dataUri) continue;

        rules.push(
            `@font-face{font-family:'${family}';src:url(${dataUri}) format('truetype');` +
                'font-weight:normal;font-style:normal;font-display:block}'
        );
    }

    return rules.join('\n');
};

/**
 * Families the document uses that this app cannot embed. Chromium will pick a
 * substitute for each, and a substitute with different metrics rewraps the text
 * — which moves every frozen page break after it.
 */
export const unembeddableFamilies = (families: Iterable<string>): string[] =>
    [...families].filter((family) => !fontFileFor(family)).sort();
