// tsc emits neither the hand-written .d.ts files nor file extensions, and Node-style resolution needs both.
import { cpSync, existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';

const OUT = 'dist/types';

for (const name of ['html-to-docx.d.ts', 'css-engine.d.ts']) cpSync(`src/export/word/engine/${name}`, `${OUT}/export/word/engine/${name}`);

const withExtension = (from, specifier) => {
    if (/\.(js|css)$/.test(specifier)) return specifier;
    const target = resolve(dirname(from), specifier);
    if (existsSync(`${target}.d.ts`)) return `${specifier}.js`;
    if (existsSync(join(target, 'index.d.ts'))) return `${specifier}/index.js`;
    throw new Error(`${from}: cannot resolve ${specifier}`);
};

for (const entry of readdirSync(OUT, { recursive: true })) {
    if (!entry.endsWith('.d.ts')) continue;
    const file = join(OUT, entry);
    const text = readFileSync(file, 'utf8')
        // Stylesheets ship as one file the host imports.
        .replace(/^import ['"][^'"]+\.css['"];\r?\n/gm, '')
        .replace(/(from |import\()(['"])(\.{1,2}(?:\/[^'"]*)?)\2/g, (_, keyword, quote, specifier) =>
            `${keyword}${quote}${withExtension(file, specifier)}${quote}`);
    writeFileSync(file, text);
}
