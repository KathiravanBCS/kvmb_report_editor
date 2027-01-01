import { Agent } from 'node:http';
import { copyFile, mkdir, readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';

const src = (path: string) => fileURLToPath(new URL(path, import.meta.url));

/**
 * Every docs page has its own address (`/word`, `/api`…). After the build, gives each one an HTML file, plus a
 * 404.html, so any static host serves them without rewrite rules. The app reads the page from the address.
 */
function pageFiles(): Plugin {
    const dist = src('./dist');
    return {
        name: 'docs-page-files',
        apply: 'build',
        closeBundle: {
            sequential: true,
            async handler() {
                const config = await readFile(src('./src/docsConfig.ts'), 'utf8');
                const slugs = [...config.matchAll(/slug: '([^']+)'/g)].map((match) => match[1]).filter((slug) => slug !== 'home');
                const index = join(dist, 'index.html');
                for (const slug of slugs) {
                    const file = join(dist, slug, 'index.html');
                    await mkdir(dirname(file), { recursive: true });
                    await copyFile(index, file);
                }
                await copyFile(index, join(dist, '404.html'));
            },
        },
    };
}

// The docs run against the library's source, so a change shows at once.
export default defineConfig({
    root: src('.'),
    base: process.env.DOCS_BASE ?? '/',
    plugins: [react({ babel: { plugins: ['babel-plugin-react-compiler'] } }), pageFiles()],
    resolve: {
        alias: [
            { find: /^kvmb-report-editor\/styles\.css$/, replacement: src('../src/styles/report-editor.css') },
            { find: /^kvmb-report-editor\/server$/, replacement: src('../src/adapters/server/index.ts') },
            { find: /^kvmb-report-editor\/(word|pdf|excel)$/, replacement: src('../src/export/$1/index.ts') },
            { find: /^kvmb-report-editor$/, replacement: src('../src/index.ts') },
        ],
    },
    server: {
        port: 5174,
        proxy: {
            // Without an agent the proxy asks for `connection: close`, and on Windows Node then now and again
            // stalls on a large response, leaving a PDF half sent.
            '/api': { target: 'http://localhost:8787', agent: new Agent({ keepAlive: true }) },
        },
    },
    build: { outDir: src('./dist'), emptyOutDir: true, chunkSizeWarningLimit: 2000 },
});
