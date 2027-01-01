import { Agent } from 'node:http';
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

const src = (path: string) => fileURLToPath(new URL(`../src/${path}`, import.meta.url));

export default defineConfig({
    root: fileURLToPath(new URL('.', import.meta.url)),
    // Relative, so the built site works from any folder.
    base: './',
    plugins: [react({ babel: { plugins: ['babel-plugin-react-compiler'] } })],
    // The docs run against the library's source, so a change shows at once.
    resolve: { alias: [{ find: /^kvmb-report-editor$/, replacement: src('index.ts') }] },
    server: {
        port: 5174,
        proxy: {
            // Without an agent the proxy asks for `connection: close`, and on Windows Node then now and again
            // stalls on a large response, leaving a PDF half sent.
            '/api': { target: 'http://localhost:8787', agent: new Agent({ keepAlive: true }) },
        },
    },
    build: { outDir: 'dist', emptyOutDir: true, chunkSizeWarningLimit: 2000 },
});
