import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { readFileSync } from 'node:fs';
import { builtinModules } from 'node:module';

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'));
const external = [...Object.keys(pkg.dependencies), ...Object.keys(pkg.peerDependencies), ...builtinModules];

export default defineConfig({
    plugins: [react({ babel: { plugins: ['babel-plugin-react-compiler'] } })],
    build: {
        target: 'es2022',
        sourcemap: false,
        cssCodeSplit: false,
        lib: {
            entry: {
                index: 'src/index.ts',
                word: 'src/export/word/index.ts',
                pdf: 'src/export/pdf/index.ts',
                excel: 'src/export/excel/index.ts',
                server: 'src/adapters/server/index.ts',
            },
            formats: ['es'],
            cssFileName: 'styles',
        },
        rollupOptions: {
            external: (id) => id.startsWith('node:') || external.some((name) => id == name || id.startsWith(`${name}/`)),
            output: { chunkFileNames: 'chunks/[name]-[hash].js' },
        },
    },
    test: { include: ['tests/**/*.test.ts'] },
} as Parameters<typeof defineConfig>[0]);
