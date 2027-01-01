# Architecture notes

## Layers

The folders follow the same layers as the KVMB Data Table package (`@kvmb/react-data-grid`).

```
src/core        ReportEditor, AdvancedEditor, ReportEditorProvider, the ReportDocument model,
                editor types (editor.types.ts), constants (editor.constants.ts) and RoosterJS plugins
src/components  Mantine rendering: ribbon and its controls, dialogs, variables panels, colour pickers,
                canvas layers, floating objects, list marker stylist, comment margin, status bar, pictograms
src/features    editing logic with no Mantine UI: pagination, materialize, numbering, tables, variables,
                header-footer, page-design, page-numbers, page-layout, formatting, clipboard, import (Word
                rules), floating, references, toc, keyboard, history, selection, content-model, images, fonts
src/export      word, pdf and excel entry points, plus document/ (the canonical export contract and the
                editor-side Word, PDF and HTML builders)
src/adapters    server: Node helpers and the web-standard export route
src/hooks       shared React hooks
src/utils       small helpers (MIME types, minimum durations)
src/styles      one stylesheet, shipped as kvmb-report-editor/styles.css
```

`src/index.ts` is the only public surface of the main entry. `kvmb-report-editor/word`, `/pdf`, `/excel` and `/server`
map to `src/export/{word,pdf,excel}/index.ts` and `src/adapters/server/index.ts`.

## Rules of thumb

- **Components render, features decide.** A file in `src/components` may import from `src/features`, never the other
  way round. Features that need a confirmation (removing a header, changing orientation) ask through
  `components/dialogs/confirmRemoval.ts` and `confirmOrientation.ts`, which the ribbon and hosts share.
- **Exports go through the contract.** Adapters import from `src/export/document`, never from editor internals.
- **Heavy libraries load late.** ExcelJS, docx-preview and the Word importer are reached through `import()`, so the
  editor opens without them.
- **The docs run on the source.** `docs/vite.config.ts` aliases `kvmb-report-editor` and its subpaths to `src`, so a
  change shows in the docs and playground straight away. Live demos live in `examples/demos` and their source is shown
  next to them with `?raw` imports.

## Docs site

The docs use the same shell as the KVMB Data Table docs: `docsConfig.ts` lists the pages in sections (also the order of
the previous and next links), `components/Doc.tsx` has `Page`, `Section`, `CodeBlock`, `Demo`, `PropsTable` and
`Callout`, and the header has a Ctrl+K search and a Ctrl+B navigation toggle. Each page has its own address; the build
writes an HTML file for every page and a `404.html`, so any static host serves them. Old `#/page` links are redirected.
