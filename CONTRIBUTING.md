# Contributing

## Setup

```bash
npm install
npm run docs:dev     # docs + live playground at http://localhost:5174
```

The docs import the library **source** (`src/`), so changes show up in the demos and the playground straight away.

## Where code goes

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). In short: Mantine UI in `src/components`, editing logic in
`src/features`, file formats in `src/export`, Node code in `src/adapters`. A new live demo goes in `examples/demos` and is
shown on a docs page with `Demo`.

## Before opening a pull request

```bash
npm run typecheck
npm test
npm run build && npm run docs:build
npm run test:e2e        # when you touch export, pagination or the server helpers; needs the build
```

- Add tests alongside every behaviour change in `tests/`.
- Keep public exports deliberate. Anything new in `src/index.ts` or an `index.ts` under `src/export` or `src/adapters` is public API.
- Add an entry under **Unreleased** in `CHANGELOG.md`.
