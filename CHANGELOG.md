# Changelog

All notable changes to this project are documented here.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses [Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.2.0] - 2027-01-01

### Added

- First release on the npm registry: `npm install kvmb-report-editor`, under the MIT license.
- A manual Release workflow that runs the checks and publishes with provenance, and `npm run check:exports`, which
  fails when a `package.json` entry point is missing from the build.
- `vercel.json`, so the docs site deploys to Vercel from the repository.

### Changed

- Source folders follow the KVMB Data Table layout: `src/core`, `src/components`, `src/features`, `src/export`,
  `src/adapters`, `src/hooks`, `src/utils` and `src/styles`. The public exports and the entry points
  (`kvmb-report-editor`, `/word`, `/pdf`, `/excel`, `/server`, `/styles.css`) are unchanged. Type declarations for the
  subpaths moved inside `dist/types`, and `package.json` points at the new places.
- The docs site uses the KVMB Data Table docs shell: a home page, sections in the menu with a filter, Ctrl+K search, an
  “On this page” column, previous and next links, live demos with their code, and its own address for every page.
  Old `#/page` links are redirected.

## [0.1.0] - 2027-01-01

- First version: paginated editor, Word import and export, PDF through Gotenberg or the print dialog, Excel tables,
  template variables and server helpers.
