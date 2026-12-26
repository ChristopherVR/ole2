# @christophervr/ole2

[![npm version](https://img.shields.io/npm/v/%40christophervr%2Fole2.svg)](https://www.npmjs.com/package/@christophervr/ole2)
[![CI](https://github.com/ChristopherVR/ole2/actions/workflows/ci.yml/badge.svg)](https://github.com/ChristopherVR/ole2/actions/workflows/ci.yml)
[![license](https://img.shields.io/npm/l/%40christophervr%2Fole2.svg)](https://github.com/ChristopherVR/ole2/blob/main/LICENSE)
[![types](https://img.shields.io/npm/types/%40christophervr%2Fole2.svg)](https://www.npmjs.com/package/@christophervr/ole2)

Framework-neutral TypeScript codecs for **MS-CFB / OLE2** compound files and the legacy binary Office formats built on them. Parse a file into a typed, editable document, change supported content, and serialize it again while preserving the bytes you did not touch.

| Format | Extension | Document class |
| --- | --- | --- |
| Word 97-2003 | `.doc` | `DocDocument` |
| Excel 97-2003, and 5.0/95 (edited after an upgrade) | `.xls` | `XlsDocument` |
| PowerPoint 97-2003 | `.ppt` | `PptDocument` |
| Visio 2003-2010 binary, and Visio 5 to 2002 (reading, upgrade) | `.vsd` | `VsdDocument` |
| Any compound file | any | `CfbDocument` |

[Documentation](https://christophervr.github.io/ole2/) · [Limitations](https://christophervr.github.io/ole2/limitations) · [npm](https://www.npmjs.com/package/@christophervr/ole2)

---

## Install

```bash
npm install @christophervr/ole2
```

No runtime dependencies. ESM with TypeScript declarations, for Node.js 22+ and browsers.

## Quick start

```ts
import { parseOle2, parseDoc, parseXls, parsePpt, parseVsd } from '@christophervr/ole2';

const document = parseOle2(bytes); // CFB | DOC | XLS | PPT | VSD
if (document.kind === 'xls') document.sheets[0]!.cell(1, 0).value = 'Updated';

const ppt = parseOle2<'ppt'>(pptBytes, { expect: 'ppt' });
ppt.slides[0]!.texts[0]!.text = 'Native title updated';
const saved = ppt.serialize();
```

`parseDoc`, `parseXls`, `parsePpt` and `parseVsd` return the concrete classes. Supported setters commit transactionally; an unsupported edit throws without changing bytes or dirty state. Default parsing falls back to a CFB inspection view with diagnostics when an Office model is unsupported or ambiguous, while a checked `expect` throws instead.

New files come from `createDoc`, `createXls` and `createPpt`. Protected files open with a password and stay protected when saved:

```ts
import { createXls, parseXls } from '@christophervr/ole2';

const book = createXls({ sheets: ['Sales'] });
book.sheets[0]!.setCell(0, 0, 42);
const locked = book.serialize({ password });
const again = parseXls(locked, { password });
```

```ts
import { buildOle2, parseOle2 } from '@christophervr/ole2';

const bytes = buildOle2(new Map([['Example', new Uint8Array([1, 2, 3])]]));
console.log(parseOle2(bytes, { expect: 'cfb' }).getStream('Example'));
```

## What is included

- **Document models** for DOC, XLS, PPT and VSD with checked parsing and transactional edits.
- **MS-CFB containers**: stream reading and writing, mini streams, FAT/DIFAT, in-place stream resizing.
- **Document properties**: read, create, change and delete built-in and custom properties in every format through `documentProperties`.
- **Password protection**: open, edit and save DOC, XLS and PPT files that need a password, with the schemes of Office 95 to 2003. See the [guide](https://christophervr.github.io/ole2/password-protection).
- **Word**: text of any length in the main text, tables, headers, footers, notes, comments and text boxes; character, paragraph, style, list, section, table and cell formatting; creating and deleting paragraphs, tables, rows, columns, fields, links, sections, pictures, shapes, text boxes, form fields, ActiveX controls, embedded objects, charts, notes, comments, tracked changes and bookmarks; new documents with `createDoc`.
- **Word formatting**: `readDocFormatting(bytes, limits?)` returns the stylesheet, list definitions and instances, fonts, and main-story paragraphs and runs keyed by character position, with typed character and paragraph properties resolved through the style cascade (raw style references kept). Read-only; it is bounded by `DocFormattingLimits` and returns `undefined` for unreadable or encrypted files.
- **Word model**: `readDocModel(bytes, limits?)` composes formatting, objects and structure into one block tree per story: paragraphs with formatted inline items (text, pictures, field marks, bookmarks, note and comment references, shape and text box anchors), tables with nested cell blocks, sections with their header and footer stories, styles, lists and fonts. Every story is formatted, not only the main one. See `docs/doc-model.md`.
- **Excel**: whole-workbook reading and editing of cells, formulas, rich text, styles, merges, layout, sheets, names, hyperlinks, comments, data validation, conditional formats, pictures, shapes, form and ActiveX controls, embedded and linked objects, charts and pivot tables; formula calculation with `recalculate()`; Excel 5.0/95 files after `upgradeToBiff8()`; new workbooks with `createXls`.
- **PowerPoint**: slides, masters, notes, shapes, text, tables, pictures, links, embedded objects, charts, sounds, movies, comments, transitions and animations, with creating, editing and deleting; new presentations with `createPpt`, and a binary `.ppt` writer for whole decks (`buildPptFile`).
- **Visio**: pages, shapes, layers, masters, text, geometry, connections, shape data, pictures and resolved formats, with creating, editing and deleting in version 11 drawings; new drawings with `createVsd`; versions 5 and 6 are read, and `upgradeVsd` makes them editable.
- **Publisher**: pages, master pages, text, styles, shapes, WordArt, groups, pictures, tables, embedded and linked objects, web form controls, links and colour schemes of Publisher 2002 and later files, with creating, editing and deleting; new publications with `createPub`; Publisher 98 and 2000 files through `readPublisher98` and `upgradePublisher98`.
- **VBA projects**: [MS-OVBA] compression, reading, writing and creating `vbaProject.bin` and the legacy `Macros` / `_VBA_PROJECT_CUR` storages, with module source, references, passwords, digital signatures and UserForms. The `vba` property of Word, Excel, PowerPoint and Visio documents adds, changes and removes modules and forms in step with sheets and slides (`@christophervr/ole2/vba` has the functions for single projects).

Each format has a supported subset, which is documented on the site rather than here: see the [format guides](https://christophervr.github.io/ole2/formats/models) and the [limitations page](https://christophervr.github.io/ole2/limitations).

## Documentation

The documentation site is built with VitePress from the `docs/` directory.

- [Getting started](https://christophervr.github.io/ole2/getting-started)
- [Document models](https://christophervr.github.io/ole2/formats/models)
- [API reference](https://christophervr.github.io/ole2/api)
- [PPT export](https://christophervr.github.io/ole2/ppt-export)
- [Limitations](https://christophervr.github.io/ole2/limitations)

Run it locally with `bun run docs:dev`.

## Development

```sh
bun install --frozen-lockfile
bun run typecheck
bun run test
bun run build
bun run test:package
bun run docs:build
```

The packed-package smoke test installs the tarball into an independent temporary npm project and exercises the public API. The build clears its own `dist` directory so removed codecs cannot remain in a release. Only compiled output, license, notice and this readme ship to npm.

## License

Apache-2.0.
