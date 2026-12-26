# CFB compatibility

The container reader accepts the irregularities that real writers produce, as long as accepting them cannot change stream content. Each accepted irregularity is reported in `warnings`. Stream bytes are never truncated, zero-filled or invented: a stream whose allocation cannot supply every advertised byte still throws.

| Irregularity | Default | `{ strict: true }` | Warning code |
|---|---|---|---|
| Byte-order mark other than `0xFFFE` | accepted | rejected | `byte-order` |
| Trailing bytes, or a trimmed final sector holding only padding | accepted | rejected | `unaligned-length` |
| Trimmed final sector holding stream bytes or allocation metadata | rejected | rejected | — |
| Uninitialized v3 stream-size high bits ([MS-CFB] 2.6.3) | ignored | ignored | `size-high-bits` |
| Mini-FAT sector count in the header disagrees with its chain | chain wins | rejected | `mini-fat-count` |
| Chain terminator malformed after every advertised byte was read | accepted | rejected | `chain-terminator` |
| Cyclic or dangling directory sibling/child link | link ignored | rejected | `directory-link` |
| Stale directory slot that no storage reaches | kept, `path` undefined | rejected | `unreachable-entry` |
| Stale slot with an undecodable name | skipped | rejected | `invalid-unreachable-entry` |

Reachable entries with undecodable names, cyclic FAT chains, DIFAT damage and out-of-bounds sectors are always rejected.

Edits stay strict. `replaceCompoundFileStream` and `resizeCompoundFileStream` refuse every irregular container, except that uninitialized v3 stream-size high bits do not block an edit. With the `repair` option they rebuild the container first and then edit it:

```ts
const result = resizeCompoundFileStream(bytes, ['Box', 'Data'], replacement, { repair: true });
if (result.ok) console.log(result.repaired?.warnings); // undefined for a regular container

const document = parseXls(bytes, { repair: true }); // every edit works on this document
console.log(document.repaired);
```

The rebuild keeps the version, the streams and their metadata. It is refused when a stream cannot be read; `repair: { dropUnreadable: true }` leaves such streams out and lists them in `repaired.dropped`. Two streams that share sectors each get their own copy.

## Lookup

```ts
import { parseCompoundFile } from '@christophervr/ole2';

const file = parseCompoundFile(bytes); // Uint8Array or ArrayBuffer
file.getStream('WordDocument');                     // root stream wins over an embedded one
file.getStreamByPath('ObjectPool/_1234/Workbook');  // case-insensitive path
file.getStreamByPath('/SummaryInformation');        // matches \u0005SummaryInformation
file.findEntry('ObjectPool')?.modified;             // storage metadata
for (const entry of file.entries) entry.path;       // ['ObjectPool', '_1234', 'Workbook']
file.getStreamById(entry.id);                       // unambiguous, even with duplicate leaf names
```

Each entry has an `id` (its directory slot). `childId`, `leftSiblingId` and `rightSiblingId` refer to that slot, not to the position in `entries`. Entries also carry `parentId`, `color`, `stateBits`, `clsid`, `created` and `modified`.

## Writing, editing and repair

`buildCompoundFile` writes a v3 container with nested storages, per-entry CLSIDs, state bits and timestamps, and balanced, name-ordered sibling trees. Parent storages are created implicitly.

```ts
import { buildCompoundFile, listCompoundFile, repairCompoundFile } from '@christophervr/ole2';

const { nodes, options } = listCompoundFile(bytes);
nodes.push({ path: ['Attachments', 'note.txt'], data: noteBytes });  // add
const kept = nodes.filter((n) => n.path[0] !== 'Obsolete');         // delete
kept[0].path = ['Renamed'];                                         // move or rename
const rebuilt = buildCompoundFile(kept, options);

const { bytes: canonical, warnings, dropped } = repairCompoundFile(damaged, { dropUnreadable: true });
```

`repairCompoundFile` keeps every reachable storage and stream with its names, CLSIDs, state bits and timestamps. It discards stale slots and writes contiguous chains with exact header counts. A stream it cannot read throws, unless `dropUnreadable` is set; then the stream is omitted and its path is listed in `dropped`.

`buildOle2` remains the flat writer whose layout was validated against PowerPoint, and the PPT writer still uses it.

## Large files in parts

`buildCompoundFileParts` works out the layout from the sizes of the streams and then produces the file from start to end. Neither the file nor a stream has to fit in one array.

```ts
import { buildCompoundFileParts } from '@christophervr/ole2';

const file = buildCompoundFileParts([
	{ path: ['Media', 'Video'], data: { size: blob.size, parts: () => blob.stream() } },
	{ path: ['Info'], data: infoBytes },
], { majorVersion: 4 });
for await (const part of file.partsAsync()) await writer.write(part);
```

Use `file.parts()` when every source is synchronous. A source must produce exactly the size it states. A part can be a view of your data, so write it before you change the data. Version 3 files are limited to 2 GiB. In a version 4 file past 2 GiB the range lock sector stays empty ([MS-CFB] 2.8). The storage functions of Windows read a stream across it correctly from a file of 2.4 GB.

To read or change a file that is there already, open it where it is:

```ts
import { open } from 'node:fs/promises';
import { openCompoundFile } from '@christophervr/ole2';

const handle = await open('archive.ole', 'r+');
const file = await openCompoundFile(handle);
for await (const part of file.stream(['Media', 'Video'])!.parts()) await upload(part);
await file.write(['Media', 'Video'], 5_000_000_000, correction);
await file.replace(['Info'], infoBytes);
await file.createStream(['Media', 'Second'], { size: blob.size, parts: () => blob.stream() });
await handle.close();
```

`openCompoundFile` takes a `Blob` or `File`, a file handle of Node.js, a `FileSystemSyncAccessHandle` of a browser, a `Uint8Array`, or your own `{ size, read(offset, length) }`. An object that also has `write(offset, bytes)`, and preferably `truncate` and `flush`, can be edited. Besides the methods above there are `resize`, `createStorage`, `delete`, `rename`, `move`, `setMetadata` and `clearUnused`. Edits run one after the other and refuse an irregular container. `write` inside a stream changes only those bytes. Other edits write new content behind the end of the file and the allocation tables last; so the file grows, and a source that fails leaves the old content in place.

Memory holds the directory and up to 4 MiB of allocation tables, plus the table pages that an edit changes: 1 MiB for each GiB that is added or released in version 4, and 8 MiB in version 3. A file of 4.8 GiB with a stream of 4.5 GiB was changed in five ways, with 300 MiB added, in 2.5 seconds, while the process grew from 89 to 203 MiB. The storage functions of Windows read the result correctly.

`file.nodes()` gives the content as input for `buildCompoundFileParts`, to write a compact copy in parts or to change the version.

## In-place edits and released bytes

`resizeCompoundFileStream` and `CfbStream.bytes` change a stream in place. To create, delete, rename and move entries, `CfbDocument` rebuilds the container by default. With `inPlace` it changes only the directory and the allocation, so sectors, padding and slack of all other content stay:

```ts
const document = new CfbDocument(bytes);
document.editOptions = { inPlace: true, clearReleased: true };
document.delete(['Obsolete']);
```

An in-place edit marks old sectors as free and leaves their bytes. `clearReleased`, also an option of `resizeCompoundFileStream` and `openCompoundFile`, overwrites them with zeros. For what earlier edits, or other programs, have left behind use `document.serialize({ clearUnused: true })` on any document, `clearUnusedSectors(bytes)`, or `clearUnused()` on a `CfbDocument` or an open file. They clear free sectors, free mini sectors and the end of each last sector, and move nothing. Unused bytes inside a stream, such as deleted text in a Word document, are not found this way; use [`compact()`](./document-model.md) of the document for those.

## PowerPoint text recovery

`salvagePptText(bytes)` returns `{ mode, slides, superseded, diagnostics }`, where `slides` is an array of text blocks per slide. It tries three modes in order:

1. `active`: the exact `readPptSlideTexts` model.
2. `persist-scan`: the newest UserEditAtom found by scanning the stream. This recovers files whose Current User offset is missing or wrong.
3. `record-scan`: every top-level slide container in stream order. Superseded saves may appear in this mode. `superseded` then holds one value per slide: true for a slide that a later save replaced or dropped, false for one of the last save, and undefined when no surviving record tells.

Encrypted documents are refused. Salvaged text is for reading and indexing only; use `readPptSlideTexts` for edit targets.

`recoverPpt(bytes)` goes further and returns `{ mode, data, skippedSaves, diagnostics }`, where `data` is a file that `parsePpt` and PowerPoint open. The slides and other objects stay as they are; only what leads to them is repaired. `mode` is `intact` when nothing was wrong, `save` when a complete save was found (`skippedSaves` counts later ones that are lost), and `directories` when a new save was made from the lists of objects that earlier saves left. Without such lists it throws `PptTextError`, and only `salvagePptText` helps. Encrypted files are refused.

## Out of scope

The SheetJS `cfb` package also reads and writes ZIP archives and MIME "single file web page" (MHT) containers. They are not compound files, so this package does not handle them.
