# Document properties

Every document model has `documentProperties`. It reads and edits the built-in
and custom properties that Office stores in the `SummaryInformation` and
`DocumentSummaryInformation` streams ([MS-OLEPS], [MS-OSHARED] 2.3.3).

```ts
import { parseOle2 } from '@christophervr/ole2';

const document = parseOle2(bytes);
const properties = document.documentProperties;

console.log(properties.builtIn.title, properties.builtIn.created);
for (const { name, value } of properties.custom) console.log(name, value);

properties.setBuiltIn('title', 'Annual report');
properties.setCustom('Reviewed', true);
properties.setCustom('Old field', undefined); // delete
const saved = document.serialize();
```

`builtIn` and `custom` are snapshots; read them again after an edit. Each call
is one transaction and one document revision. Use `update([...])` for several
changes, which also keeps the file smaller. A refused edit throws
`UnsupportedOle2EditError` and changes nothing.

For files without a document model, such as those of Publisher 98 and 2000, use the functions on bytes:
`readOleDocumentProperties(bytes)` and `editOleDocumentProperties(bytes, edits)`.

## Values

- Built-in text, counts, flags, dates, `editingTime` (milliseconds) and the
  `thumbnail` can be created, changed and deleted. `headingPairs` and
  `documentParts` are read; edit them through `editPropertySets`, because they
  must stay consistent with each other.
- Custom properties take a string, number, boolean or `Date`. Whole numbers are
  stored as 32-bit integers and other numbers as floats; a property that already
  holds a float stays a float. Names compare without case.
- A custom property linked to document content reports `linkSource`. Assigning a
  value removes the link.
- `propertySets(stream)` lists every stored property with its exact type, and
  `editPropertySets(stream, edits)` writes any of those types: all of
  [MS-OLEPS] 2.2, with vectors, arrays and decimals. A type outside the
  specification appears as `unknown` with its raw bytes.

```ts
properties.editPropertySets('summary', [{
	fmtid: FMTID_SUMMARY_INFORMATION, id: 100,
	value: {
		type: 'array', elementType: 'i4', dimensions: [{ size: 2, lowerBound: 0 }, { size: 2, lowerBound: 0 }],
		value: [1, 2, 3, 4].map((value) => ({ type: 'i4', value })), // [0,0] [1,0] [0,1] [1,1]
	},
}]);
```

An array needs a stream without custom properties. Types that point at another
stream or storage are not allowed in the property streams of a document.

## Property sets that are a storage

A property whose value is a stream or a storage needs a set that is a storage
itself ([MS-OLEPS] 2.22). Office does not write these for documents; other
programs can, through the property set functions of Windows. The set is read
and edited as one:

```ts
import { editOlePropertySetStorage, olePropertySetName, readOlePropertySetStorage } from '@christophervr/ole2';

const path = [olePropertySetName(fmtid)]; // or a path from listOlePropertySets(bytes)
const set = readOlePropertySetStorage(bytes, path);
set?.elements.get('prop4'); // Uint8Array, or { entries } for a storage

const result = editOlePropertySetStorage(bytes, path, [
	{ fmtid, id: 4, value: { type: 'stream', value: '' }, element: drawingBytes },
	{ fmtid, id: 5 }, // delete the property and the element it refers to
]);
```

The name of an element follows from the property id. A reference without an
element is refused with `missing-element`. `createOlePropertySetStorage` adds an
empty set. If the summary information of a file is such a storage,
`documentProperties` reads and edits it as usual.

## What an edit changes

Properties that are not edited keep their stored bytes, including unknown types.
A value that fits its slot changes only that slot. A larger or new one moves the
other slots and updates their offsets, using the zero padding Office leaves at
the end of the stream first.

Text that the property set's code page cannot represent converts that property
set to UTF-8, as Office 16 does. The edit is refused if the set holds text that
cannot be read in its current code page.

An existing property stream is resized in place. A missing stream is created by
a canonical container rebuild, which drops sector padding and slack; see
[CFB preservation](./cfb-v4-preservation.md#structural-class-operations).

## Damaged streams

A damaged stream reads as absent, and an edit of it is refused. With
`allowDamaged` the sound part is read, and `damage` lists each defect with its
property set, id and reason. `dropDamaged` edits the stream and leaves out what
cannot be read:

```ts
console.log(properties.read({ allowDamaged: true }).builtIn);
console.log(properties.propertySets('summary', { allowDamaged: true })?.damage);
properties.update([{ builtIn: 'title', value: 'Rescued' }], { dropDamaged: true });
```

Word 16 refuses to open a DOC with a property offset outside its set, and opens
the file saved this way.

## Limits

- Irregular containers are refused unless the document is opened, or the bytes
  are edited, with [`repair: true`](./cfb-compatibility.md#writing-editing-and-repair).
  Streams above 2 MiB are refused. Protected files need their
  [password](./password-protection.md); the byte functions take the output of
  `decryptOfficeDocument`.
- Hosts keep some values elsewhere. Word takes the creation date from the
  document body, so changing `created` in a DOC does not change what Word shows.
  Office also recalculates counts, `application`, `lastSaved` and similar values
  when it saves.
- Property values inside embedded objects are not touched.

## Validation

`scripts/native-document-properties.ps1` reads properties back through Office.
With Office 16, Excel, Word and PowerPoint showed the edited title, subject,
category, manager, company and eight custom properties (text, Unicode name and
value, 250 characters, integer, float, two booleans, date), both with existing
property streams and with newly created ones. The custom properties were
identical after each application saved a copy. Excel also showed deletion,
shrinking, growth and a UTF-16 title correctly. PowerPoint cleared manager and
company when saving that test deck, and did the same for values it set itself.
Visio and Publisher were not checked natively.

Office does not write arrays, decimals and most vector types. They were compared
with the property set functions of Windows: `test/fixtures/properties/windows-types.ole`
holds 59 types and values it stored. They read back as given, this package writes the
same bytes for each, and Windows reads a file written here with the same result.
A set with a property of each of the five types that refer to an element
(`windows-storage.ole`) was also written by Windows. It reads back in full, and
Windows reads the sets that were edited and created here.
