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
  `editPropertySets(stream, edits)` writes any of those types. A type that is not
  decoded, such as an array, appears as `unknown` with its raw bytes.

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

## Limits

- Irregular containers are refused, and so are malformed property streams and
  streams above 2 MiB. Protected files need their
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
