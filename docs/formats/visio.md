# Legacy Visio

*VSD · VISIO*

`parseVsd` returns a `VsdDocument` for the supported binary version 11 drawing slice. This uses legacy binary records; Microsoft MS-VSDX describes a different XML format.

## Typed drawing model

pages and shapes expose real IDs, stored page dimensions/scale, explicit transforms, UTF-16 text and `MoveTo`/`LineTo` geometry.

- Version 11 only; unsupported versions fail checked parsing or remain diagnostic CFB inspection in automatic parsing.
- Group/parent/master identities and unsupported geometry remain explicit; styles, masters and formulas are not evaluated.
- Compressed pointer/record traversal has input, decoded-byte, depth and record budgets.

## Validated drawing order

`page.topLevelShapeIds` and `shape.childShapeIds` resolve owner-scoped `ShapeList` mappings, with `shapeOrderIssue` when order is unresolved.

- Existing shapes arrays remain flat and in physical record order for lookup compatibility; use the new IDs for drawing order and retain group context.
- Copied frozen metadata matches a native two-page group/master/style/layer fixture. Parent and local-coordinate reads are verified; inherited rendering is unresolved.
- Malformed mappings, owners and ranges remain explicit. Aggregate order elements are bounded to 100,000; this adds no native transform writer admission.

## Preserving edits

Edits keep unknown records, block order and other CFB streams.

- `shape.text` accepts text of any length. It must end with a line feed, as stored text does, and may not contain control characters other than tab and line feed.
- Character, paragraph and tab runs follow the edit: inserted text joins the run it touches, and a run that loses all its text is removed.
- Fields appear as U+FFFC. Text around them can change; their number cannot.
- A same-length edit that fits is stored in place, byte for byte as before. Anything else moves the blocks behind it and rewrites every pointer to them.
- Blocks are limited to 8 MiB. Shared or overlapping blocks and unresolved pointers refuse without changing the document.
- Transform writes require an exclusive top-level literal transform with understood unit tags and no parent/master dependency.
- Literal path points are not automatically scaled or recalculated when transform dimensions change.

## Evidence and limitations

Visio 16 opens, saves and reopens text edits of any length with only the captured target text and its runs changed. See the [native gate](../visio-com-native-validation.md). The handcrafted `owned-v11.vsd` fixture is rejected by Visio and only tests parser mechanics.

- Earlier binary versions, general `ShapeSheet` evaluation, styles, rich text, embedded content and general drawing reconstruction remain unsupported.
- `inspectLegacyVisio` still validates the signature/version/`TrailerStream` pointer for compatible inspection layouts; inspection is separate from drawing decoding.
- Native transform, rendering and complete roundtrip parity remain unverified; formula-bearing transforms refuse.

## Example

```ts
import { parseVsd } from '@christophervr/ole2';

const drawing = parseVsd(vsdBytes);
const shape = drawing.pages[0].shapes.find(shape => shape.id === 1);
shape.text = 'World\n\n'; // Native fixture stores Hello plus two LF characters.
const saved = drawing.serialize();
```

`shape.geometrySections` exposes Geometry-header record IDs, `noFill`, `noLine`,
`noShow` flags and explicit MoveTo/LineTo/ArcTo/Ellipse rows. ArcTo includes its stored
`bow` operand. Ellipse retains center, left and top coordinate pairs rather than
computing radii or rendering a path. Section and row snapshots are detached and frozen. The existing
flat `shape.geometry` array keeps its MoveTo/LineTo compatibility behavior.
Unknown section flags and undecoded complex rows set the section's
`unsupported` flag. Rows retain physical record order; Geometry-list order,
master/style inheritance and formulas are not evaluated.
These reads use [libvisio's binary VSD parser](https://github.com/LibreOffice/libvisio/blob/master/src/lib/VSDParser.cpp)
as a layout reference. The owned native hierarchy fixture verifies stored row values
and a hidden-section flag; generated ArcTo and Ellipse cases verify stored
operands only. This adds no geometry writes or new native save/reopen evidence.
Guide ownership continues to refuse rather than misattribute guide records.
