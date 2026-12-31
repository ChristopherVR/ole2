# Native Visio COM gate

## Public drawings of versions 2 to 6, 2026-12-26

156 drawings of Visio 2 to 2002 from public sample sets and old CD-ROMs were read and upgraded. None has
a licence that lets it be stored here; the forms that only they had are repeated in tests with content
of our own. One of them is damaged and refused, and two more have a damaged master, which is left out. The 155
upgraded copies were opened in Visio 16:

- Of the 154 upgraded first, 152 opened with their windows, and all without them. The two others list a stencil named
  `connectors.vss`; Visio then opens a stencil of its own by that name and stops with an exception. A copy
  with another name in that place opens.
- On 238 of 243 pages the sums of the widths and of the positions of all shapes equal those read here.
  On the other five they differ by less than 1 %; the cause was not looked for.
- Headers, footers and their margins, page margins, centring, sheet counts, orientation, linked and
  embedded objects, controls, 20 hyperlinks of version 5, connection points with a direction, and tab stops
  were compared by eye or through cells in samples that hold them.
- Losses are the VBA project (55 drawings) and drawing settings of an unknown kind (one drawing).

Before, a file of version 5 lost or garbled its tab stops, and Visio refused four upgraded copies because of it.

In 29 of these drawings, of versions 3 and 4, some masters are tables whose format does not say so. They were
read as empty until the comparison below showed it. Read as tables, none of the 1,606 masters is empty.

## Outlines against Visio's export, 2026-12-26

Visio exported pages as SVG, and every outline in them was compared with the geometry read here, moved
to the page through its groups. The figure is the farthest point of one outline from the other.

- **Drawings of Visio 16.** `outlines.json` holds the outlines of the `native-*.vsd` files, and
  `vsd-outlines.test.ts` compares them. 393 are within 0.002 inch both ways; 11 with polylines are so in one
  direction, because the test takes no points next to their corners. One NURBS curve is 0.011 inch beside the
  export, but at the places that Visio itself calculates for it. Two shapes with endless lines were not compared.
- **Upgraded public drawings.** On 187 pages 17,066 outlines are within 0.002 inch, and 1,054 more except for the
  end of the line under an arrowhead, which Visio draws shorter. 218 are within 0.02 inch, 209 farther
  away, and 12 have no size before their text is measured. Of those 221, 206 have a size that follows
  `TEXTWIDTH` or `TEXTHEIGHT`, which Visio calculates again on opening, 14 have corners rounded by
  the line format, and for one line the cause was not found.
- Pictures, colours, patterns, shadows and the places of letters were not compared.

## Masters that lose their outer shape, 2026-12-26

Visio deleted the outer shape of a master that is a shape, a group or a line, each with three or four
instances, some with a size, angle, colour and text of their own, one inside a group and two with a
connector. The same edit here gives the same ids, order, places, sizes, formulas, texts and
connections. Visio opened and saved the three files, also after the master was deleted.

## Connectors between connection points, 2026-12-26

Visio drew about 10,000 connectors in 19 batches, most of them between single points in the middle of the
sides of two shapes, others from one point to a whole shape. After the rules were found, 932 new ones with random sizes, places and sides
were drawn: the package wrote all 932 as Visio did. In the batch before, 7 of 800 were refused and one
differed, which led to the last change. In 16 pages that Visio saved, one for each pair of sides, a shape was moved here
and in Visio with the same path. From a point to a whole shape, 773 held-back connectors matched.

## New and upgraded drawings, 2026-12-22

Two starts of Visio 16 first opened generated files, read-only and with macros disabled, and saved each
under a new name. The saved copies were read again with this library.

| File | Result |
| --- | --- |
| `createVsd()` | Opens with one Letter page, 5 styles and no masters; saves |
| `createVsd` with four pages in millimetres and inches, a style, a font, a layer, a formula, shape data, a master with an instance, a container, a comment and a copied page | Refused at first, see below; then opens with 4 pages, 1 master, 6 styles and the expected texts and sizes; saves |
| `upgradeVsd` of `Visio6PlanWithDimensions` | Refused at first, see below; then opens with 20 shapes on the page (50 with those in groups), 3 masters, 43 styles, 3 layers and 36 connections; saves |
| `upgradeVsd` of `Visio5PlanWithDimensions` | The same counts; saves |

In the three files with content, the values that the reader shows for pages, shapes and styles and
the names of masters were the same in the copy that Visio saved. The numbers of fonts changed:
Visio writes its own list of fonts. Shapes of masters were not compared. The prompts of the masters
in the version 5 file were garbled at that time; this is fixed, but was not opened in Visio again.

The first two files stopped Visio with an exception. Two faults were found by comparison with native
files and fixed together, so it is not known which of them mattered for the upgraded drawing: the first added
style took the id of the record with the names of the styles, and lists of named rows held the ids
of their rows.

A later start opened and saved twelve more files, with the same shapes, texts, positions and page
sizes in Visio as in the reader, except as listed below: six upgraded samples of versions 5 and 6, an upgraded
drawing with added shapes, a style, a row, a master instance and a page, new drawings with pages in
several units and with five added styles, a native file with a changed page size, and one with texts
of 255, 256 and 32,000 characters. Pictures in upgraded drawings were not opened in Visio.

- **Layers.** Visio lists every layer by its local name, also those added here to a new, an upgraded
  and a native drawing. Some layers of versions 5 and 6 have no universal name. The version 11 file
  that Visio made of `PlanWithDimensions`, opened unchanged, has none for the same layer.
- **Heights in `v6-non-utf16le`.** Four shapes are 0.00005 inch higher in Visio. Their height is
  `GUARD(TEXTHEIGHT(TheText,TEXTWIDTH(TheText)))`, which Visio measures again when it opens a file.
- **Units.** 153 formulas with acres, hectares, picas and ciceros were typed into Visio; the results of 93 are
  in `test/fixtures/vsd/formulas.json`. Acres are written `1 acre`; Visio does not know `1 ac`. Of the
  same formulas written here, Visio showed all 61 rows that were compared with the same text, unit and value.

## Guides, hyperlinks, comments, containers and large blocks, 2026-12-22

- **Deleted references and guides.** Files written here after deleting a shape that others read, and
  after moving, copying and deleting guides, were compared record by record with the ones that Visio
  saves. They differ in rounding, block order, unused next ids and the point that a remaining guide
  formula names, which gives the same position.
- **Hyperlinks, comments and containers.** Visio listed two links of a shape, one of a page, six
  comments by two people and a container with its members as written here, also after a deletion and
  after saving and reopening. A first attempt was rejected as corrupt because a list of several
  hyperlinks has to name its rows.
- **Comment positions.** Visio does not correct the stored place of a comment when it opens and saves
  a file, so an edit that moves a shape moves its comments.
- **Visio's own container.** For one that Visio dropped from its stencil, all 29 user rows are read,
  most of them inherited by name only. After a move, a changed margin, a new user row, a heading and
  a third member, Visio opened the file and showed those values and the same colours as before.
- **Large blocks.** A drawing with a generated picture of 14.8 MiB, and a text edited afterwards on
  the same page, opened and was saved.

## Masters, 2026-12-22

Each file was written by this package, opened, saved and reopened in Visio 16, and compared cell by
cell with the file that Visio makes when it does the same edit.

- **Create, make from a shape, duplicate.** The masters are listed with name, prompt and size, and
  can be dropped on a page.
- **Edit.** A changed text, fill, line and size of a master gave equal cells in the master and in
  both instances. For a group master with a resized instance, 14,637 cells of the drawing were equal
  after a change inside the group and after deleting the master.
- **Delete.** The former instances equal those that Visio leaves.
- **`Dynamic connector`.** In a drawing without masters, 255 of 262 cells of the new connector equal
  one that Visio's connector tool draws. The others are theme formulas that Visio 16 adds, the colour
  number of the text background, a zero shown as `FALSE`, and the layer.
- **From another drawing.** Four masters copied from three drawings differ from their originals only
  in the numbers of colours, which stand for the same colour. In an earlier attempt Visio lost master
  names whose string stood in the string table twice; a string is now stored once.

## Formulas, text fields and rows with formulas, 2026-12-22

- **Compiler and decompiler.** 4,436 formulas set in Visio 16 and saved as version 11 were read back
  and compiled again. 8 bytes and 4 texts differ, all of kinds that are refused (`Pages[...]!`,
  `Tabs.X1`, two unused document cells, a hectare constant).
- **Calculation.** 3,728 results were compared with Visio's; 5 differ, for reasons of the comparison
  such as the time of day. About 210 further formulas are refused rather than calculated. 1,524 of
  the results are kept in `test/fixtures/vsd/formulas.json`. 408 numbered field formats were equal.
- **Reading.** 13,638 cells of six drawings read as in Visio. Cells that came after version 11,
  `THEMEVAL()`, which Visio 16 shows for some of them, and the point lists of three curves differ.
- **`setFormula`.** 82 edits of `native-rich.vsd` were made by Visio and by this package. 6,159 cells
  were equal and 32 differ only in the unit label of a cached length. After the same further change
  in Visio, both followed it alike, so the reader lists work.
- **Fields, first texts, actions, user cells and shape data.** Visio opened the edited drawing,
  showed the texts, menus, results and errors that its own edit gives, and followed a changed width.
  A text with quotation marks was first shown with each mark doubled; it is now stored in the
  shape's list of texts, as Visio does, and reads back correctly.

## New and deleted content, connections and rows, 2026-12-22

Each kind of edit was made twice from the same drawing: by Visio 16 through COM, and by this
package. Visio opened every file of the package, saved it as a Visio 2003-2010 drawing and reopened
it. Both results were also saved as VSDX and their XML compared, cell by cell.

| Edit | Compared with the same edit in Visio |
| --- | --- |
| Add a layer, change membership, delete a style, use a new font | equal |
| User cells, shape data, connection points, deleted rows | equal |
| Glue an end to a connection point | equal |
| Move, resize or flip a glued shape (8 cases) | equal except unit labels of cached lengths |
| Release glued ends (3 cases) | equal except unit labels |
| Delete a layer | equal, but shapes no longer list the deleted index, which Visio keeps |
| Add a style, add a picture | Visio's own action also stores a few optional default cells |
| New dynamic connector | equal, but Visio also puts it on a layer named `Connector` |
| Rows of a master instance, of a group, changed actions, several edits in a row | opened, saved and reopened; values read back; no equal native action to compare |

The route of a dynamic connector was derived from about 2,900 connectors that Visio drew between
rectangles, ellipses, diamonds and groups, turned and upright, in 23 route styles and beside other
shapes. Where the package calls a route known, all sampled ones matched. As a check on files, 60 pages
with connectors written by the package were opened, before and after a shape was moved here: Visio kept
all 120 paths and their glue. Moving the same shape in Visio gave the same path in all 15 cases that the
package accepts, and in 27 of the 45 that it refuses; there `connectorRouting: 'simple'` wrote the
path.

## Versions 5 and 6, 2026-12-22

The first section tells what was opened in Visio since then.

Visio 16 refused all six sample drawings of these versions with `-2032465725` (blocked by the File
Block settings of the Trust Center). The settings were not changed, so **these versions have no COM
evidence**. The reader was compared with two metafiles that libvisio publishes beside the same
drawings. A Windows program recorded them through GDI, presumably Visio, but the producer is not
recorded. Of the 61 lines and outlines in each, 41 (version 5) and 43
(version 6) lie within 1.6 pixels of an outline that was read. The rest are line ends, boxes behind
text, two extension lines in version 5, and in version 6 one outline. Bold and italic runs, text
background colours and the frame's fill colour of version 6 equal the fonts and brushes.

Cells, actions, fields and connections of version 6 were checked without Visio, by comparison with
masters of the same name in a version 11 drawing that libvisio publishes: user rows, shape data and
connection points are equal, and actions differ only in prompts, which are empty in the version 11
file. That drawing's page is a different one, so it says nothing about the shapes on the page.
Every position and size cell in three samples equals the separately decoded transform.

Version 5 was compared with version 6: libvisio publishes two drawings in both. In
`PlanWithDimensions` (50 shapes) names, fills, shape data, actions, layers, styles and connections
are equal. Lines differ in 2 shapes, widths in 7 and positions in 1; those values also differ in the
records of the two files. User cells differ in 6 shapes, in one row each, where version 5 stores no formula. In
`TextFieldsWithUnits` 12 shapes agree in all but the default tab stop, and two fields are refused in
both. All 1,893 formulas of three drawings were followed to their end. No sample has a text of
version 5 with more than one run.

An earlier attempt to convert the records in place was refused by Visio. It kept the ids of named rows
in their lists, which no version 11 file that was compared does; whether that was the reason was
not checked. The upgrade in the first section of this page replaced it.

## Containers of the gallery and rows with names, 2026-12-26

- The 14 container masters of Visio's gallery were taken from a drawing with `addMasterFrom` and put around the same two shapes by Visio and by `addContainer`. Of 456 places and sizes, 454 were within 0.002 inch; the other two follow the width of the heading, for which the test had an estimate.
- With the heading styles 0, 2 and 3 on all 14 (42 containers, 7,263 cells), every difference was in the width of the text, or in a text that Visio shows as empty as well.
- Visio opened 28 of these drawings, saw a container with its two members, and fitting it again changed none of 17,513 cells.
- Up to version 0.18.0 an instance placed by `addMasterInstance` showed no user rows, properties, actions, controls, named connection points or hyperlinks in Visio, and rows added to a master did not appear in its instances. Both now follow Visio's own files.

## Variable-size blocks, 2026-12-22

Earlier versions refused to move a page block because Visio rejected the result as corrupt. The
cause is now known. An **uncompressed pointer table** (format `0x50`) occupies four bytes more than
the length in its pointer; the four zero bytes behind it are the size slot that a compressed table
keeps as a decoded prefix. The rejected candidates had moved the page table without that slot.
Four controls that changed only block positions isolate it (`native-literal-transform.vsd`, Visio 16):

| Candidate | Visio |
| --- | --- |
| Page block appended, page table appended without the four bytes | rejected, `-2032466840` |
| Page block appended, page table appended with the four bytes | accepted |
| Page block recompressed to another length, table with the four bytes | accepted |
| Page table alone appended with the four bytes | accepted |

No checksum or other relocation metadata is involved. The writer keeps the physical block order,
moves everything behind a changed block, and rewrites each pointer, the trailer pointer and the
document size. It refuses a stream where a table has no slot or a pointer cannot be resolved.

Text edits were then checked on `native-rich.vsd` (character, paragraph and tab runs, a field, a
group, a master instance) and the three older native fixtures: 19 edited files, each opened, saved
as a Visio 2003-2010 drawing and reopened. Shorter, longer, emptied, multi-paragraph and Unicode
texts all opened and were unchanged by the save and reopen. For the ten rich-drawing edits the
snapshots were also compared with the unedited drawing: the text read back exactly, the formatting
row of every character matched the stored runs, the field kept its value, and the captured cells of
all other shapes, masters and styles were unchanged.
A list chunk with a wrong child count was rejected as corrupt, so that count is not optional.

Reproduce with `scripts/native-visio-batch.ps1 -Dir <folder of edited files> -Reopen`.

## Transform, geometry and format edits, 2026-12-22

Each edit was made twice on the same drawing: by this package, and by Visio 16 through COM. The
ShapeSheet of every shape on the page (formulas and results, geometry rows, character and paragraph
rows, run boundaries) was then compared between the two.

- **24 transform, endpoint and geometry edits** on `native-rich`, `native-hierarchy` and
  `native-formulas`: resized and moved boxes, a spline, polyline, Bezier, ellipse, picture, field
  text, group, group member and master instance, line ends, and geometry points. All were identical
  within 1e-9.
- **13 line, fill, text block, character and paragraph edits**, on shapes with their own records,
  with styles and with a master. Values and run boundaries were identical. In two of them the text
  runs after the first store constants where Visio stores `THEMEVAL()` with the same result.
- **Layer switches** and all edits above also opened, saved and reopened without a change.

Two rules came out of rejected or wrong candidates: a compressed colour table carries its decoded
size in its first four bytes, and a run count of zero means "the rest of the text" only in a list
with one run.

The format reader was compared with the ShapeSheet of every shape and master in the three fixtures:
4,196 values, no difference.

# Earlier gate, 2026-10-03

## Exact decoded-length text safety in 0.10.1

An additional native-generated fixture exposed an admitted 0.10.0 text edit
that Visio rejected: `Hello\n\n` to `Jello\n\n`. The old encoded-fit strategy
could add decoded zero suffix bytes. 0.10.1 preserves both the original encoded
allocation and exact decoded block length, using bounded token variations.
Edits without a safe exact fit refuse atomically.

Five production text cases pass fresh Visio open, native save and reopen, with
only the captured target text changed. This includes Jello/World/Again/Hallo in
the new literal fixture and World in the original three-shape fixture. The
new Jello artifact SHA256 is
`7cbe62c046c62662dda6edb17dc56828b3eb575060ff9868952b083dce52c832`;
the original fixture's current World artifact is
`1d8d6d2c214490d4676adc758e4b1e8a0d383449d2cdb146e9bec47c829050bc`.
No-op bytes are exact; repeated model edits reproduce the natively tested Again
artifact. Run `node scripts/prepare-native-vsd-text-safety-edits.mjs` after
building to reproduce candidates and record module/artifact hashes. Generation
does not itself validate Visio. See the full
[native evidence and limits](https://github.com/ChristopherVR/ole2/blob/main/test/fixtures/NATIVE-VALIDATION.md).

That release did not check native transform editing, rendering, nonempty masters and layers, or general
ShapeSheet evaluation; the sections above do, except for rendering.

## Historical bounded text writing in 0.10.0

The production text writer now compresses eligible edits into the original leaf
allocation, preserving all page/table offsets. The owned native fixture's
`Hello\n\n` to `World\n\n` output SHA256 is
`cc257f441f2d30fb30ea9b0281fcf4570c092532518a4894a28fee4ae9bf3bdb`.
Visio 16 opens it and its native save/reopen; the captured target text changes
from `Hello\n` to `World\n` and all other captured fields stay unchanged.
This is positive evidence for that text case. Native transform editing and
rendering remain separate unverified work.

With an explicit trusted 0.10.0 built module,
`node scripts/prepare-native-vsd-text-edits.mjs C:/trusted-ole2-0.10.0/dist/index.js`
reproduces the historical output and records module hashes. Run `native-visio-snapshot.ps1` against
the original and output, using an explicit target-text delta; the generation
driver itself does not launch or validate Visio. Capacity, field, overlap and
resource-budget refusals preserve bytes and state.

## Historical corruption and containment

Microsoft Visio **16.0.20430.20140, AMD64** accepted the repository-owned
`test/fixtures/vsd/native-visio16-v11.vsd`. The fixture SHA256 is
`c6c97822e7bb2cc3e96da9d7d35fe74ac16a7f2c90d19ad4c80967d2896e0974`.
It contains one 8×11-inch page, three shapes (rectangle, one-dimensional line,
Unicode label ending in U+03A9), six styles, zero masters, and zero layers.
Its generator starts with a blank document and sets neutral fixture metadata.

The published 0.9.0 codec produced a **corrupt file** when shape 1 stored text
changed from `Hello\n\n` to `World\n\n`. Visio rejected output SHA256
`17da1ec00dc7a62bf1d4e84b8d43bc7729935b6b12b4986094f0fa99b14e2677`
with HRESULT `-2032466840`. This failed native result remains part of the evidence.

The reviewed containment fix `6eff0b937048c85b852706edb3568fde8bd0329b`
refuses that operation with `unsafe-block-relocation`. Both its no-op setter
and refused-edit serialization retain the original bytes, text, revision 0,
and clean state. **Fresh Visio instances accepted both serialized files.**
Their full captured snapshots matched the baseline: page dimensions/scale,
IDs/names/text, cell formulas and results, geometry row types/cells, child and
connection counts, master/layer arrays, and style count. Native baseline
SaveAsEx/reopen also preserved those captures. Refusal is not successful writing.

The independent local report records **19 cases, eight accepted native controls,
11 native rejections, and 22 named passing assertions**. Three safe root/size
relocation controls preserved the whole native snapshot; page/page-table
relocation controls failed even without semantic changes. The old handcrafted
fixture and its edits were rejected as an unrecognized version
(`-2032466854`), despite earlier independent libvisio acceptance.

This is the historical 0.9.1 containment gate. Current bounded-compression text
writes admit the tested World edit; this refusal driver requires the explicit
trusted 0.9.1 build, rather than the current dist:

```powershell
node scripts/prepare-native-vsd-refusal.mjs C:/trusted-ole2-0.9.1/dist/index.js
pwsh -NoProfile -File scripts/native-visio-snapshot.ps1 -InputPath .native-validation/native-visio/native-noop.vsd -OutputPath .native-validation/native-visio/noop.json
pwsh -NoProfile -File scripts/native-visio-snapshot.ps1 -InputPath .native-validation/native-visio/native-refused.vsd -OutputPath .native-validation/native-visio/refused.json
```

The 0.9.1 release integrates that containment fix at
`7592548eeb05b7e1577531400cade63e2a2fad7e`. It requires each encoded leaf to fit
its original allocation exactly and does not relocate page or ancestor blocks.

The driver can take an explicit trusted built `index.js` path and output
directory as its first two arguments. Its manifest records exact module and
artifact hashes. Generate fresh original content with
`test/fixtures/vsd/generate-native-fixture.ps1`; Office timestamps may vary.
The harness uses a new `Visio.InvisibleApp`, events disabled, and
[OpenEx flags 458](https://learn.microsoft.com/en-us/office/vba/api/visio.documents.openex)
(read-only, hidden, no MRU, macros disabled, no workspace).
[EventsEnabled set to false](https://learn.microsoft.com/en-us/office/vba/api/visio.application.eventsenabled)
also prevents RUNADDON execution during formula evaluation. Each case has a
45-second bound; cleanup uses only the owned HWND-derived Windows PID,
start time, and executable proof. All 19 recorded owned processes exited.

Limits: the stored model includes a terminal paragraph LF omitted by COM Text.
The binary version is 11; COM Document.Version returns 983040 on reopen and
720896 immediately after the explicit legacy save setting. The line transform
writer refuses `missing-or-formula-transform`. Zero masters/layers provide no
positive coverage for those features. No visual/render fidelity, evaluated
styles/formulas/masters, arbitrary geometry editing, or full VSD parity is claimed.

## Connectors, containers and masters

All of these were compared with Visio 16.

- **Shapes that pass.** In about 2,900 drawings Visio moved, turned, resized, copied, added or deleted a shape near a
  connector that joins two others. A connector changed when its path had been within 0.1875 inch of the old place of
  the shape or was within 0.375 inch of the new one, and then got the path that a new connector would get; there was no
  exception outside groups and beyond 0.0004 inch from these limits. Then 520 edits with a new seed were made by both: of 434
  that this package could draw, 352 came out as in Visio, 43 of them with a new path, 82 were refused, and none
  differed. In 420 more, the shape lay over
  one of the two joined ones: 334 came out as in Visio, 86 were refused, none differed. `passing-shapes.json` holds
  310 of all these. A connector avoids a part of a group by the box of that part.
- **Crossing connectors.** Visio moved one shape on each of 300 pages. This package wrote 145 of the
  pages, all equal to Visio's in corners and arcs, and refused the others. 150 of the pages, with 70 of
  the written ones, were not used to find the rules. The fixture `native-crossings.vsd` holds 60 of them.
  Visio opened the pages that this package had moved and read the same 142 connectors.
- **Line jumps.** With other page settings for jumps, 550 drawings that were not used to find the rules had the lines of
  Visio, 457 of them with arcs or gaps, and so had 437 of them after one shape moved; none differed
  (`line-jumps.json`). Visio treats lines otherwise once a drawing was saved. In 118 drawings that it opened, one shape
  was moved or deleted, or a connector deleted or added: 110 results were the same, 8 were refused
  (`opened-line-jumps.json`).
  Of 320 more drawings with jumps of every form and order, not used to find the rules, 120 were saved and opened
  first. Then shapes and connectors were moved, added, deleted or put in front or behind. Of the drawings and
  changes that were written none differed from Visio (which failed itself in 31), apart from 15 samples with `LineJumpCode` 4 or 5 in which Visio
  drew no jumps at all: it stops drawing these after some dozen pages in one session (`line-jump-edits.json`).
- **Glue to points inside shapes and with a direction.** A direction leads into the shape, so the line leaves on the
  other side. Of 660 new samples, a part of them turned, turned over, ellipses or diamonds, 293 were written and none
  differed from Visio (`glued-points.json`, `native-glued-points.vsd`). The others were refused, most of them because
  a line lies too close to another or the end at a whole shape is not known.
- **Spacing, free ends and `ObjType`.** In 418 new samples a shape was moved, resized or deleted or its cell `ObjType`
  was changed, most of them on pages with other spacing, beside other connectors or with an end that is not glued. 263 were
  written and none differed from Visio; the others were refused. Visio opened two drawings with 183 connectors
  that this package had written and showed the same paths (`native-led-anew.vsd`). Beside a shape that a connector leaves
  to the right or upwards, other lines keep a little farther away only if the width or height of the shape does not get smaller in single precision;
  earlier versions of this package did not know that and wrote some lines beside such a shape 1/64 inch off.
- **Connectors among shapes, points and free ends.** Later rounds measured about 29,000 single connectors. The last 3,550
  were made with new numbers after the rules were final: 2,102 were written, none differed from Visio, and the others were
  refused. They were 600 with shapes in the way (573 written), 550 with one or no glued end (410), 650 between two
  connection points (285), 1,200 from a point to a whole shape (646) and 550 between shapes that overlap, in all styles
  (188). In 751 from a point to a whole shape just before them two differed, and the rule was made narrower. 500 more
  between shapes that overlap gave 280. `led-routes.json` holds 280 connectors of these rounds.
- **Connectors between points, measured again.** New rounds between two connection points at first had one to three wrong
  lines each, and the rules were made narrower. That refused lines that 1.0.0 wrote rightly, so 900 of those were
  drawn: 1.0.0 was right in 884. The refusals now hold only for the narrow cases that were wrong. The last rounds were
  made after that: of 2,960 connectors 2,328 were written and none differed from Visio. They were 1,000 between two
  shapes alone (873 written), 1,000 with other shapes near (836) and 960 with other spacing (619), about half of them
  on grids. 1.0.0 wrote 2,026 of them rightly; ten of these are refused now. Of 1,199 from a point to a whole shape
  885 were written and none differed. `led-points-turned.json` holds 12 of the connectors that were wrong before, and
  175 that had been refused without need.
- **Lines around a shape that sticks out.** Where a line leaves one side of a shape and the other shape sticks out on that
  side, it can go around either end of that shape. 1.2.0 often took the wrong one. The rounds above had hardly any such
  connectors with ways of nearly the same length. Visio takes the shorter way, although it has two corners more, when the
  other end lies more than 3/16 inch behind the first line. Of 1,500 new connectors made for this case 1,307 were written
  and none differed; 1.2.0 wrote 286 of them wrongly. 41 that 1.2.0 wrote rightly are refused, because both ways are
  equally long or a line lies near a limit. `led-points-around.json` holds 293 such connectors.
- **Shapes that nothing is glued to.** A shape with `ObjType` 0 had counted only while a connector was glued to it. In fact
  Visio runs a line straight through such a shape while the line has one bend at most, and leads every other line around
  it. On 900 new pages with one in the way, in all styles, 1.4.0 drew 68 of the lines wrongly. None that is written now
  differs, nor on 440 more with straight lines and single bends. On 1,020 pages the shape itself was moved, deleted, added
  or given another `ObjType`: one line differed, after a change from 2 to 0. `led-past.json` holds 504 samples.
- **From a point that faces away.** A line from such a point to a whole shape goes back around one end of its own shape.
  1.4.0 took the farther end in 25 of 157 lines that it wrote. Those are refused now, with 14 that were right. In 420 new
  samples 87 lines were written and one differed. 160 are in `led-point-shape.json`.
- **From a point in the other shape.** Where a connection point lies inside the whole shape at the other end, Visio goes
  out past the side ahead by `LineToNode`, along it to its middle and back. 1.2.0 often drew one straight line. Of 4,200
  connectors, the last 1,000 made after the rule was final, 4,096 were written and none differed. 143 of them are in
  `led-point-shape.json`.
- **Ends that are not glued.** Styles other than right-angled follow the same rules as between two shapes, with an end
  without a size. Another connector does not move straight lines. It moves lines of tree and flow styles, and between
  right angles the place where a line leaves a whole shape. Of the last 2,000 connectors, in all styles and half of them
  beside other shapes, none that was written differed. From drawings that Visio saved a shape was moved on about 1,500
  pages, 960 of them with another connector: about 600 lines were written and none differed. 1.2.0 wrote 8 wrongly, all
  beside another connector.
- **Networks and nearly level sides.** Networks (`RouteStyle` 9) had been taken for right-angled lines. 1.2.0 wrote 88 of
  4,950 new networks from connection points wrongly; the kinds that differed are refused now. 5,900 connectors were made
  with sides that are nearly level or shapes that hardly face each other, half of them on a grid of 1/16 inch. 1.2.0 wrote
  about 30 of them wrongly. After each round the kinds that differed were refused, and the last round of 1,100 still had
  one, which is refused too. A last check of 900 connectors of all kinds had one from the top of a shape around a wider
  one below it; that is refused too. `led-loose.json` holds 1,116 samples of all this.
- **Pages with several connectors.** 750 pages were drawn event by event in Visio and by this package, again with new
  numbers: 2,883 of 3,027 new connectors, 1,294 of 1,330 moves of shapes, 333 changes of `ConFixedCode`, 118 deleted
  connectors and 122 of 123 changes of the order came out as in Visio, the others were refused, and none differed. For the
  one change of the order that was not written `doc.simpleRoutes` lists the connector. On 550 more
  pages 398 moves of groups and shapes were written and none differed. `page-events.json` holds 64 pages.
- **Pages with shapes on a grid.** The shapes above lay at random places, so sides and lines were never exactly in line.
  On 196 pages with shapes on a grid of 0.25, 0.5 or 1 inch 7 of 1,061 changes differed. The room that a line takes from a
  straight line (1/16 inch) and that a connector takes beside the shape that it leaves (1/32 inch) also counts where the
  line or the side of that shape lies exactly on the end of the free part of a side. It does not count when they lie
  outside, and for a line with a corner not at an end where the joined shape cuts the side. With this rule 1,010 changes
  on these pages were written and 61 refused, and none differed. On 320 fresh pages, 120 of them crowded, 1,718 changes were
  written, 116 were refused and none differed; so were 219 and 12 on 53 fresh pages chosen because something ended there.
- **Shapes that overlap, thin shapes and straight lines.** About 19,000 more connectors were measured. The last 1,584 were
  made with new numbers after the rules were final: 1,214 were written, none differed, and the others were refused. The
  version before wrote 808 of them right and 25 wrong. Its faults were in shapes thinner than a tenth of the sum of the shorter
  sides, in straight lines within a degree of level or upright, which join the middles of two sides instead of the corners, and in
  lines between centres where one centre lies on the edge of the other shape. In 42,000 random cases both versions wrote
  the same path in 23,527, the new one wrote 9,418 more and none less, and 664 differed: Visio drew all of these as the new one.
  `led-overlaps.json` holds 764 of these connectors.
- **Type of a line.** 36 lines with `ObjType` 0, 1 or 2 and none, one or two glued ends: a shape that came in the way
  changed only lines with 2. When the shape of a glued line with 0 or 1 moves, Visio only calculates its cells anew: the ends
  go with their points or to the middle of the side that faces the other shape, and the path keeps its form and goes with its
  begin. Of 1,420 such lines between two rectangles 1,071 followed this in all cells, and the others are refused, because the
  side was not certain. On 180 more pages that Visio drew and saved, this package wrote 147 of the moves and changes of
  size; one that left the shape where it was differed, and none of the others. Visio opened 90 of these pages again and showed the same paths
  (`native-unled-lines.vsd`).
- **Lines nearly without width or height.** Such a line gets a room of 0.25 inch, to the left or downwards if its end lies there.
  Earlier versions did not know that and refused edits of 12 of 24 measured pages with such lines; now all 24 are written as in Visio.
- **Parts of groups.** Of 250 connectors that are glued to a group or to one of its parts, all 66 to a part avoid the other
  parts that connectors avoid, and all 184 to the whole group cross its parts freely.
- **Jumps near corners and each other.** A jump goes when it is nearer to a corner than half its width, and jumps that
  overlap become one. This held in 1,080 drawings with arcs and 600 with the other forms, apart from those within 0.001
  inch of the limits (`near-jumps.json` holds 100).
- **Instances.** The record that finds the shapes of a master in an instance held a wrong place in files of earlier
  versions of this package. Now 23 instances of upgraded drawings, and the connectors and instances of new ones, follow a
  change of their size in Visio as Visio's own do; 8 of the 23 did before.
- **Containers.** Fitted and grown containers on the 16 pages of `native-containers.vsd` are equal.
- **Masters.** Deleting a shape of a master gives the formulas and values of Visio's own file, and a
  field put into an inherited text gives Visio's text and fields (`native-masters.vsd`). The connector
  tool of Visio uses a `Dynamic connector` master that this package made.
- **Formulas.** Path functions, dates, times and currency of the system, `EVALTEXT`, `USE`, areas and
  pairs of units have the results of Visio (`system-formulas.json`, `rounded-units.json`,
  `native-paths.vsd`). `unit-results.json` adds 2,150 formulas with units, money, dates and pictures, and
  `native-polylines.vsd` places along polylines. In samples held back from the search, 5,691 formulas with
  units and money and 4,703 places along polylines were calculated without a wrong one; 9 and 127 were refused.
  Later 4,000 `FORMAT` formulas with pictures put together at random were tried that were not used to find the rules:
  3,893 had the text of Visio, 107 were refused and none differed; of 600 with money or texts 238 were calculated and
  none differed. Of 6,000 more with forms for negative numbers and zero 5,672 were calculated and none differed. 1,500
  numbers that end in a 5 and 1,100 fractions showed two rules that 1.2.0 did not have: an exponent is rounded from 17
  digits, halves upwards (1.2.0 differed in 59 of the 1,500), and eighths stay eighths (`4/8`) with a space before a
  fraction without a whole number (it differed in 117 of the 1,100). `picture-results.json` holds a part of them and of
  the samples for the calendars of East Asia. Visio looks for a place along a polyline in 25 steps and may stop at a
  wrong one. With the same steps all of 2,450 new places were equal (`polyline-places.json`).
