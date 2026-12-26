# Owned synthetic binary PowerPoint corpus

`native-text.ppt` contains two simple slides authored exclusively by
`generate-ppt-fixtures.ps1` in desktop PowerPoint16. The first uses compressed
Unicode text; the second has UTF-16 Greek, Japanese, accented text and a surrogate
pair. Both have synthetic notes; a plain rectangle supplies geometry to preserve.
There are no macros, embedded objects, links, charts or personal source documents.
The generated content is repository-owned and covered by the repository's
Apache-2.0 license. Installed Office themes/fonts remain consumer dependencies.

Regenerate with:

```powershell
pwsh -STA -NoProfile -File test/fixtures/ppt/generate-ppt-fixtures.ps1
```

The generator removes document metadata before stamping neutral properties.
Office embeds version details/timestamps, so regeneration is semantic rather than
byte-identical; update the provenance manifest's SHA-256 after inspecting a new
revision. It never opens any existing source documents or activates objects.

The generator uses [Microsoft's SaveAs file-type enumeration](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.ppsaveasfiletype)
(`ppSaveAsPresentation=1`) and
[RemoveDocumentInformation](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.removedocumentinformation)
with [`ppRDIAll=99`](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.ppremovedocinfotype).

Parser regression tests check both encodings and exact-size guarded edits. Native
PowerPoint snapshots are independent evidence for captured text, notes and shape
geometry only; no full rendering, theme, image or unsupported-record fidelity is
claimed. Historical `sample-deck.ppt`/`picture-fixture.ppt` remain unchanged and
their original provenance remains explicitly unverified.

`editing.ppt` is the fixture for general edits. `generate-editing-fixture.ps1`
authors it in PowerPoint 16: placeholders, mixed run and paragraph formatting,
numbering, a hyperlink, a group, rotated and flipped shapes, a connector, one
picture shown twice, and notes. It has no personal content. PowerPoint 16 stores
placeholder text in the slide; tests move it into the outline to cover decks
written by PowerPoint 97-2003 (`outlineDeck` in `test/ppt-editing-helpers.ts`).

`objects.ppt` is the fixture for objects and stored animations.
`generate-objects-fixture.ps1` (needs a built `dist`) authors a packaged text file,
an embedded and a linked sound, and main and shape-triggered effects. PowerPoint
records full source paths, so the script replaces them and saves again.

`charts.ppt` is the fixture for charts. `generate-charts-fixture.ps1` inserts two
new Microsoft Graph charts, one plotted by row and one by column, and a new Excel
chart; a title and one value are changed, the rest is the applications' sample data.

`ooxml-copies.ppt` is the fixture for shapes that PowerPoint also keeps as OOXML.
`generate-ooxml-copies-fixture.ps1` authors shapes, pictures, a line and a title with
effects the binary format lacks, a styled table, and a SmartArt with a small layout
of its own. No layout, picture or theme art that ships with Office is used.

`connection-sites.json` holds the connection sites that PowerPoint 16 gives preset
shapes with changed adjustments. `measure-connection-sites.ps1` (needs a built
`dist`) glues a connector to every site and records where it ends.

`freeforms.ppt` holds three freeforms drawn by `generate-freeforms-fixture.ps1` in
PowerPoint 16: a closed outline, an open one, and a single curve.

`controls.ppt` holds one slide with a command button and a text box from Microsoft
Forms, inserted by `generate-controls-fixture.ps1` in PowerPoint 16 and left unchanged.
