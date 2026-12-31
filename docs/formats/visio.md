# Legacy Visio

*VSD · VISIO*

`parseVsd` returns a `VsdDocument` for binary version 11 drawings (Visio 2003 to 2010), and a read-only one for versions 2 to 6 (Visio 2 to 2002). `createVsd` makes a new drawing, and `upgradeVsd` converts versions 2 to 6 to version 11. This uses legacy binary records; Microsoft MS-VSDX describes a different XML format.

## Typed drawing model

pages and shapes expose real IDs, stored page dimensions/scale, explicit transforms, UTF-16 text and `MoveTo`/`LineTo` geometry.

- Other versions fail checked parsing or remain diagnostic CFB inspection in automatic parsing.
- `transform`, `endpoints` and geometry are stored values: Visio keeps the last result of every formula, and the reader reports that result.
- `line`, `fill`, `textBlock`, `characterRuns` and `paragraphRuns` are the values in effect: the shape's own, its master shape's, or the first in its chain of line, fill or text styles. Lengths and font sizes are inches.
- `effectiveText` is the shape's text or its master's. `picture` returns embedded bytes. `page.name`, `page.layers`, `shape.layerIndexes` and `doc.masters` are also read.
- Compressed pointer/record traversal has input, decoded-byte, depth and record budgets.

## New drawings

`createVsd(options)` returns a `VsdDocument` with one empty Letter page named `Page-1`, or with the pages you list. Sizes are inches; `unit` is the unit that Visio shows for a page. `font` is the font of text without a font of its own, by default Calibri.

```ts
const plan = createVsd({
  unit: 'mm',
  pages: [{ name: 'Plan', width: 420 / 25.4, height: 297 / 25.4 }, { name: 'Back', background: true }],
});
const room = plan.pages[0].addShape({ kind: 'rectangle', pinX: 3, pinY: 2, width: 4, height: 2 });
room.text = 'Room\n';
```

- The drawing starts with the styles of a blank Visio drawing and without masters. `doc.addMaster` makes masters, and `doc.addMasterFrom` copies one from another drawing.
- Page names must differ, and at least one page must be in the foreground.

## Validated drawing order

`page.topLevelShapeIds` and `shape.childShapeIds` resolve owner-scoped `ShapeList` mappings, with `shapeOrderIssue` when order is unresolved.

- Existing shapes arrays remain flat and in physical record order for lookup compatibility; use the new IDs for drawing order and retain group context.
- Copied frozen metadata matches a native two-page group/master/style/layer fixture. Parent and local-coordinate reads are verified.
- Malformed mappings, owners and ranges remain explicit. Aggregate order elements are bounded to 100,000.

## Preserving edits

Edits keep unknown records, block order and other CFB streams.

- `shape.text` accepts text of any length. It must end with a line feed, as stored text does, and may not contain control characters other than tab and line feed.
- Character, paragraph and tab runs follow the edit: inserted text joins the run it touches, and a run that loses all its text is removed.
- Fields appear as U+FFFC. Text around them can change; their number changes only through the calls below.
- `shape.fields` lists them with their formula, format and shown text. `insertField(position, 'Width', '0.00 u')` puts one into the text, `setField(index, {formula, format})` changes it and `deleteField(index)` takes it out. A format is a picture or the number of one of Visio's own formats.
- A shape, group or picture without a text gets one when `text` is set.
- A same-length edit that fits is stored in place, byte for byte as before. Anything else moves the blocks behind it and rewrites every pointer to them.
- Shared or overlapping blocks and unresolved pointers refuse without changing the document.
- `shape.transform = {...}` works for top-level shapes, group members, groups and master instances. A changed value becomes a constant, and every formula that reads it, on the page or in a master, is evaluated and its stored result updated. Visio does not do this when it opens a file.
- An instance that no longer matches its master's size gets its own geometry, with the formulas still inherited. Resizing a group does not resize its members, unless their cells refer to the group.
- `shape.endpoints = {...}` moves the ends of a line; its pin, size and angle follow.
- `shape.setGeometryRow(section, rowId, {x, y, ...})` changes coordinates of any row that is read. `setGeometryPoints` replaces the points of a polyline or NURBS row.
- `setLine`, `setFill` and `setTextBlock` change the named values. Colours are RGB; a new colour is added to the drawing's colour table.
- `setCharacterFormat(changes, {start, end})` and `setParagraphFormat` split runs at the ends of the range. A paragraph range grows to whole paragraphs. `doc.addFont(name)` adds a font to use.
- `page.setLayer(index, {visible, printable, locked})` changes layer switches.

## Shapes and pages

- `page.addShape` draws a `rectangle`, `ellipse`, `line`, `polyline`, `text` or `picture`; `page.addMasterInstance(masterId, {x, y})` places a master that the drawing holds.
- `shape.duplicate()` and `shape.delete()` include group members and comments. Deleting a shape releases connectors that are glued to it and takes it out of its group, its layers, its containers and the drawing order. Formulas of other shapes that read it become constants with their last value, as in Visio.
- `shape.delete()` of a shape inside a master takes it out of every instance too, as in Visio. Instances and new connectors join the layers of their master.
- Guides are copied and deleted the same way; shapes that were aligned to a deleted guide stay where they are.
- `shape.reorder(index)` changes the drawing order; 0 is at the back.
- `doc.addPage`, `page.duplicate(name)`, `page.delete()`, `page.move(index)`, `page.name = ...`, `page.setSize`, `page.setScale` and `page.backgroundPageId` edit pages. `doc.pageOrder` lists page ids in the order that Visio shows.
- `addGeometrySection`, `deleteGeometrySection`, `addGeometryRow`, `deleteGeometryRow` and `setGeometryFlags` change outlines.
- `addLayer`, `renameLayer`, `deleteLayer` and `shape.setLayerIndexes` edit layers; `doc.addStyle`, `doc.deleteStyle` and `shape.setStyles` edit styles; `shape.setPicture(bytes)` replaces a PNG, JPEG, GIF or TIFF picture.
- The names of deleted pages, masters, styles, shapes and rows stay in the file, and so can released parts of it. `doc.compact()` takes them out, for example before sharing the drawing.

## Masters

- `doc.masters` lists the masters; `doc.master(id)` gives one with its `name`, `prompt`, `keywords`, size and `shapes`. Its shapes are edited like those of a page, and instances on the pages follow in everything that they inherit.
- `doc.addMaster(name)` adds an empty master, and `doc.addMaster(name, {pageId, shapeId})` one made from a copy of a shape. `master.addShape` draws in it.
- `master.setIcon((x, y) => color)` draws the icon of 32 by 32 points that a stencil shows, with the sixteen colours of Windows.
- Deleting a shape of a master deletes it in every instance. Where the outer shape goes, Visio leaves an empty group, and so does this.
- `master.duplicate(name)` copies a master. `doc.addMasterFrom(otherDoc, masterId, name?)` copies one from another version 11 drawing, with the styles, fonts, colours and names that it needs. A style or font that the drawing already has by that name is used as it is.
- `master.delete()` removes a master. As in Visio, its instances stay and become shapes of their own.

## Connections

`page.connections` and `shape.connections` list which end of a connector is glued to which shape, and to which connection point.

- `page.addConnector(from, to)` draws a dynamic connector between two shapes. The first one also adds the `Dynamic connector` master and the style `Connector`. `line.connect(end, shapeId, pointIndex)` glues the end of a line to a connection point, and `disconnect` releases it.
- Moving or resizing a shape moves the ends that are glued to it. Ends at connection points always follow, and a connector between two connection points, on the sides of shapes, inside them or with a direction of their own, is led again as Visio does. The route of a dynamic connector is written only where it is known to equal the one that Visio draws; otherwise the move is refused with `glued-connector` or `obstructed-connector`.
- Routes follow the route style of the connector or its page, between rectangles, ellipses, convex polygons and groups, turned or not, and beside shapes that connectors are led around. Where right-angled connectors cross, one line gets the small arc, gap or corners that the page asks for (`LineJumpCode`, `LineJumpStyle` and the factors and directions beside them), and loses them when the other line goes away. Where the line that was led last jumps, this library finds that line by the jumps in the drawing.
- When a connector is drawn or a shape moves, Visio leads all connectors near it anew, one by one in the order in which they were drawn, and this library does so too. A connector whose cell `ConFixedCode` is 2 keeps its corners, and only its ends follow the shapes; with 3 it is led anew when a stretched line would get too short, and with 1 also when a shape comes in its way:

  ```ts
  const kept = createVsd();
  const high = kept.pages[0].addShape({ kind: 'rectangle', pinX: 2, pinY: 8, width: 1, height: 1 });
  const low = kept.pages[0].addShape({ kind: 'rectangle', pinX: 6, pinY: 4, width: 1, height: 1 });
  const byHand = kept.pages[0].addConnector(high.id, low.id);
  byHand.setFormula('ConFixedCode', '2');
  high.transform = { ...high.transform!, pinY: 9 };
  byHand.geometrySections[0].rows; // As many corners as before: only the lines at the ends follow.
  ```

- Connectors that are glued to other shapes change too when a shape that they avoid comes near them or leaves, as in Visio. A shape is avoided while a connector is glued to it, or when its cell `ObjType` is 1. Any other shape with `ObjType` 0, as new shapes have, is avoided only by connectors that take more than one bend; a straight line or one with a single bend runs through it. This holds for moving, resizing and deleting it, for a change of `ObjType`, for `addMasterInstance` and for `addConnector`; copies made with `duplicate` change nothing. A line whose own `ObjType` is 0 or 1 is never led around a shape. It holds for connectors with one end that is not glued too, and for pages with any spacing (`AvenueSize`, `LineToNode`).
- `doc.connectorRouting = 'simple'` writes a plain path instead of refusing. `doc.simpleRoutes` then lists each such connector with the reason. The connector stays glued, and Visio may draw it differently once one of its shapes is moved there.

## Shape data and other rows

- `shape.userRows`, `shape.properties`, `shape.actions` and `shape.connectionPoints` include what the master supplies.
- `setUserRow`, `setProperty` and `setAction` change the fields they are given, and add a row when there is none with that name.
- `setUserRow('Total', {formula: 'Width*2'})` and `setProperty` take a formula in place of a value. `setAction('Grow', {menu: 'Grow', action: 'SETF(GetRef(Width),"3 in")'})` stores what the action does.
- `addConnectionPoint({x, y})` adds a point that follows the size of the shape and returns its index. `setConnectionPoint` and `deleteConnectionPoint` take that index.

## Hyperlinks, comments and containers

- `hyperlinks`, `setHyperlink(name, {address, subAddress, description, newWindow, ...})` and `deleteHyperlink(name)` exist on shapes and on pages.
- `page.comments` lists text, author, date and the shape that a comment is about. `page.addComment({text, author, shapeId})` returns its index for `setComment` and `deleteComment`. Comments follow a shape that is moved.
- `shape.isContainer`, `containerMembers` and `containers` tell which shapes lie in which container. `page.addContainer(shapeIds, {margin, text})` draws a plain frame behind the shapes; `addContainerMember` and `removeContainerMember` change what belongs to it. With `{heading, headingHeight}` the container gets a heading.
- A container with the look of Visio's gallery is an instance of its master. Take the master from a drawing that has one with `document.addMasterFrom(source, masterId)` and call `page.addContainer(shapeIds, {masterId, heading, headingStyle})`. Sizes that follow the text of the heading need `document.formulaSettings.measureText`.
- `shape.fitContainer()` sizes a container to its members, `shape.expandContainer(shapeIds)` makes room for shapes, and `shape.moveContainer(x, y)` takes the members along. `addContainer` and `addContainerMember` do the same with their `resize` option. Without these, the frame keeps its size and members stay where they are.

## Formulas

- `shape.cell('Width')` and `page.cell('PageWidth')` read any ShapeSheet cell by its Visio name: `formula` as Visio shows it, the current `value` with its `unit`, an `error` such as `#DIV/0!`, and whether the shape only inherits the cell.
- `setFormula('Height', 'Width*0.5')` gives a cell another formula or a constant. The result is calculated and stored, the cell is entered in the reader lists of the cells it names, and every cell that reads it gets its new result.
- Formulas are written in English with decimal points, as in Visio's `FormulaU`. References can name cells of the shape, other shapes of the page (`Box!Width`, `Sheet.4!Width`), `ThePage`, `TheDoc` and `Styles!name!`.
- The path functions, such as `PATHLENGTH(Geometry1.Path)` and `POINTALONGPATH`, are calculated from the geometry. Along a polyline Visio often finds another place than the right one; the result is then the one of Visio.
- `FORMAT` and the formats of text fields know the pictures of Visio for numbers, dates, lengths of time (`[h]:mm`) and the calendars of Japan, Taiwan, China and Korea (`ggg_je_j'年'`).
- An amount of money, such as `CY(12.5,"EUR")`, is stored with its currency; `value` gives the number with the four decimals that Visio keeps.
- `doc.formulaSettings = {locale, measureText}` tells what is not in the drawing. `locale` holds the date, time and currency formats of the system. `measureText` gets a text with its formats and a width and returns its size in inches, for `TEXTWIDTH` and `TEXTHEIGHT`; `vertical` is set for text whose lines run down.
- A formula that is not calculated here, such as `USERUI`, is refused with a reason. Pass its result as a third argument to store it anyway.
- A formula that fails in Visio is stored with its error, and the cell keeps the value it had.

## Versions 2 to 6

`doc.version` is 2, 3, 4, 5, 6 or 11; Visio 2000 and 2002 both write 6. The older ones are converted in memory and read with the same model; every edit throws `version-5` or the like and leaves the file as it is. Only `compact()` works: it clears bytes that nothing uses.

- Everything above can be read except `comments` and containers, which throw `version-5` or the like: no drawing with a comment was found, and containers came with Visio 2010.
- A file of version 2 is the drawing stream itself, not a compound file.
- A few rows of masters in version 5 hold a value without the formula behind it; such a row has no `formula`.
- Text is stored in a code page: version 6 uses the character set of each font, older ones the code page in the document properties. The final zero is reported as a line feed, as in version 11.

`upgradeVsd` builds the content again in a new version 11 drawing that can be edited like any other. Ids of pages, masters, styles and shapes stay. The old bytes do not change, and `lost` names what the new drawing does not have or shows differently, for example `the VBA project` when a damaged one could not be read. The VBA project, pictures with their cropping, linked and embedded objects, controls, hyperlinks, tab stops, headers and footers, print setup, printer settings, events of add-ons, open stencils and custom XML come across. Visio 16 opens the stencils that it finds, prints with the default printer when the stored one is missing, and drops custom XML when it saves. A picture or object that cannot be read becomes an empty frame.

```ts
const upgrade = upgradeVsd(oldBytes);
const upgraded = upgrade.document;
upgraded.addPage({ name: 'Notes' });
upgrade.lost; // Empty when everything came across.
```

The edit refuses, without changing the document, when a dependent formula uses a function that is not calculated here (see [limitations](../limitations.md)), when the route of a glued connector is not known, when the line itself is glued, or when the master cannot be resolved.

## Evidence and limitations

Visio 16 opens, saves and reopens the text, transform, endpoint, geometry and format edits listed in the [native gate](../visio-com-native-validation.md), and reports the same cells as when Visio makes the edit itself. The handcrafted `owned-v11.vsd` fixture is rejected by Visio and only tests parser mechanics.

- Version 1 is not supported.
- A text run that gets its own row stores the values it had, so a cell that followed the Visio 2013 theme no longer does.
- `inspectLegacyVisio` still validates the signature/version/`TrailerStream` pointer for compatible inspection layouts; inspection is separate from drawing decoding.

## Example

```ts
import { createVsd, parseVsd, upgradeVsd } from '@christophervr/ole2';

const drawing = parseVsd(vsdBytes);
const shape = drawing.pages[0].shapes.find(shape => shape.id === 1);
shape.text = 'World\n\n'; // Native fixture stores Hello plus two LF characters.
shape.transform = { ...shape.transform!, width: 3 };
shape.setLine({ weight: 2 / 72, color: { red: 200, green: 0, blue: 0 } });
shape.setCharacterFormat({ bold: true }, { start: 0, end: 5 });
shape.setFormula('Height', 'Width*0.5'); // Follows the width from now on.
const saved = drawing.serialize();
```

New content:

```ts
const flow = parseVsd(flowBytes);
const page = flow.addPage({ name: 'Flow', width: 11, height: 8.5 });
const start = page.addShape({ kind: 'rectangle', pinX: 2, pinY: 4, width: 2, height: 1 });
const end = page.addShape({ kind: 'rectangle', pinX: 7, pinY: 4, width: 2, height: 1 });
const connector = page.addConnector(start.id, end.id);
start.setProperty('Owner', { label: 'Owner', value: 'Ana' });
end.transform = { ...end.transform!, pinX: 8 }; // The connector follows.
connector.connections; // begin: start, end: end
```

`shape.geometrySections` exposes Geometry-header record IDs, `noFill`, `noLine`,
`noShow` flags and explicit rows: `moveTo`, `lineTo`, `arcTo`, `ellipse`, `infiniteLine`,
`ellipticalArcTo`, `splineStart`, `splineKnot`, `polylineTo` and `nurbsTo`. Rows keep their
ShapeSheet operands; no path is flattened. Polyline and NURBS points marked relative are fractions
of the shape's size. Section and row snapshots are detached and frozen. The flat `shape.geometry`
array keeps its MoveTo/LineTo compatibility behavior. Unknown section flags and undecoded rows set
the section's `unsupported` flag. Rows retain physical record order.
[libvisio's binary VSD parser](https://github.com/LibreOffice/libvisio/blob/master/src/lib/VSDParser.cpp)
served as a layout reference, and the row values were checked against the ShapeSheet in Visio 16.
Guides are read as shapes of kind `guide`.
