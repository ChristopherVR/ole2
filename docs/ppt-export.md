# PPT export

`buildPptFile` creates a PowerPoint 97-2003 `.ppt` from a framework-neutral `WDeck` model: text, shapes, pictures, notes, embedded objects and optional RC4 encryption.

```js
import { buildPptFile } from '@christophervr/ole2/legacy-ppt-writer';

const pptBytes = await buildPptFile({
  widthEmu: 9144000,
  heightEmu: 5143500,
  slides: [{ shapes: [] }],
  pictures: [],
});
// Save pptBytes as a .ppt file. Pass { password: '...' } as a second argument
// only when legacy RC4 output is required.
```

Converting a PowerPoint viewer document into `WDeck` is the job of `pptx-viewer-core`, which consumes this shared binary implementation. Creating a new deck is separate from editing an existing one with `parsePpt`.

## Masters

`WDeck.masters` writes one `MainMaster` per entry and `WSlide.masterIndex` points each slide at its own. A deck without `masters` writes one master from `masterStyles` and `master`.

## Pictures

BLIPs are `png`, `jpg`, `emf`, `wmf` and `dib`. `preparePptDeck` (see below) turns pictures given as `gif` or `tif` into PNG, as PowerPoint's own 97-2003 save does. An animated GIF is kept inside the PNG, where PowerPoint finds it again. TIFF files can hold whole numbers of 1 to 32 bits or floating-point numbers, grey, palette, RGB, CMYK, YCbCr or Lab colours, in strips or tiles, with LZW, Deflate, PackBits, fax or JPEG compression.

### SVG files

`preparePptDeck` turns pictures given as `svg` into enhanced metafiles (EMF): shapes, lines and text stay sharp at any size, and every version of Office draws them. `convertSvgToEmf(svg, { loadImage })` is the same conversion as a function of its own; `loadImage` gives the files that the SVG file only names. DOC, XLS and PUB pictures, and pictures added to an existing PPT, take SVG files too.

Converted are all basic shapes and paths, lines with dashes, caps, joins and markers, gradients, patterns, transforms, clip paths (also the shapes of CSS: `circle()`, `ellipse()`, `inset()`, `polygon()`, `path()`), masks of one colour, opacity, `use`, `symbol` and nested documents, text with its spacing, anchors and outline, text along a path, vertical text whose letters lie on their side, pictures inside (PNG, JPEG, GIF, SVG), and style sheets with class, id, attribute, child and neighbour selectors, `:nth-child()` and `:not()`.

Letters along a path are single letters in the metafile, each turned to the path. Their places need the widths of the font, so such text is refused in fonts whose widths this library does not have: it has those of Arial, Arial Black, Calibri, Cambria, Comic Sans MS, Courier New, Georgia, Impact, Segoe UI, Tahoma, Times New Roman, Trebuchet MS and Verdana, and of Aptos and Aptos Narrow except in italics. Vertical text needs the height of the letters, which is known for these fonts but Aptos and for a few more.

Refused, with the reason in the error:

- filters, blend modes, masks of several colours or with gradients, and overlapping translucent parts in a translucent group;
- vertical text with upright letters (such as Chinese), turned letters or a line along it, or along a path, small capitals, a line above text, and a translucent or many-coloured outline of text;
- clip paths whose parts are clipped themselves, and CSS shapes in the `view-box`;
- `foreignObject`, video and references to other files;
- lengths that depend on the window (`vw`, `lh`), selectors other than those above, and colour functions other than `rgb()` and `hsl()`;
- damaged XML, sides above 100,000 pixels, more than 200,000 parts, and patterns that repeat more than 10,000 times.

In a test with 2,097 published logos, 2,053 were converted. Compared with Chrome, one of them differed in more than 2 % of its pixels.

## Charts, media and SmartArt

Decks with charts, linked media, SmartArt, or GIF, TIFF or SVG pictures first go through `preparePptDeck`. It is a module of its own, so that exports without them do not load the code for Excel workbooks and drawings. Without that step `buildPptFile` refuses such a deck.

```js
import { preparePptDeck } from '@christophervr/ole2/ppt-deck';

const inch = 914400;
const withContent = await buildPptFile(preparePptDeck({
  widthEmu: 10 * inch, heightEmu: 7.5 * inch, pictures: [],
  slides: [{ shapes: [
    {
      kind: 'chart', name: 'Sales', anchor: { x: inch, y: inch, w: 5 * inch, h: 3 * inch },
      chart: { type: 'column', categories: ['Q1', 'Q2'], series: [{ name: 'North', values: [3, 5] }] },
    },
    { kind: 'linkedMedia', media: 'movie', path: 'intro.mp4', anchor: { x: 7 * inch, y: inch, w: 2 * inch, h: 1.5 * inch } },
    {
      kind: 'smartArt', name: 'Steps', anchor: { x: inch, y: 4.5 * inch, w: 8 * inch, h: 2.5 * inch },
      layout: 'urn:microsoft.com/office/officeart/2005/8/layout/process1',
      nodes: [{ text: 'Plan' }, { text: 'Build' }, { text: 'Check' }],
    },
  ] }],
}));
```

- `chart` writes an Excel chart object with its workbook, which is how PowerPoint 16 saves its own charts to PPT. `chart` takes the same input as `slide.addChart`, or the bytes of an `.xls` workbook. With `metroBlob` newer versions show the OOXML chart in the copy, and others the Excel object.
- `linkedMedia` links to a movie or a sound of any format, as PowerPoint does. `media` keeps a WAV file in the presentation.
- `smartArt` takes a `layout` and `nodes`, and optionally `style` and `colors`, as `slide.addSmartArt` does. See [SmartArt](formats/powerpoint.md#smartart) for the names and for which layouts have a picture that is more than a list of the nodes. Or it takes the OOXML copy of another graphic as `metroBlob`.
- A deck without a `theme` gets one from PowerPoint, made from `schemeColors` and the fonts of the title and body styles. SmartArt is drawn with the same colours and fonts.
- All of them take a `pictureIndex`. Without it, charts, SmartArt and linked media get a drawn picture; embedded sound gets none.
- `preparePptDeck(deck, { fallbackPicture })` asks for the picture of SmartArt that is not drawn here as PowerPoint draws it, with the `reason`.

## Placement

`anchor` is the frame before rotation, and `rotationDeg` the clockwise angle as it is seen, also for flipped shapes. Groups keep their name, rotation and flips.

## Constraints

Writer constraints (picture formats, media, encryption scheme, modern-only content, multi-master verification) are listed under [Limitations](./limitations.md#ppt-export).
