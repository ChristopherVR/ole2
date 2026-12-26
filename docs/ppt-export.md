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

BLIPs are `png`, `jpg`, `emf`, `wmf` and `dib`. Pictures given as `gif` or `tif` are stored as PNG, as PowerPoint's own 97-2003 save does. An animated GIF is kept inside the PNG, where PowerPoint finds it again. Convert other sources, such as SVG, first.

## Charts, media and SmartArt

```js
const inch = 914400;
const withContent = await buildPptFile({
  widthEmu: 10 * inch, heightEmu: 7.5 * inch, pictures: [],
  slides: [{ shapes: [
    {
      kind: 'chart', name: 'Sales', anchor: { x: inch, y: inch, w: 5 * inch, h: 3 * inch },
      chart: { type: 'column', categories: ['Q1', 'Q2'], series: [{ name: 'North', values: [3, 5] }] },
    },
    { kind: 'linkedMedia', media: 'movie', path: 'intro.mp4', anchor: { x: 7 * inch, y: inch, w: 2 * inch, h: 1.5 * inch } },
  ] }],
});
```

- `chart` writes an Excel chart object with its workbook, which is how PowerPoint 16 saves its own charts to PPT. `chart` takes the same input as `slide.addChart`, or the bytes of an `.xls` workbook. With `metroBlob` newer versions show the OOXML chart in the copy, and others the Excel object.
- `linkedMedia` links to a movie or a sound of any format, as PowerPoint does. `media` keeps a WAV file in the presentation.
- `smartArt` takes the OOXML copy as `metroBlob` and draws its picture from the drawing part of the copy.
- All of them take a `pictureIndex`. Without it, charts, SmartArt and linked media get a drawn picture; embedded sound gets none.

## Placement

`anchor` is the frame before rotation, and `rotationDeg` the clockwise angle as it is seen, also for flipped shapes. Groups keep their name, rotation and flips.

## Constraints

Writer constraints (picture formats, media, encryption scheme, modern-only content, multi-master verification) are listed under [Limitations](./limitations.md#ppt-export).
