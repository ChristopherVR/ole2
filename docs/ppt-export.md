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

BLIPs are `png`, `jpg`, `emf`, `wmf` and `dib`. Pictures given as `gif` or `tif` are stored as PNG, as PowerPoint's own 97-2003 save does. An animated GIF is kept inside the PNG, where PowerPoint finds it again. TIFF files can hold whole numbers of 1 to 32 bits or floating-point numbers, grey, palette, RGB, CMYK, YCbCr or Lab colours, in strips or tiles, with LZW, Deflate, PackBits, fax or JPEG compression.

### SVG files

Pictures given as `svg` are stored as enhanced metafiles (EMF): shapes, lines and text stay sharp at any size, and every version of Office draws them. `convertSvgToEmf(svg, { loadImage })` is the same conversion as a function of its own; `loadImage` gives the files that the SVG file only names. DOC, XLS and PUB pictures, and pictures added to an existing PPT, take SVG files too.

Converted are all basic shapes and paths, lines with dashes, caps, joins and markers, gradients, patterns, transforms, clip paths, masks of one colour, opacity, `use`, `symbol` and nested documents, text with its spacing, anchors and outline, pictures inside (PNG, JPEG, GIF, SVG), and style sheets with class, id, attribute and child selectors.

Refused, with the reason in the error:

- filters, blend modes, masks of several colours or with gradients, and overlapping translucent parts in a translucent group;
- text along a path, vertical text, small capitals, a line above text, and a translucent or many-coloured outline of text;
- clip paths that are CSS shapes, or whose parts are clipped themselves;
- `foreignObject`, video and references to other files;
- lengths that depend on the window (`vw`, `lh`), the selectors `+`, `~` and `:nth-child`, and colour functions other than `rgb()` and `hsl()`;
- damaged XML, sides above 100,000 pixels, more than 200,000 parts, and patterns that repeat more than 10,000 times.

In a test with 2,097 published logos, 2,053 were converted. Compared with Chrome, one of them differed in more than 2 % of its pixels.

## Constraints

Writer constraints (picture formats, media, encryption scheme, modern-only content, multi-master verification) are listed under [Limitations](./limitations.md#ppt-export).
