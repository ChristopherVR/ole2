/**
 * Builds the publication that generate-pub-kinds.ps1 opens in Publisher.
 * Border art is drawn here, because the art that comes with Publisher is not ours to share.
 *
 *     node build-kinds-source.mjs <path to the built library> <output file>
 */
import { writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const [library, output] = process.argv.slice(2);
const { createPub } = await import(pathToFileURL(library).href);

const record = (code, ...words) => [3 + words.length, 0, code, ...words];
/** A blue frame: brush, window, and two rectangles. */
const body = [
	...record(0x20b, 0, 0), ...record(0x20c, 100, 100),
	...record(0x2fc, 0, 0x4080, 0x00c0, 0), ...record(0x12d, 0), ...record(0x41b, 100, 100, 0, 0),
	...record(0x2fc, 0, 0xffff, 0x00ff, 0), ...record(0x12d, 1), ...record(0x41b, 75, 75, 25, 25),
	...record(0),
];
const words = [1, 9, 0x300, body.length + 9, 0, 2, 7, 0, 0, ...body];
const art = new Uint8Array(new Uint16Array(words).buffer);

const publication = createPub({ width: 500, height: 600 });
const [page] = publication.pages;
const at = (x, y, width = 80, height = 50) => ({ x, y, width, height });
page.addWordArt({ ...at(20, 20, 160, 40), text: 'Harvest', fontName: 'Georgia', bold: true });
page.addWordArt({ ...at(20, 80, 160, 50), text: 'market', style: 'wave1' }).setFill({ color: { rgb: 'C04000' } });
page.addFreeform([{ type: 'move', x: 220, y: 20 }, { type: 'line', x: 300, y: 20 }, { type: 'line', x: 300, y: 60 }, { type: 'line', x: 260, y: 70 }, { type: 'close' }]);
const rounded = page.addShape('roundedRectangle', at(320, 20));
rounded.setAdjustments([8640]);
rounded.setShadow({ color: { rgb: '808080' }, offsetX: 5, offsetY: 7 });
publication.addBorderArt('Blue frames', art);
page.addShape('rectangle', at(320, 90, 120, 80)).setBorderArt({ name: 'Blue frames', widthPoints: 16 });
page.addShape('rectangle', at(20, 150)).setFill({ gradient: { shape: 'linear', angle: 90, stops: [{ position: 0, color: { rgb: 'FF0000' } }, { position: 1, color: { rgb: '0000FF' } }] } });
page.addShape('rectangle', at(120, 150)).setFill({ pattern: 'horizontalBrick', color: { rgb: '804000' }, backColor: { rgb: 'FFFFFF' } });
page.addFormControl('checkBox', at(20, 230, 120, 30), { name: 'news', selected: true });
page.addFormControl('listBox', at(160, 230, 120, 50), { items: [{ text: 'One' }, { text: 'Two', value: '2', selected: true }] });
page.addFormControl('button', at(300, 230, 90, 30), { caption: 'Clear', action: 'reset' });
page.addFormControl('textBox', at(20, 290, 120, 30), { text: 'hello', maximumLength: 20 });
page.addFormControl('textArea', at(160, 290, 120, 50), { required: true });
page.addFormControl('optionButton', at(300, 290, 120, 30), { name: 'size', value: 'L' });
writeFileSync(output, publication.serialize());
