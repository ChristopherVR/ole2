/**
 * Gives the shapes and cells of old-looks-98.pub and old-looks-2000.pub values that Publisher 16
 * reads but does not write: all patterns, forms, colour marks and lines of Publisher 98 and 2000.
 * Run by generate-pub-old-looks.ps1: bun build-old-looks.ts <file> 98|2000
 */
import { readFileSync, writeFileSync } from 'node:fs';

import { buildCompoundFile, listCompoundFile } from '../../../src/ole2-tree-write.js';
import { handles, readItems } from '../../../src/pub/publisher98-shapes.js';

const [, , file, version] = process.argv;
const shift = version === '2000' ? 2 : 0;
const { nodes, options } = listCompoundFile(new Uint8Array(readFileSync(file!)));
const node = nodes.find((item) => item.path.join('/') === 'Contents')!;
node.data = new Uint8Array(node.data!);
const items = readItems(node.data);
const of = (type: number) => [...items.values()].filter((item) => item.type === type);
const pages = handles(of(0x15)[0]!).map((id) => items.get(id)!);
const shapes = handles(pages.reduce((most, page) => (handles(page).length > handles(most).length ? page : most))).map((id) => items.get(id)!);
const [LINE, RECTANGLE, SHAPE] = [4, 5, 6];

/** A plain number, a colour in RGB, a colour of the scheme, and that one lighter and darker. */
const COLORS = [0, 9, 0x20f0b000, 0x204020c0, 0xc0640001, 0xc0640004, 0xc0320002, 0xc0b20003, 0xa0000001, 0x81112233, 0xe0000000, 0x90000000];
const color = (n: number): number => COLORS[n % COLORS.length]!;
const WIDTHS = [0, 1, 2, 4, 129, 130, 133, 8];

const looks = shapes.filter((item) => item.type === RECTANGLE || item.type === SHAPE);
looks.forEach((item, i) => {
	const { view, data } = item;
	view.setUint32(0x20 + shift, color(i), true);
	view.setUint32(0x24 + shift, color(i * 5 + 2), true);
	// Patterns to 23, and gradients from 128 on.
	data[0x28 + shift] = i < 24 ? i : i < 64 ? 128 + i - 24 : [2, 2, 5, 140][i % 4]!;
	data[0x2a + shift] = WIDTHS[i % 8]!;
	view.setUint32(0x2b + shift, color(i * 7 + 1), true);
	view.setUint16(4, [0, 0, 900, 1800, 2700, 370][i % 6]!, true);
	if (item.type === RECTANGLE)
		[0x35, 0x3b, 0x41].forEach((at, side) => {
			// Every third box has a line of its own at each side.
			const own = i % 3 === 0;
			data[at] = own ? WIDTHS[(i + side + 1) % 8]! : WIDTHS[i % 8]!;
			view.setUint32(at + 1, color(own ? i + side : i * 7 + 1), true);
		});
});
shapes.filter((item) => item.type === SHAPE).forEach((item, i) => {
	const { view } = item;
	const [width, height] = [view.getInt32(14, true) - view.getInt32(6, true), view.getInt32(18, true) - view.getInt32(10, true)];
	view.setUint16(0x31, i % 36, true);
	view.setUint16(0x33, i % 16, true);
	view.setInt32(0x35, i < 36 ? Math.round(width / 3) : Math.round((width * (i % 7)) / 7), true);
	view.setInt32(0x39, i < 36 ? Math.round(height / 4) : Math.round((height * (i % 5)) / 5), true);
});
shapes.filter((item) => item.type === LINE).forEach((item, i) => {
	item.data[0x2a + shift] = WIDTHS[1 + (i % 7)]!;
	item.view.setUint32(0x2b + shift, color(i), true);
});
const cells = of(0x4e)[0]!;
const list = cells.data[3]!;
for (let i = 0; i < cells.view.getUint16(list, true); i++) {
	const at = list + 10 + i * 45;
	cells.view.setUint32(at + 2, color(i), true);
	cells.view.setUint32(at + 6, color(i * 5 + 2), true);
	cells.data[at + 10] = i < 24 ? i : 128 + ((i * 3) % 40);
}
writeFileSync(file!, buildCompoundFile(nodes, options));
