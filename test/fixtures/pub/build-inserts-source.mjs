/**
 * Boxes whose text holds shapes, phonetic guides and horizontal text in vertical text,
 * table rows with the same, turned frames whose text runs around a shape, and columns that
 * a text with shapes or horizontal text in vertical text fills.
 * generate-pub-inserts.ps1 lets Publisher open them and writes down the sizes, the lines
 * and the heights that it shows; the tests build them again and work these out.
 *
 *     node build-inserts-source.mjs <path to the built library> <output folder>
 */
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const WORDS = 'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore et dolore magna aliqua enim ad minim veniam quis nostrud a the of'.split(' ');
const PLAIN = { spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } };
export const INSERTS = ['lines', 'fitted', 'rows', 'turned', 'columns'];
const KINDS = ['shape', 'side', 'guide', 'across'];

export function buildInserts(createPub, kind) {
	const publication = createPub({ width: 1900, height: 1900 });
	const [page] = publication.pages;
	let seed = 31 + INSERTS.indexOf(kind);
	const below = (most) => {
		seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
		return Math.floor((seed / 2 ** 32) * most);
	};
	const word = () => WORDS[below(WORDS.length)];
	const words = (length) => Array.from({ length }, word).join(' ');
	const styled = (text, fontSizePoints) => {
		text.format({ fontName: 'Arial', fontSizePoints });
		text.formatParagraphs(PLAIN);
	};
	const put = (text, what, at) => {
		if (what === 'guide') text.insertField(at, { kind: 'phonetic', guide: { text: word(), base: word(), raisePoints: below(14), fontName: 'Arial', fontSizePoints: 4 + below(6) } });
		else if (what === 'across') text.insertField(at, { kind: 'horizontalInVertical', text: word().slice(0, 3) });
		else {
			const shape = page.addShape('rectangle', { x: 0, y: 0, width: 8 + below(50), height: 8 + below(36) });
			shape.setLine({ visible: false });
			if (below(3) === 0) shape.wrapDistances = { left: below(8), top: below(8), right: below(8), bottom: below(8) };
			text.insertShape(at, shape);
			if (what === 'side') shape.setInlineAlignment(below(2) ? 'left' : 'right');
		}
	};
	const place = (i) => ({ x: 120 + (i % 4) * 450, y: 120 + Math.floor(i / 4) * 450 });
	for (let i = 0; i < 16; i++) {
		if (kind === 'rows') {
			const text = words(3 + below(9));
			const table = page.addTable({ ...place(i), width: 160 + below(80), height: 24, rows: 1, columns: 1, texts: [[text]] });
			table.name = `rows ${i + 1}`;
			const cell = table.table.cell(0, 0).text;
			styled(cell, 8 + below(8));
			put(cell, KINDS[i % 4], below(text.length));
			continue;
		}
		const text = words(kind === 'turned' ? 60 : (kind === 'columns' ? 12 : 6) + below(20));
		const shape = page.addTextBox({ ...place(i), width: 130 + below(110), height: kind === 'fitted' ? 70 + below(130) : 110 + below(90) }, text);
		shape.name = `${kind} ${i + 1}`;
		styled(shape.text, 7 + below(kind === 'turned' ? 4 : 9));
		shape.hyphenation = false;
		if (kind === 'turned') {
			if (i % 4 === 3) shape.verticalText = true;
			if (i % 5 === 4) shape.flipVertical = true;
			shape.rotationDegrees = [90, 30, 180, 270, 207][i % 5];
			const [width, height] = [30 + below(50), 30 + below(50)];
			const { x, y } = shape.frame;
			const other = page.addShape(['rectangle', 'ellipse', 'diamond'][i % 3], { x: x + shape.frame.width / 2 - below(width), y: y + shape.frame.height / 2 - below(height), width, height });
			other.setLine({ visible: false });
			other.wrap = i % 2 ? 'square' : 'tight';
			if (i % 4 === 1) other.rotationDegrees = 25;
			continue;
		}
		if (kind === 'columns') {
			shape.setFrame({ width: 210 + below(200), height: 90 + below(200) });
			shape.setColumns(2 + (i % 3), [0, 4, 9][below(3)]);
			if (i % 4 === 3) shape.verticalText = true;
			for (let at = text.length - below(20); at > 0; at -= 40 + below(60)) put(shape.text, ['shape', 'side', 'across'][below(3)], at);
			shape.textFit = 'bestFit';
			continue;
		}
		if (i % 8 === 5) shape.verticalText = true;
		if (i % 8 === 6) shape.setColumns(2, 4);
		for (let at = text.length - below(20); at > 0; at -= 40 + below(60)) put(shape.text, KINDS[(i + (at % 2 ? 0 : 4)) % 4], at);
		if (kind === 'fitted') shape.textFit = below(3) && i % 8 !== 6 ? 'bestFit' : 'shrink';
	}
	return publication;
}

const [, script, library, folder] = process.argv;
if (script && import.meta.url === pathToFileURL(script).href) {
	const { createPub } = await import(pathToFileURL(library).href);
	for (const kind of INSERTS) writeFileSync(join(folder, `${kind}.pub`), buildInserts(createPub, kind).serialize());
}
