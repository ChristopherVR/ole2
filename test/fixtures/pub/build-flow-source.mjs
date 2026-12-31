/**
 * Text in columns, in linked frames, beside other shapes, turned by a quarter, and in
 * divided cells. generate-pub-flow.ps1 lets Publisher lay it out and writes the lines
 * down; the tests build it again and work the lines out. Every case has its own page.
 *
 *     node build-flow-source.mjs <path to the built library> <output file>
 */
import { writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const WORDS = 'sit do ut et ad a ex ea in eu id no per vel est non sed cum qui pro duo mea nec ius'.split(' ');
const PLAIN = { spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } };
const TEXT = { x: 50, y: 50, width: 260, height: 190 };

export function buildFlow(createPub) {
	const publication = createPub({ width: 612, height: 792 });
	let page = publication.pages[0];
	let count = 0, seed = 7;
	const words = (length, every = 0) =>
		Array.from({ length }, (_, i) => {
			seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
			return WORDS[Math.floor((seed / 2 ** 32) * WORDS.length)] + (every && i % every === every - 1 ? '\r' : ' ');
		}).join('').trim();
	const styled = (text, fontSizePoints, paragraphs) => {
		text.format({ fontName: 'Arial', fontSizePoints });
		text.formatParagraphs({ ...PLAIN, ...paragraphs });
	};
	const next = () => {
		if (count++) page = publication.addPage();
		return page;
	};
	const box = (name, length, change, { size = 10, frame = TEXT, every, paragraphs } = {}) => {
		const shape = next().addTextBox(frame, words(length, every));
		shape.name = name;
		styled(shape.text, size, paragraphs);
		shape.hyphenation = false;
		change(shape);
		return shape;
	};
	const beside = (preset, frame, change = {}, line) => {
		const shape = page.addShape(preset, frame);
		shape.setLine(line ? { widthPoints: line } : { visible: false });
		return Object.assign(shape, change);
	};

	box('columns', 110, (shape) => shape.setColumns(3, 6), { frame: { ...TEXT, height: 130 }, every: 17, paragraphs: { spaceBeforePoints: 5, spaceAfterPoints: 3 } });
	box('two columns', 100, (shape) => shape.setColumns(2, 14), { size: 9, paragraphs: { lineSpacing: { lines: 1.5 } } });
	box('linked', 100, (shape) => {
		const [second, third] = [page.addTextBox({ x: 350, y: 50, width: 120, height: 60 }), page.addTextBox({ x: 50, y: 300, width: 90, height: 300 })];
		shape.linkTo(second);
		second.linkTo(third);
	}, { frame: { ...TEXT, width: 150, height: 70 }, every: 23 });
	box('vertical', 80, (shape) => (shape.verticalText = true));
	box('square', 120, () => beside('ellipse', { x: 120, y: 80, width: 70, height: 60 }, { wrapDistances: { left: 12, top: 4, right: 3, bottom: 9 } }, 4));
	box('left', 90, () => beside('rectangle', { x: 180, y: 90, width: 60, height: 50 }, { wrap: 'square', wrapSide: 'left' }));
	box('largest', 90, () => beside('rectangle', { x: 80, y: 90, width: 60, height: 50 }, { wrap: 'square', wrapSide: 'largest' }));
	box('top and bottom', 90, () => beside('diamond', { x: 120, y: 90, width: 60, height: 50 }, { wrap: 'topAndBottom' }));
	box('tight', 120, () => beside('ellipse', { x: 120, y: 80, width: 90, height: 100 }, { wrap: 'tight' }, 7));
	box('triangle', 120, () => beside('triangle', { x: 120, y: 80, width: 90, height: 100 }, { wrap: 'tight' }, 5));
	box('turned', 120, () => beside('rectangle', { x: 120, y: 80, width: 90, height: 40 }, { wrap: 'tight', rotationDegrees: 30 }));
	box('outline', 120, () => {
		const shape = page.addFreeform([{ type: 'move', x: 120, y: 80 }, { type: 'line', x: 210, y: 80 }, { type: 'line', x: 165, y: 170 }, { type: 'line', x: 150, y: 110 }, { type: 'close' }]);
		shape.setLine({ visible: false });
		shape.wrap = 'tight';
	});
	box('group', 120, () => page.group([beside('rectangle', { x: 90, y: 80, width: 30, height: 30 }), beside('ellipse', { x: 200, y: 140, width: 40, height: 40 })]));
	box('in a group', 120, (shape) => page.group([shape, beside('rectangle', { x: 140, y: 90, width: 60, height: 60 })]));
	box('behind', 120, (shape) => {
		beside('rectangle', { x: 140, y: 90, width: 60, height: 60 });
		shape.zOrder = 1;
	});
	box('columns and shape', 90, (shape) => {
		shape.setColumns(2, 6);
		beside('rectangle', { x: 140, y: 90, width: 70, height: 50 });
	});
	box('vertical and shape', 80, (shape) => {
		shape.verticalText = true;
		beside('ellipse', { x: 140, y: 90, width: 70, height: 50 }, { wrap: 'square', wrapDistances: { left: 12, top: 4, right: 3, bottom: 9 } }, 2);
	});
	// The line of a shape reaches further at its corners.
	box('pointed line', 120, () => beside('triangle', { x: 100, y: 90, width: 105, height: 70 }, { wrap: 'square' }, 12));
	box('sharp line', 120, () => beside('rightTriangle', { x: 80, y: 100, width: 120, height: 25 }, { wrap: 'square' }, 8));
	box('curves', 117, () => {
		const shape = page.addFreeform([{ type: 'move', x: 120, y: 90 }, { type: 'curve', x1: 200, y1: 80, x2: 220, y2: 150, x: 170, y: 180 }, { type: 'curve', x1: 190, y1: 120, x2: 130, y2: 150, x: 120, y: 90 }, { type: 'close' }]);
		shape.setLine({ widthPoints: 7 });
		shape.wrap = 'tight';
	});
	box('through a round shape', 95, () => beside('ellipse', { x: 120, y: 80, width: 80, height: 100 }, { wrap: 'through', wrapSide: 'largest' }));
	box('through a pointed shape', 120, () => beside('diamond', { x: 120, y: 80, width: 80, height: 100 }, { wrap: 'through', wrapSide: 'largest' }));
	for (const [name, preset, line, length] of [['star', 'star5', 0, 110], ['heart', 'heart', 3, 110], ['arrow', 'bentUpArrow', 2, 105], ['round corners', 'roundedRectangle', 4, 110], ['callout', 'accentCallout2', 0, 115], ['bracket', 'leftBracket', 5, 120]])
		box(name, length, () => beside(preset, { x: 125, y: 85, width: 95, height: 85 }, { wrap: 'tight' }, line));
	for (const [name, diagonal, first, second, height] of [['down', 'down', 14, 20, 120], ['up', 'up', 14, 16, 120], ['higher', 'up', 20, 34, 80]]) {
		const shape = next().addTable({ x: 50, y: 50, width: 200, height, rows: 1, columns: 1, texts: [[words(first)]] });
		shape.name = name;
		const cell = shape.table.cell(0, 0);
		cell.diagonal = diagonal;
		cell.secondText.text = words(second);
		for (const text of [cell.text, cell.secondText]) styled(text, 10);
	}
	return publication;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
	const [, , library, output] = process.argv;
	const { createPub } = await import(pathToFileURL(library).href);
	writeFileSync(output, buildFlow(createPub).serialize());
}
