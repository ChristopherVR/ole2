/**
 * Text that fits its frame, and tables whose rows grow. generate-pub-more.ps1 lets
 * Publisher open it for fitted.pub and writes down the sizes that Publisher shows;
 * the tests build it again and work the sizes out.
 *
 *     node build-fit-source.mjs <path to the built library> <output file>
 */
import { writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const WORDS = 'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore et dolore magna aliqua ut enim ad minim veniam quis nostrud'.split(' ');
const PLAIN = { spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } };

export function buildFit(createPub) {
	const publication = createPub({ width: 620, height: 800 });
	const [page] = publication.pages;
	let count = 0;
	const box = (name, text, fontSizePoints, height, textFit, change) => {
		const shape = page.addTextBox({ x: 10 + (count % 6) * 100, y: 10 + Math.floor(count / 6) * 90, width: 90, height }, text);
		count++;
		shape.name = name;
		shape.text.format({ fontName: 'Arial', fontSizePoints });
		shape.text.formatParagraphs(PLAIN);
		shape.hyphenation = false;
		change?.(shape);
		shape.textFit = textFit;
	};
	const words = (length) => WORDS.slice(0, length).join(' ');
	for (const length of [3, 8, 14, 26]) for (const [textFit, size] of [['bestFit', 10], ['bestFit', 24], ['shrink', 24], ['none', 12]]) box(`${textFit}-${size}-${length}`, words(length), size, 60, textFit);
	box('one-line', 'lorem', 40, 20, 'none');
	box('least', words(26), 40, 30, 'shrink');
	box('spaced', 'a\rb\rc', 24, 70, 'shrink', ({ text }) => text.formatParagraphs({ spaceBeforePoints: 3, spaceAfterPoints: 5, lineSpacing: { lines: 1.5 } }));
	box('tight', 'a\rb\rc', 24, 60, 'bestFit', ({ text }) => text.formatParagraphs({ lineSpacing: { lines: 0.8 } }));
	box('exact', 'a\rb\rc', 24, 50, 'none', ({ text }) => text.formatParagraphs({ lineSpacing: { points: 15 } }));
	box('mixed', 'a\rb\rc\rd', 16, 60, 'shrink', ({ text }) => text.format({ fontSizePoints: 24 }, { start: 2, end: 4 }));
	box('indents', words(8), 12, 60, 'none', ({ text }) => text.formatParagraphs({ leftIndentPoints: 12, firstLineIndentPoints: -12, rightIndentPoints: 6 }));
	const table = (name, y, texts, change) => {
		const shape = page.addTable({ x: 10, y, width: 300, height: 40, rows: 2, columns: 3, texts });
		shape.name = name;
		for (const { text } of shape.table.cells) {
			text.format({ fontName: 'Arial', fontSizePoints: 12 });
			text.formatParagraphs(PLAIN);
		}
		shape.hyphenation = false;
		change?.(shape.table);
	};
	table('rows', 480, [[words(8), 'a', 'b'], ['c', words(14), 'd']]);
	table('merged', 620, [[words(26), 'a', 'b'], ['c', words(8), 'd']], (cells) => {
		cells.mergeCells({ row: 0, column: 0, rowSpan: 2, columnSpan: 1 });
		cells.setRowHeight(0, 30);
	});
	return publication;
}

const [, script, library, output] = process.argv;
if (script && import.meta.url === pathToFileURL(script).href) {
	const { createPub } = await import(pathToFileURL(library).href);
	writeFileSync(output, buildFit(createPub).serialize());
}
