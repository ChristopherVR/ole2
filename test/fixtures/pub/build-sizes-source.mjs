/**
 * Boxes whose text changes its size: lines that end at line breaks, lines that wrap, and
 * text in columns. generate-pub-sizes.ps1 lets Publisher open them and writes down the
 * sizes that it shows; the tests build them again and work the sizes out.
 *
 *     node build-sizes-source.mjs <path to the built library> <output folder>
 */
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const WORDS = 'lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore et dolore magna aliqua enim ad minim veniam quis nostrud a the of'.split(' ');
const PLAIN = { spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } };
export const KINDS = ['breaks', 'wrapped', 'columns'];
const COUNT = 16;

export function buildSizes(createPub, kind) {
	const publication = createPub({ width: 1700, height: 1700 });
	const [page] = publication.pages;
	let seed = 11 + KINDS.indexOf(kind);
	const below = (most) => {
		seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
		return Math.floor((seed / 2 ** 32) * most);
	};
	const words = (length, every) => Array.from({ length }, () => WORDS[below(WORDS.length)] + (below(every) ? ' ' : '\r')).join('').trim();
	for (let i = 0; i < COUNT; i++) {
		const text = kind === 'breaks' ? Array.from({ length: 1 + below(14) }, () => 'abcde'.slice(0, 1 + below(3))).join('\r') : words(3 + below(kind === 'columns' ? 50 : 30), 9);
		const frame = { x: 10 + (i % 4) * 420, y: 10 + Math.floor(i / 4) * 420, width: (kind === 'columns' ? 220 : 90) + below(180), height: 40 + below(kind === 'breaks' ? 360 : 240) };
		const shape = page.addTextBox(frame, text);
		shape.name = `${kind} ${i + 1}`;
		shape.text.format({ fontName: 'Arial', fontSizePoints: [8, 10, 12, 16, 24, 36][below(6)] });
		shape.text.formatParagraphs(PLAIN);
		if (kind === 'columns') shape.setColumns(2 + below(2), [0, 4, 9][below(3)]);
		shape.hyphenation = false;
		shape.textFit = below(2) ? 'shrink' : 'bestFit';
	}
	return publication;
}

const [, script, library, folder] = process.argv;
if (script && import.meta.url === pathToFileURL(script).href) {
	const { createPub } = await import(pathToFileURL(library).href);
	for (const kind of KINDS) writeFileSync(join(folder, `${kind}.pub`), buildSizes(createPub, kind).serialize());
}
