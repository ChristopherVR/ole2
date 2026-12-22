import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-parser-read.js';
import { buildPptFile } from '../src/legacy-ppt-writer.js';
import type { WDeck } from '../src/legacy-ppt-writer.js';
import { parsePpt } from '../src/index.js';

const emptyDeck: WDeck = {
	widthEmu: 9144000,
	heightEmu: 5143500,
	slides: [{ shapes: [] }],
	pictures: [],
};

describe('legacy binary PowerPoint writer package API', () => {
	it('writes a parseable CFB with the expected PowerPoint streams', async () => {
		const bytes = await buildPptFile(emptyDeck);
		const cfb = parseOle2(
			bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
		);
		expect(cfb.getStream('Current User')?.length).toBeGreaterThan(0);
		expect(cfb.getStream('PowerPoint Document')?.length).toBeGreaterThan(0);
	});

	it('supports password-encrypted output through the standalone API', async () => {
		const bytes = await buildPptFile(emptyDeck, { password: 'sample' });
		const cfb = parseOle2(
			bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
		);
		expect(cfb.getStream('Current User')?.length).toBeGreaterThan(0);
		expect(cfb.getStream('PowerPoint Document')?.length).toBeGreaterThan(0);
	});

	it('links every slide to its master and its notes page', async () => {
		const notes = (text: string) => [{ runs: [{ text, fontName: 'Georgia' }] }];
		const deck: WDeck = {
			...emptyDeck,
			masters: ['Arial', 'Georgia', 'Verdana'].map((fontName) => ({ styles: { title: [{ paragraph: {}, run: { fontName } }] } })),
			slides: [
				{ shapes: [], masterIndex: 1 },
				{ shapes: [], masterIndex: 0, notesParagraphs: notes('Second') },
				{ shapes: [], masterIndex: 2, notesParagraphs: notes('Third Ω') },
			],
		};
		for (const password of [undefined, 'sample']) {
			const document = parsePpt(await buildPptFile(deck, { password }), { password });
			expect(document.masters).toHaveLength(3);
			expect(document.slides.map((slide) => slide.masterId)).toEqual([0x80000001, 0x80000000, 0x80000002]);
			// Pages are found through the notes list, and name their slide in return.
			expect(document.slides.map((slide) => [slide.notesStatus, slide.notes?.texts.find((text) => text.role === 'body')?.text])).toEqual([
				['absent', undefined],
				['present', 'Second'],
				['present', 'Third Ω'],
			]);
			document.slides[1]!.notes!.texts[0]!.text = 'Changed text';
			expect(document.slides[1]!.notes!.shapes).toHaveLength(2);
		}
	}, 30_000);
});
