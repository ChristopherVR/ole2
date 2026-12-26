import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-parser-read.js';
import { buildPptFile } from '../src/legacy-ppt-writer.js';
import type { WDeck } from '../src/legacy-ppt-writer.js';
import { preparePptDeck } from '../src/ppt-deck.js';
import { convertSvgToEmf, parsePpt } from '../src/index.js';

const emptyDeck: WDeck = {
	widthEmu: 9144000,
	heightEmu: 5143500,
	slides: [{ shapes: [] }],
	pictures: [],
};

const prepared = async (deck: WDeck): Promise<Uint8Array> => buildPptFile(preparePptDeck(deck));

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

	it('stores GIF and TIFF pictures as PNG, and refuses damaged ones', async () => {
		const samples = JSON.parse(readFileSync(new URL('./fixtures/pictures/pictures.json', import.meta.url), 'utf8')) as Record<string, { width: number; file: string }>;
		const picture = (name: string, extension: 'gif' | 'tif') => ({ extension, bytes: new Uint8Array(Buffer.from(samples[name]!.file, 'base64')) });
		const deck: WDeck = {
			...emptyDeck,
			pictures: [picture('gif-animated', 'gif'), picture('tiff-group4-strips', 'tif')],
			slides: [{ shapes: [0, 1].map((pictureIndex) => ({ kind: 'picture', pictureIndex, anchor: { x: 0, y: pictureIndex * 2e6, w: 3e6, h: 2e6 } })) }],
		};
		const saved = parsePpt(await prepared(deck));
		expect(saved.pictures.map(({ image }) => [image?.format, image?.widthPx])).toEqual([['png', 43], ['png', 900]]);
		await expect(buildPptFile(deck)).rejects.toThrow('preparePptDeck converts GIF pictures');
		deck.pictures[0]!.bytes = deck.pictures[0]!.bytes.slice(0, 200);
		await expect(prepared(deck)).rejects.toThrow('unsupported-picture');
	});

	it('stores an SVG picture as EMF, and says why one cannot be', async () => {
		const svg = (body: string) => new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48">${body}</svg>`);
		const deck: WDeck = { ...emptyDeck, pictures: [{ extension: 'svg', bytes: svg('<circle cx="20" cy="20" r="15" fill="red"/>') }], slides: [{ shapes: [{ kind: 'picture', pictureIndex: 0, anchor: { x: 0, y: 0, w: 3e6, h: 2e6 } }] }] };
		const [stored] = parsePpt(await prepared(deck)).pictures;
		expect(stored!.image?.format).toBe('emf');
		expect(stored!.image!.data).toEqual(convertSvgToEmf(deck.pictures[0]!.bytes));
		deck.pictures[0]!.bytes = svg('<g filter="url(#f)"><circle r="15"/></g>');
		await expect(prepared(deck)).rejects.toThrow('unsupported-picture: the SVG file has a filter');
		deck.pictures[0]!.bytes = Uint8Array.of(1, 2, 3);
		await expect(prepared(deck)).rejects.toThrow('unsupported-picture: the SVG file is damaged');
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
