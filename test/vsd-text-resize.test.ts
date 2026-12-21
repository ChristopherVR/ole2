import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { resizeCompoundFileStream } from '../src/ole2-stream-resize.js';
import { compressVsdBlock, decodeVsdBlock } from '../src/vsd-compression.js';
import { dataView, readVsdChunks, vsdDescendants } from '../src/vsd-chunks.js';
import { VsdDocument } from '../src/vsd-document.js';
import { isVsdPointerTable, rebuildVsdStream } from '../src/vsd-rebuild.js';
import { readVsdDrawing, type VsdDrawingData } from '../src/vsd-reader.js';
import { makeVsdFixture } from './fixtures/vsd/generated.js';

const load = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}.vsd`, import.meta.url)));
const rich = (): Uint8Array => load('native-rich');
const FIXTURES = ['native-rich', 'native-hierarchy', 'native-visio16-v11', 'native-literal-transform'];

const shapeOf = (doc: VsdDocument, page: number, id: number) =>
	doc.pages.find((p) => p.id === page)!.shapes.find((s) => s.id === id)!;

/** Character counts of the runs stored for a shape, per run list type. */
function runCounts(input: Uint8Array, page: number, id: number, listType: number): number[] {
	const shape = readVsdDrawing(input)
		.pages.find((p) => p.id === page)!
		.shapes.find((s) => s.id === id)!;
	const { block, offset } = shape.headerRecord!;
	const chunks = readVsdChunks(block.bytes);
	const owned = vsdDescendants(chunks, chunks.findIndex((c) => c.start === offset));
	const list = owned.findIndex((c) => c.type === listType);
	return vsdDescendants(owned, list).map((c) => dataView(block.bytes).getUint32(c.start, true));
}

/** Decoded content of every block except the pointer fields that a move must rewrite. */
function comparable(drawing: VsdDrawingData): { type: number; format: number; bytes: Uint8Array }[] {
	return drawing.blocks.map((block) => {
		const bytes = block.bytes.slice();
		if (isVsdPointerTable(block)) {
			for (const child of drawing.blocks) {
				if (child.parent === block) bytes.fill(0, child.pointerOffset + 8, child.pointerOffset + 16);
			}
			for (let i = 0; i + 18 <= bytes.length; i++) {
				// Zero-length blocks keep a position that also moves.
				if (dataView(bytes).getUint32(i, true) === 0x0a) bytes.fill(0, i + 8, i + 12);
			}
		}
		return { type: block.type, format: block.format, bytes };
	});
}

describe('variable-size VSD block writer', () => {
	it.each(FIXTURES)('rebuilds %s byte for byte when nothing changes', (name) => {
		const drawing = readVsdDrawing(load(name));
		expect(rebuildVsdStream(drawing, new Map())).toEqual(drawing.stream);
	});

	it.each(FIXTURES)('moves the blocks of %s and keeps every decoded byte', (name) => {
		const input = load(name);
		const before = readVsdDrawing(input);
		const first = before.blocks.reduce((a, b) => (a.offset < b.offset ? a : b));
		const grown = new Uint8Array(first.bytes.length + 40);
		grown.set(first.bytes);
		for (let i = 0; i < 40; i++) grown[first.bytes.length + i] = (i * 89 + 7) & 255;
		const stream = rebuildVsdStream(before, new Map([[first, grown]]));
		const result = resizeCompoundFileStream(input, ['VisioDocument'], stream);
		if (!result.ok) throw new Error(result.reason);
		const after = readVsdDrawing(result.bytes);
		const expected = comparable(before);
		expected[before.blocks.indexOf(first)]!.bytes = grown;
		expect(comparable(after)).toEqual(expected);
		expect(dataView(after.stream).getUint32(28, true)).toBe(after.stream.length);
	});

	it('keeps the four-byte size slot behind uncompressed pointer tables', () => {
		const doc = new VsdDocument(rich());
		shapeOf(doc, 0, 1).text = 'Moves every later block\n'.repeat(40);
		const { blocks, stream } = readVsdDrawing(doc.serialize());
		const tables = blocks.filter((b) => isVsdPointerTable(b) && !(b.format & 2));
		expect(tables.length).toBeGreaterThan(4);
		for (const table of tables) {
			const end = table.offset + table.length;
			expect([...stream.subarray(end, end + 4)]).toEqual([0, 0, 0, 0]);
			expect(blocks.some((b) => b.offset < end + 4 && b.offset >= end)).toBe(false);
		}
	});

	it('refuses to move blocks when a table has no size slot', () => {
		const doc = new VsdDocument(makeVsdFixture({ compressed: false }));
		const before = doc.serialize();
		expect(() => {
			shapeOf(doc, 0, 7).text = 'Longer text\n';
		}).toThrow('pointer-table-size-slot');
		expect(doc.serialize()).toEqual(before);
		expect(doc.dirty).toBe(false);
	});

	it.each([0, 1, 2, 3, 17, 18, 19, 4095, 4096, 4097, 9000])('compresses %s bytes losslessly', (n) => {
		const repeating = Uint8Array.from({ length: n }, (_, i) => (i % 97) * (i % 5 ? 1 : 0));
		expect(decodeVsdBlock(compressVsdBlock(repeating))).toEqual(repeating);
		let seed = 1;
		const noise = Uint8Array.from({ length: n }, () => (seed = (seed * 48271) % 0x7fffffff) & 255);
		expect(decodeVsdBlock(compressVsdBlock(noise))).toEqual(noise);
	});
});

describe('VSD text edits of any length', () => {
	it.each([
		['grows one run', 'Plain bold and red\nSecond right\nThird\n', [6, 4, 5, 3, 20], [19, 13, 6]],
		['drops runs that lose all text', 'Plain right\nThird\n', [6, 12], [12, 6]],
		['keeps the last run on the terminator', 'X\n', [1, 1], [2]],
		['keeps the terminator of an emptied text', '\n', [1], [1]],
		['extends the last run', 'Plain bold red\nSecond right\nThird\nMore\n', [6, 4, 1, 3, 25], [15, 13, 11]],
	])('%s', (_, text, characters, paragraphs) => {
		const doc = new VsdDocument(rich());
		const shape = shapeOf(doc, 0, 1);
		expect(runCounts(rich(), 0, 1, 0x69)).toEqual([6, 4, 1, 3, 20]);
		expect(runCounts(rich(), 0, 1, 0x6a)).toEqual([15, 13, 6]);
		shape.text = text;
		const output = doc.serialize();
		expect(shape.text).toBe(text);
		expect(runCounts(output, 0, 1, 0x69)).toEqual(characters);
		expect(runCounts(output, 0, 1, 0x6a)).toEqual(paragraphs);
		expect(doc.revision).toBe(1);
	});

	it('changes only the edited shape across a chain of edits', () => {
		const input = rich();
		const original = new VsdDocument(input);
		const doc = new VsdDocument(input);
		const long = 'Boxed \u6771\u4eac \ud83d\ude00 '.repeat(80) + '\n';
		shapeOf(doc, 0, 2).text = long;
		shapeOf(doc, 4, 3).text = 'First\nSecond\n';
		shapeOf(doc, 0, 12).text = 'Child\tone, longer\n';
		const next = new VsdDocument(doc.serialize());
		for (const [index, page] of next.pages.entries()) {
			for (const [i, shape] of page.shapes.entries()) {
				const old = original.pages[index]!.shapes[i]!;
				const key = `${page.id}/${shape.id}`;
				const expected: Record<string, string> = {
					'0/2': long,
					'4/3': 'First\nSecond\n',
					'0/12': 'Child\tone, longer\n',
				};
				expect(shape.text).toBe(expected[key] ?? old.text);
				expect(shape.transform).toEqual(old.transform);
				expect(shape.geometrySections).toEqual(old.geometrySections);
			}
		}
		for (const name of ['\u0005SummaryInformation', '\u0005DocumentSummaryInformation']) {
			expect(readCompoundFileStream(doc.serialize(), [name])).toEqual(
				readCompoundFileStream(input, [name]),
			);
		}
		expect(input).toEqual(rich());
	});

	it('edits the text around a field and refuses to add or remove one', () => {
		const doc = new VsdDocument(rich());
		const shape = shapeOf(doc, 0, 11);
		expect(shape.text).toBe('Width: \ufffc\n');
		shape.text = 'The width is \ufffc today\n';
		const saved = doc.serialize();
		for (const text of ['No field\n', '\ufffc and \ufffc\n']) {
			expect(() => {
				shape.text = text;
			}).toThrow('text-field-count');
		}
		expect(doc.serialize()).toEqual(saved);
		expect(shape.text).toBe('The width is \ufffc today\n');
	});

	it.each([
		['no terminator', 'missing-text-terminator'],
		['carriage\r\n', 'invalid-text-character'],
		['nul\0\n', 'invalid-text-character'],
		['lone \ud800\n', 'invalid-text-character'],
	])('refuses %j without changing the document', (text, reason) => {
		const doc = new VsdDocument(rich());
		expect(() => {
			shapeOf(doc, 0, 1).text = text;
		}).toThrow(reason);
		expect(doc.serialize()).toEqual(rich());
		expect(doc.revision).toBe(0);
	});
});

describe('VSD masters and guides', () => {
	it('reads a drawing that contains a guide', () => {
		const page = new VsdDocument(rich()).pages[0]!;
		expect(page.shapes.find((s) => s.id === 15)?.kind).toBe('guide');
		expect(page.topLevelShapeIds).toEqual([15, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 14]);
	});

	it('decodes master shapes under the ids that instances refer to', () => {
		const { masters, pages } = readVsdDrawing(rich());
		expect(masters.map((m) => [m.id, m.issue, m.shapes.map((s) => [s.id, s.text])])).toEqual([
			[2, undefined, [[5, 'Master text\n']]],
			[5, undefined, [[5, undefined]]],
		]);
		expect(pages[1]!.shapes[0]).toMatchObject({ masterPageId: 2, masterShapeId: 5 });
	});
});
