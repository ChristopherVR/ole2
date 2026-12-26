import { readFileSync, readdirSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, parseVsd, upgradeVsd } from '../src/index.js';
import { vsdChunkData } from '../src/vsd-cells.js';
import { dataView, readVsdChunks, replaceVsdChunkData } from '../src/vsd-chunks.js';
import { VsdEdit } from '../src/vsd-edit.js';
import { placeVsdInstances } from '../src/vsd-instance-places.js';
import { readVsdDrawing } from '../src/vsd-reader.js';

const RECORD = 0x28;
const NONE = 0xffffffff;
const folder = new URL('./fixtures/vsd/', import.meta.url);
const fixture = (name: string) => new Uint8Array(readFileSync(new URL(name, folder)));

/** Instances of a drawing, and whether each finds its shapes at the numbers of the master's shapes. */
function instances(bytes: Uint8Array) {
	return readVsdDrawing(bytes).pages.flatMap((page) => page.shapes.flatMap((shape) => {
		const { block, offset } = shape.headerRecord;
		const chunks = readVsdChunks(block.bytes);
		const at = chunks.findIndex((chunk) => chunk.start === offset);
		const next = chunks.findIndex((chunk, i) => i > at && chunk.level <= chunks[at]!.level);
		const record = chunks.slice(at, next < 0 ? undefined : next).find((chunk) => chunk.type === RECORD);
		if (!record) return [];
		const view = dataView(vsdChunkData(block.bytes, record));
		const places = Array.from({ length: (view.byteLength - 36) / 4 }, (_, i) => view.getUint32(36 + i * 4, true));
		const isRight = places.every((id, number) =>
			id === NONE || (page.shapes.find((other) => other.id === id)?.masterShapeId ?? 0) === number);
		return [{ id: shape.id, right: isRight && places.includes(shape.id) }];
	}));
}

describe('places of the shapes of a master in its instances', () => {
	it('are the numbers of the shapes in every drawing that Visio saved', () => {
		const names = readdirSync(folder).filter((name) => /^native-.*\.vsd$/.test(name));
		const all = names.flatMap((name) => instances(fixture(name)));
		expect(all.length).toBeGreaterThan(300);
		expect(all.filter(({ right }) => !right)).toEqual([]);
	});

	it('are right for connectors and instances that are added here', () => {
		const doc = createVsd();
		const page = doc.pages[0]!;
		const [a, b] = [2, 5].map((at) => page.addShape({ kind: 'rectangle', width: 1, height: 1, pinX: at, pinY: at }));
		page.addConnector(a!.id, b!.id);
		const own = doc.addMaster('Own', { pageId: page.id, shapeId: a!.id });
		const source = parseVsd(fixture('native-masters.vsd'));
		const copied = source.masters.map(({ id }) => doc.addMasterFrom(source, id));
		page.addMasterInstance(own.id, { x: 6, y: 1 }).duplicate();
		for (const { id } of copied) page.addMasterInstance(id, { x: 3, y: 9 }).duplicate();
		const all = instances(doc.getBytes());
		expect(all).toHaveLength(3 + 2 * copied.length);
		expect(copied.some(({ id }) => doc.master(id).shapes.length > 1)).toBe(true);
		expect(all.filter(({ right }) => !right)).toEqual([]);
	});

	it('are right in upgraded drawings', () => {
		let found = 0;
		for (const name of ['Visio5PlanWithDimensions', 'v5_Connection_Types', 'Visio6PlanWithDimensions', 'v6-non-utf16le']) {
			const all = instances(upgradeVsd(fixture(`../vsd-legacy/${name}.vsd`)).document.getBytes());
			found += all.length;
			expect(all.filter(({ right }) => !right), name).toEqual([]);
		}
		expect(found).toBeGreaterThan(0);
	});

	it('are put right by compact() in files of earlier versions', () => {
		const doc = createVsd();
		const page = doc.pages[0]!;
		const [a, b] = [2, 5].map((at) => page.addShape({ kind: 'rectangle', width: 1, height: 1, pinX: at, pinY: at }));
		const { id } = page.addConnector(a!.id, b!.id);
		// The connector was stored one place behind the number of the master's shape.
		const edit = new VsdEdit(doc.getBytes());
		const { block } = edit.drawing.pages[0]!.sheetRecord!;
		const record = readVsdChunks(block.bytes).find((chunk) => chunk.type === RECORD)!;
		const wrong = new Uint8Array(vsdChunkData(block.bytes, record)).fill(0xff, 36);
		dataView(wrong).setUint32(wrong.length - 4, id, true);
		edit.splice(block, replaceVsdChunkData(block.bytes, record, wrong));
		const old = edit.apply();
		expect(instances(old)).toEqual([{ id, right: false }]);
		const opened = parseVsd(old);
		opened.compact();
		expect(instances(opened.getBytes())).toEqual([{ id, right: true }]);
		expect(opened.pages[0]!.shapes.map(({ transform }) => transform)).toEqual(page.shapes.map(({ transform }) => transform));
	});

	it('are put right in a page where they are not, also a damaged one', () => {
		const page = readVsdDrawing(fixture('native-masters.vsd')).pages[0]!;
		const { bytes } = page.shapes[0]!.headerRecord.block;
		expect(placeVsdInstances(bytes)).toEqual(bytes);
		const wrong = new Uint8Array(bytes);
		for (const chunk of readVsdChunks(wrong)) {
			if (chunk.type === RECORD) wrong.fill(0xff, chunk.start + 36, chunk.start + chunk.length);
		}
		expect(placeVsdInstances(wrong)).toEqual(bytes);
		for (let at = 0; at < wrong.length; at += 7) {
			const damaged = new Uint8Array(wrong);
			damaged[at]! ^= 0xff;
			try {
				expect(placeVsdInstances(damaged).length).toBeLessThan(bytes.length + 100_000);
			} catch (error) {
				expect((error as Error).name).toBe('VsdError');
			}
		}
	});
});
