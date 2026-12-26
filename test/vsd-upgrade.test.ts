import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVbaModule, createVsd, parseVsd, UnsupportedOle2EditError, upgradeVsd, writeVbaProject, type VsdDocument } from '../src/index.js';
import { vsdChunkData } from '../src/vsd-cells.js';
import { readVsdChunks } from '../src/vsd-chunks.js';
import { firstVsdString } from '../src/vsd-format.js';
import { readVsdDrawing, type VsdBlock } from '../src/vsd-reader.js';
import { editLegacyBlocks } from './helpers/vsd-legacy.js';

const file = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd-legacy/${name}.vsd`, import.meta.url)));
const NAMES = ['Visio5PlanWithDimensions', 'v5_Connection_Types', 'Visio6PlanWithDimensions', 'v6-non-utf16le'];
/** Lists of named rows, which do not repeat the ids of their rows. */
const NAMED_LISTS = new Set([0x67, 0x6d, 0x6e, 0x70]);

const pageOf = (doc: VsdDocument) =>
	doc.pages.map((page) => ({
		size: [page.width, page.height, page.name],
		layers: page.layers,
		connections: page.connections.map(({ connectorId, end, shapeId }) => [connectorId, end, shapeId]),
		shapes: page.shapes.map((shape) => ({
			id: shape.id,
			name: shape.name,
			kind: shape.kind,
			text: shape.text,
			children: shape.childShapeIds,
			master: [shape.masterPageId, shape.masterShapeId],
			transform: shape.transform,
			geometry: shape.kind === 'guide' ? undefined : shape.geometrySections,
			line: shape.line,
			fill: shape.fill,
			layers: shape.layerIndexes,
			users: shape.userRows,
			properties: shape.properties,
			actions: shape.actions,
			width: shape.cell('Width').formula,
		})),
	}));

const streams = (bytes: Uint8Array): VsdBlock[] =>
	readVsdDrawing(bytes, true).blocks.filter(({ format }) => [8, 12, 13].includes(format >>> 4));

describe('upgrading VSD versions 5 and 6', () => {
	it.each(NAMES)('keeps what the reader shows of %s', (name) => {
		const bytes = file(name);
		const before = new Uint8Array(bytes);
		const old = parseVsd(bytes);
		const { document } = upgradeVsd(bytes);
		expect([document.version, document.dirty, document.revision]).toEqual([11, false, 0]);
		expect(Buffer.compare(bytes, before)).toBe(0);
		expect(pageOf(document)).toEqual(pageOf(old));
		expect(document.styles).toEqual(old.styles);
		expect(document.masters).toEqual(old.masters);
		const fonts = document.fonts.map(({ name: font }) => font);
		for (const font of old.fonts) expect(fonts).toContain(font.name);
		for (const { id } of old.masters) {
			expect(document.master(id).shapes.map(({ text }) => text)).toEqual(old.master(id).shapes.map(({ text }) => text));
		}
	}, 30_000);

	/** Local and universal name of each layer of the pages. */
	const layerNames = (bytes: Uint8Array) =>
		streams(bytes)
			.filter(({ type }) => type === 0x15)
			.flatMap(({ bytes: page }) =>
				readVsdChunks(page)
					.filter(({ type }) => type === 0xa8)
					.map((chunk) => [0, 10].map((cell) => firstVsdString(0xa8, vsdChunkData(page, chunk), cell))),
			);

	// The last layer has no universal name in the file of version 6, nor in the one of version 11
	// that Visio made of the same drawing. Visio lists it under its local name.
	it('leaves the universal name of a layer as it is, and gives new layers both', () => {
		const { document } = upgradeVsd(file('Visio6PlanWithDimensions'));
		const old = [
			['Spaces', 'Spaces'],
			['Building Envelope', 'Building Envelope'],
			['Dimensions', ''],
		];
		expect(layerNames(document.serialize())).toEqual(old);
		document.page(0).addLayer('Added');
		expect(layerNames(document.serialize())).toEqual([...old, ['Added', 'Added']]);
		expect(parseVsd(document.serialize()).page(0).layers.map(({ name }) => name)).toEqual([
			'Spaces',
			'Building Envelope',
			'Dimensions',
			'Added',
		]);
	});

	it('gives the layers of a new drawing both names', () => {
		const document = createVsd();
		const page = document.page(0);
		page.addLayer('First');
		page.renameLayer(page.addLayer('Old'), 'Last');
		expect(layerNames(document.serialize())).toEqual([['First', 'First'], ['Last', 'Last']]);
	});

	it('names what does not come across', () => {
		const { lost } = upgradeVsd(file('Visio6PlanWithDimensions'));
		expect(lost).toEqual([]);
		expect(Object.isFrozen(lost)).toBe(true);
		const damaged = editLegacyBlocks(file('Visio5PlanWithDimensions'), ({ type, data }) => (type === 0x1f ? new Uint8Array(data.length) : undefined));
		expect(upgradeVsd(damaged).lost).toEqual(['the VBA project']);
	});

	it.each(['Visio5PlanWithDimensions', 'Visio6PlanWithDimensions'])('reads and keeps the macros of %s', (name) => {
		const old = parseVsd(file(name));
		expect(old.vba.modules).toMatchObject([{ name: 'ThisDocument', kind: 'document' }]);
		expect(old.vba.read()!.info.name).toBe(name);
		expect(() => old.vba.addModule({ kind: 'procedural', name: 'More' })).toThrow();
		// The sample has no code of its own, so it gets some, in the same form.
		const project = structuredClone(old.vba.read()!);
		project.modules.push(createVbaModule({ kind: 'procedural', name: 'Work', code: 'Sub Go()\r\nEnd Sub\r\n' }));
		const bytes = writeVbaProject(project);
		expect(bytes.length).toBeLessThanOrEqual(8192);
		const part = new Uint8Array(8192);
		part.set(bytes);
		const changed = editLegacyBlocks(file(name), ({ type, data, path }) => {
			if (type === 0x1f) return part;
			if (type !== 0x0d || path.split('/').length !== 2 || name.startsWith('Visio5')) return undefined;
			const table = data.slice();
			new DataView(table.buffer).setUint32(8, bytes.length, true);
			return table;
		});
		expect(parseVsd(changed).vba.code('Work')).toBe('Sub Go()\r\nEnd Sub\r\n');
		const { document, lost } = upgradeVsd(changed);
		expect(lost).toEqual([]);
		const next = parseVsd(document.serialize());
		expect(next.vba.modules.map((module) => module.name)).toEqual(['ThisDocument', 'Work']);
		expect(next.vba.code('Work')).toBe('Sub Go()\r\nEnd Sub\r\n');
		next.vba.setCode('Work', '');
	});

	it('gives a drawing that can be edited', () => {
		const { document } = upgradeVsd(file('v5_Connection_Types'));
		const page = document.page(0);
		const added = page.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1 });
		added.text = 'New\n';
		const style = document.addStyle('Fresh');
		added.setStyles({ line: style, fill: style, text: style });
		document.addPage({ name: 'More' });
		const saved = parseVsd(document.getBytes());
		expect(saved.pages.map(({ name }) => name)).toEqual(['Page-1', 'More']);
		expect(saved.page(0).shape(added.id)).toMatchObject({ text: 'New\n', styleIds: { line: style } });
	});

	// Visio 16 stops with an exception at a style that has the id of the names, and at such a list with ids.
	it.each(NAMES)('writes the lists of %s as Visio does', (name) => {
		for (const { bytes } of streams(upgradeVsd(file(name)).document.getBytes())) {
			const chunks = readVsdChunks(bytes);
			for (const chunk of chunks) {
				if (!NAMED_LISTS.has(chunk.type)) continue;
				expect(new DataView(bytes.buffer, bytes.byteOffset).getUint32(chunk.start + 4, true)).toBe(0);
			}
			if (chunks[0]?.type !== 0x1a) continue;
			const ids = chunks.filter(({ level }) => level === 1).map(({ id }) => id);
			expect(ids).toEqual([...new Set(ids)].sort((a, b) => a - b));
			expect(chunks[0].list).toBeGreaterThan(Math.max(...ids));
		}
	});

	it('refuses drawings that need no upgrade', () => {
		expect(() => upgradeVsd(createVsd().getBytes())).toThrow('current-version');
		expect(() => upgradeVsd(createVsd().getBytes())).toThrow(UnsupportedOle2EditError);
	});

	it.each(['Visio5PlanWithDimensions', 'Visio6PlanWithDimensions'])('reads the shapes of the masters in %s', (name) => {
		const doc = parseVsd(file(name));
		const wall = doc.master(2);
		expect([wall.name, wall.shapes.length]).toEqual(['Wall', 6]);
		expect(wall.shapes[0]!.transform!.width).toBe(96);
		expect(wall.prompt).toMatch(/^Right-click to add a guide and dimension\./);
		expect(() => {
			wall.name = 'no';
		}).toThrow(`version-${doc.version}`);
		if (doc.version === 6) expect(wall.shapes[0]!.hyperlinks).toEqual([]);
		else expect(() => wall.shapes[0]!.hyperlinks).toThrow('version-5');
		expect([doc.dirty, doc.revision]).toEqual([false, 0]);
	}, 30_000);
});

describe('styles of a new VSD drawing', () => {
	it('get an id that the names of the styles do not have', () => {
		const doc = createVsd();
		expect(doc.addStyle('Mine')).toBe(6);
		expect(parseVsd(doc.getBytes()).styles.at(-1)).toMatchObject({ id: 6, name: 'Mine' });
	});
});
