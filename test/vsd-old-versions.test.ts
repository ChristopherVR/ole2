import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2, parseVsd, upgradeVsd, UnsupportedOle2EditError, VsdDocument } from '../src/index.js';
import { decompressVsdBlock, VsdError } from '../src/vsd-reader.js';
import { asOldVersion } from './helpers/vsd-old-versions.js';
import { visioStream, withVisioStream } from './helpers/vsd-legacy.js';

const NAMES = ['Visio5PlanWithDimensions', 'v5_Connection_Types'];
const open = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/vsd-legacy/${name}.vsd`, import.meta.url)));
const CASES = NAMES.flatMap((name) => ([2, 3, 4] as const).map((version) => [name, version] as const));

function contentOf(doc: VsdDocument): unknown {
	const cell = (shape: VsdDocument['pages'][number]['shapes'][number], name: string): unknown => {
		try {
			return shape.cell(name);
		} catch (error) {
			return String(error);
		}
	};
	return {
		styles: doc.styles,
		fonts: doc.fonts,
		masters: doc.masters.map(({ id, name }) => ({ id, name, shapes: doc.master(id).shapes.map((shape) => [shape.id, shape.kind, shape.geometry]) })),
		pages: doc.pages.map((page) => ({
			name: page.name,
			size: [page.width, page.height, page.background],
			layers: page.layers,
			shapes: page.shapes.map((shape) => ({
				id: shape.id,
				name: shape.name,
				kind: shape.kind,
				parent: shape.parentId,
				text: shape.effectiveText,
				transform: shape.transform,
				geometry: shape.geometrySections,
				line: shape.line,
				fill: shape.fill,
				characters: shape.characterRuns,
				glue: shape.connections,
				cells: ['PinX', 'Width', 'Geometry1.X1', 'TxtWidth'].map((name) => cell(shape, name)),
			})),
		})),
	};
}

/** The first plain stream of shapes in a master of version 4. */
function damagedPart(stream: Uint8Array): { offset: number } {
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const under = (at: number, start: number, type: number): number[] => {
		const from = view.getUint32(at + 8, true) + start;
		const count = view.getUint16(from - 2, true);
		return Array.from({ length: count }, (_, i) => from + i * 16).filter((pointer) => view.getUint16(pointer, true) === type);
	};
	for (const table of under(36, 0x84, 0x1d)) {
		for (const master of under(table, 0x20, 0x1e)) {
			for (const type of [0x46, 0x47, 0x48]) {
				const [part] = under(master, 0x38, type).filter((at) => !(view.getUint16(at + 2, true) & 2));
				if (part !== undefined) return { offset: view.getUint32(part + 8, true) };
			}
		}
	}
	throw new Error('no master with a plain stream');
}

describe('drawings of Visio 2 to 4', () => {
	it.each(CASES)('reads %s in the form of version %i as in version 5', (name, version) => {
		const file = asOldVersion(open(name), version);
		const doc = parseVsd(file);
		expect(doc.version).toBe(version);
		expect(contentOf(doc)).toEqual(contentOf(new VsdDocument(open(name))));
		expect(doc.serialize()).toEqual(file);
	});

	it.each(CASES)('upgrades %s from version %i to what version 5 gives', (name, version) => {
		const { document, lost } = upgradeVsd(asOldVersion(open(name), version));
		const five = upgradeVsd(open(name));
		expect(document.version).toBe(11);
		expect(contentOf(document)).toEqual(contentOf(five.document));
		// Version 2 has no compound file, and so no properties and no other streams.
		expect(five.lost).toEqual(expect.arrayContaining([...lost]));
	});

	it.each(CASES)('refuses to edit %s of version %i, but clears unused bytes', (name, version) => {
		const file = asOldVersion(open(name), version);
		const doc = new VsdDocument(file);
		const [page] = doc.pages;
		expect(() => page!.delete()).toThrow(new UnsupportedOle2EditError(`version-${version}`));
		const before = contentOf(doc);
		doc.compact();
		expect(contentOf(new VsdDocument(doc.serialize()))).toEqual(before);
	});

	it('knows a drawing without a compound file', () => {
		const file = asOldVersion(open('v5_Connection_Types'), 2);
		const doc = parseOle2(file);
		expect(doc.kind).toBe('vsd');
		expect(doc.entries).toEqual([]);
		expect(() => parseOle2(file, { expect: 'doc' })).toThrow(/Expected doc; detected vsd/);
		expect(() => parseOle2(file, { expect: 'cfb' })).toThrow();
		expect(() => parseOle2(file.subarray(0, 60))).toThrow(/Cannot decode vsd model/);
		// The stream alone was never a file in later versions.
		expect(() => parseOle2(visioStream(open('v5_Connection_Types')))).toThrow(/compound file/);
	});

	it('finds the directory of a list behind old bytes', () => {
		const plain = asOldVersion(open('Visio5PlanWithDimensions'), 2);
		const gaps = asOldVersion(open('Visio5PlanWithDimensions'), 2, true);
		expect(gaps.length).toBeGreaterThan(plain.length + 1000);
		expect(contentOf(new VsdDocument(gaps))).toEqual(contentOf(new VsdDocument(plain)));
	});

	it.each([3, 4] as const)('reads, upgrades and compacts masters of version %i whose format names no table', (version) => {
		for (const name of NAMES) {
			const usual = new VsdDocument(asOldVersion(open(name), version));
			const file = asOldVersion(open(name), version, false, true);
			const doc = new VsdDocument(file);
			expect(doc.masters.some(({ id }) => doc.master(id).shapes.length)).toBe(true);
			expect(contentOf(doc)).toEqual(contentOf(usual));
			expect(contentOf(upgradeVsd(file).document)).toEqual(contentOf(upgradeVsd(asOldVersion(open(name), version)).document));
			doc.compact();
			expect(contentOf(new VsdDocument(doc.serialize()))).toEqual(contentOf(usual));
		}
	});

	it('reads the pages beside a damaged master, and upgrades without that master', () => {
		const damage = (bytes: Uint8Array): Uint8Array => {
			const stream = visioStream(bytes).slice();
			const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
			const { offset } = damagedPart(stream);
			view.setUint32(offset + 8, 0x7fffffff, true);
			return withVisioStream(bytes, stream);
		};
		const file = asOldVersion(open('Visio5PlanWithDimensions'), 4);
		const whole = new VsdDocument(file);
		const doc = new VsdDocument(damage(file));
		expect(doc.pages.map(({ shapes }) => shapes.length)).toEqual(whole.pages.map(({ shapes }) => shapes.length));
		expect(doc.masters).toHaveLength(whole.masters.length);
		const { document, lost } = upgradeVsd(damage(file));
		expect(lost).toContain('damaged masters');
		expect(document.masters).toHaveLength(whole.masters.length - 1);
		expect(document.pages.map(({ shapes }) => shapes.length)).toEqual(whole.pages.map(({ shapes }) => shapes.length));
	});

	it('names damaged compressed blocks', () => {
		for (const bytes of [[0], [0, 1], [1, 5, 9]]) expect(() => decompressVsdBlock(Uint8Array.from(bytes), 100)).toThrow(VsdError);
		expect(() => decompressVsdBlock(Uint8Array.from([0xff, 1, 2]), 1)).toThrow('compressed-block');
	});

	it('fails cleanly on damaged drawings', () => {
		let seed = 7;
		const random = (below: number): number => (seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) % below;
		const errors = new Set<string>();
		for (const [name, version] of CASES) {
			const file = asOldVersion(open(name), version);
			for (let i = 0; i < 25; i++) {
				const bytes = file.slice();
				for (let k = 0; k <= random(4); k++) bytes[random(bytes.length)] = random(256);
				try {
					const doc = new VsdDocument(bytes);
					contentOf(doc);
					upgradeVsd(bytes);
				} catch (error) {
					errors.add((error as Error).constructor.name);
				}
			}
		}
		for (const name of errors) expect(['VsdError', 'UnsupportedOle2EditError', 'Ole2ParseError']).toContain(name);
	}, 120_000);
});
