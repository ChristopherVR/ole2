import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2, parseVsd, upgradeVsd, UnsupportedOle2EditError, VsdDocument } from '../src/index.js';
import { asOldVersion } from './helpers/vsd-old-versions.js';
import { visioStream } from './helpers/vsd-legacy.js';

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
		for (const name of errors) expect(['VsdError', 'UnsupportedOle2EditError', 'Error', 'Ole2ParseError']).toContain(name);
	}, 120_000);
});
