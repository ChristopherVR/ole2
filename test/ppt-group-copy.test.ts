import { describe, expect, it } from 'vitest';
import { PptDocument, type PptFallbackRequest, type PptShape } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { PROP, setComplexProp } from '../src/ppt/edit/shape-props.js';
import { findShape, placementOf } from '../src/ppt/edit/shape-tree.js';
import { copyOf } from '../src/ppt/ooxml/shape-copy.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { UnsupportedOle2EditError } from '../src/ole2-document-base.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/groups-3d.ppt');
const deck = (fallbackPicture?: (request: PptFallbackRequest) => Uint8Array | undefined): PptDocument => new PptDocument(DECK, { ooxmlMirror: 'update', ...(fallbackPicture ? { fallbackPicture } : {}) });
const named = (document: PptDocument, name: string): PptShape => document.slides[0]!.shapes.find((shape) => shape.name === name)!;
/** Name, place in points, rotation and flip that PowerPoint gives the members when it takes the groups apart. */
const EXPECTED = [
	['turn-a', 118.3, 16.34, 100, 60, 330, true],
	['turn-b', 43.04, 88.66, 80, 60, 330, true],
	['inner', 300, 40, 140, 40, 0, false],
	['line', 300, 120, 140, 30, 0, false],
	['picture', 470, 40, 60, 60, 0, false],
] as const;
/** Place in points that PowerPoint computes from the frame of the picture and the offsets in the copy. */
function placeOf(document: PptDocument, name: string): number[] {
	const { persistId, shapeId } = named(document, name);
	const found = findShape(new EditSession(new PptPackage(document.getBytes()), false).read(persistId), shapeId);
	const { x, y, width, height } = placementOf(found)!.frame;
	const { left, top, right, bottom } = copyOf(found.shape)!.pictureFrame!;
	const [w, h] = [width / (1 + right - left), height / (1 + bottom - top)];
	return [x + width / 2 - (w * (left + right)) / 2 - w / 2, y + height / 2 - (h * (top + bottom)) / 2 - h / 2, w, h].map((value) => value / 8);
}

describe('groups that exist only in an OOXML copy', () => {
	it('puts the members where PowerPoint puts them', () => {
		const document = deck();
		expect(document.slides[0]!.shapes.map((shape) => shape.name)).toEqual(['turn', 'outer']);
		expect(named(document, 'turn').ungroup().map((shape) => shape.name)).toEqual(['turn-a', 'turn-b']);
		named(document, 'outer').ungroup();
		const saved = new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
		expect(saved.slides[0]!.shapes.map((shape) => shape.name)).toEqual(EXPECTED.map(([name]) => name));
		for (const [name, x, y, width, height, rotation, flipped] of EXPECTED) {
			const shape = named(saved, name);
			placeOf(saved, name).forEach((value, i) => expect(Math.abs(value - [x, y, width, height][i]!)).toBeLessThan(0.15));
			expect(shape.rotation).toBe(rotation);
			expect(shape.flipHorizontal).toBe(flipped);
		}
		expect(saved.slides[0]!.shapes.map((shape) => shape.ooxmlCopy!.kind)).toEqual(['shape', 'shape', 'group', 'connector', 'picture']);
		expect(named(saved, 'turn-b').link).toMatchObject({ type: 'url', url: 'https://example.com/' });
	});
	it('gives the members the rotation and the fill of the group', () => {
		const document = deck();
		named(document, 'turn').ungroup();
		const shape = named(document, 'turn-a');
		const zip = new ZipPackage(shape.ooxmlCopy!.data);
		const xml = new TextDecoder().decode(zip.read('drs/shapexml.xml'));
		expect(xml).toContain('lon="20100000"');
		expect(xml).not.toContain('a:grpFill');
		expect(shape.fill.color).toEqual({ rgb: '00AA00' });
		expect(shape.text).toBe('Turned');
	});
	it('takes a group in the group apart afterwards', () => {
		const document = deck();
		named(document, 'outer').ungroup();
		expect(named(document, 'inner').ungroup().map((shape) => shape.name)).toEqual(['in-a', 'in-b']);
		expect(placeOf(document, 'in-b').map(Math.round)).toEqual([380, 40, 60, 40]);
	});
	it('asks for pictures first', () => {
		const asked: string[] = [];
		const document = deck(({ name, reason, xml }) => { asked.push(`${name}: ${reason}`); expect(xml).toMatch(/^<p:/); return undefined; });
		named(document, 'turn').ungroup();
		expect(asked).toEqual(['turn-a: Shape has a three-dimensional rotation', 'turn-b: Shape has a three-dimensional rotation']);
	});
	it('needs the copy to be followed', () => {
		const document = new PptDocument(DECK);
		expectRefusal(document, () => named(document, 'turn').ungroup(), /ooxmlMirror: 'update'/);
	});
	it('reads damaged copies with a clear error', () => {
		let seed = 11;
		const random = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		const { persistId, shapeId, ooxmlCopy } = named(deck(), 'outer');
		const zip = new ZipPackage(ooxmlCopy!.data);
		const xml = new TextDecoder().decode(zip.read(ooxmlCopy!.part!));
		for (let round = 0; round < 80; round++) {
			const at = random(xml.length);
			const damaged = random(2) ? xml.slice(0, at) + xml.slice(at + random(300)) : xml.replace(/"\d+"/g, (all) => (random(12) ? all : ['"-1"', '"x"', '"99999999999"', '""'][random(4)]!));
			zip.set(ooxmlCopy!.part!, new TextEncoder().encode(damaged));
			const session = new EditSession(new PptPackage(DECK), true);
			setComplexProp(findShape(session.edit(persistId), shapeId).shape, PROP.metroBlob, zip.serialize());
			const document = new PptDocument(session.commit(session.pkg.baseline), { ooxmlMirror: 'update' });
			try {
				document.slides[0]!.shapes.find((shape) => shape.shapeId === shapeId)!.ungroup();
			} catch (error) {
				expect(error).toBeInstanceOf(UnsupportedOle2EditError);
			}
		}
	});
});
