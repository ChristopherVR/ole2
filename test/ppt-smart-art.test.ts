import { describe, expect, it } from 'vitest';
import { PptDocument, type PptFallbackRequest, type PptShape } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { readPicture } from '../src/ppt/edit/pictures.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { getProp, PROP, setComplexProp } from '../src/ppt/edit/shape-props.js';
import { findShape } from '../src/ppt/edit/shape-tree.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { UnsupportedOle2EditError } from '../src/ole2-document-base.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/ooxml-copies.ppt');
const deck = (policy: 'refuse' | 'update' = 'update', fallbackPicture?: (request: PptFallbackRequest) => Uint8Array | undefined): PptDocument => new PptDocument(DECK, { ooxmlMirror: policy, ...(fallbackPicture ? { fallbackPicture } : {}) });
const diagram = (document: PptDocument): PptShape => document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt)!;
const part = (shape: PptShape, name: RegExp): string => {
	const zip = new ZipPackage(shape.ooxmlCopy!.data);
	return new TextDecoder().decode(zip.read(zip.names.find((item) => name.test(item))!));
};
function picture(document: PptDocument): Uint8Array {
	const session = new EditSession(new PptPackage(document.getBytes()), false, true);
	const shape = diagram(document);
	return readPicture(session.document, session.pictures, getProp(findShape(session.read(shape.persistId), shape.shapeId).shape, PROP.pictureIndex)!)!.data;
}
const isEmf = (data: Uint8Array): boolean => new TextDecoder().decode(data.subarray(40, 44)) === ' EMF';
const wide = (text: string): string => [...text].map((letter) => `${letter}\0`).join('');

describe('SmartArt of an OOXML copy', () => {
	it('gives layout, style, colours and nodes', () => {
		const { layout, style, colors, nodes, shape } = diagram(deck('refuse')).smartArt!;
		expect([layout, style, colors]).toEqual(['urn:ole2-fixture:layout', expect.any(String), expect.any(String)]);
		expect(shape.name).toBe('Diagram');
		expect(nodes.length).toBeGreaterThan(1);
		expect(new Set(nodes.map((node) => node.id)).size).toBe(nodes.length);
		for (const node of nodes) {
			expect(node.level).toBeGreaterThan(0);
			expect(nodes.some((other) => other.id === node.parentId)).toBe(node.level > 1);
		}
		expect(deck().slides[0]!.shapes.find((item) => item.name === 'Glow')!.smartArt).toBeUndefined();
	});
	it('changes the text of a node in the data, the drawing and the picture', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		const { id } = art.nodes[0]!;
		art.setText(id, 'Fresh & new\vline');
		const saved = new PptDocument(document.getBytes());
		const shape = diagram(saved);
		expect(shape.smartArt!.nodes[0]).toMatchObject({ id, text: 'Fresh & new\vline', placeholder: false });
		expect(shape.smartArt!.nodes.slice(1)).toEqual(diagram(deck()).smartArt!.nodes.slice(1));
		for (const name of [/data1\.xml$/, /drawing1\.xml$/]) {
			expect(part(shape, name)).toContain('<a:t>Fresh &amp; new</a:t>');
			expect(part(shape, name)).toContain('<a:br>');
		}
		expect(part(shape, /downrev/)).toContain('shapeCheckSum=""');
		const file = picture(document);
		expect(isEmf(file)).toBe(true);
		expect(Buffer.from(file).toString('latin1')).toContain(wide('Fresh'));
	});
	it('reads and changes the graphics that PowerPoint wrote', () => {
		const document = new PptDocument(fixture('ppt/animation-copy.ppt'), { ooxmlMirror: 'update' });
		const shapes = document.slides.flatMap((slide) => slide.shapes).filter((shape) => shape.smartArt);
		expect(shapes.length).toBeGreaterThan(0);
		for (const shape of shapes) {
			const art = shape.smartArt!;
			expect(art.layout).toMatch(/^urn:microsoft\.com\/office\/officeart\/.*layout/);
			for (const node of art.nodes) art.setText(node.id, `New ${node.level}`);
			expect(art.nodes.every((node) => node.text === `New ${node.level}`)).toBe(true);
			expect(part(shape, /drawing1\.xml$/).match(/<a:t>[^<]*/g)!.every((text) => /New \d$/.test(text))).toBe(true);
		}
	});
	it('makes a long text smaller and keeps a short one', () => {
		const sizes = (text: string): number[] => {
			const document = new PptDocument(fixture('ppt/animation-copy.ppt'), { ooxmlMirror: 'update' });
			const art = diagram(document).smartArt!;
			art.setText(art.nodes[0]!.id, text);
			const drawing = part(diagram(document), /drawing1\.xml$/);
			return [...drawing.slice(0, drawing.indexOf(`<a:t>${text.split(' ')[0]}`)).matchAll(/ sz="(\d+)"/g)].map((item) => Number(item[1])).slice(-1);
		};
		const [short, long] = [sizes('Ab')[0]!, sizes('Ab and a great many more words that need far more room than there is')[0]!];
		expect(long).toBeLessThan(short);
		expect(long).toBeGreaterThanOrEqual(500);
	});
	it('lays the drawing out again in another frame', () => {
		const document = deck();
		const width = (shape: PptShape): number => Number(/<a:ext cx="(\d+)"/.exec(part(shape, /drawing1\.xml$/))![1]);
		const before = width(diagram(document));
		const shape = diagram(document);
		shape.bounds = { ...shape.bounds, width: shape.bounds.width * 2 };
		// The boxes are 0.6 times as high as wide, so that the height of the frame limits them.
		expect(width(diagram(document)) / before).toBeCloseTo(5 / 3, 2);
	});
	it('refuses what it cannot do', () => {
		const document = deck('refuse');
		expectRefusal(document, () => { const art = diagram(document).smartArt!; art.setText(art.nodes[0]!.id, 'x'); }, /mirror|ooxmlMirror/);
		const open = deck();
		const art = diagram(open).smartArt!;
		expectRefusal(open, () => art.setText('{nobody}', 'x'), /no such node/);
		expectRefusal(open, () => art.setText(art.nodes[0]!.id, 'a\rb'), /one paragraph/);
	});
	it('reads damaged relationships with a clear error', () => {
		const source = diagram(deck());
		const zip = new ZipPackage(source.ooxmlCopy!.data);
		const name = zip.names.find((item) => /_rels\/e2oDoc\.xml\.rels$/.test(item))!;
		zip.set(name, zip.read(name)!.slice(0, 200));
		const session = new EditSession(new PptPackage(DECK), true);
		setComplexProp(findShape(session.edit(source.persistId), source.shapeId).shape, PROP.metroBlob, zip.serialize());
		const document = new PptDocument(session.commit(session.pkg.baseline));
		const shape = document.slides.flatMap((slide) => slide.shapes).find((item) => item.shapeId === source.shapeId && item.persistId === source.persistId)!;
		expect(() => shape.smartArt).toThrow(/OOXML copy cannot be read/);
	});
	it('reads damaged data with a clear error', () => {
		let seed = 7;
		const random = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		const source = diagram(deck());
		const zip = new ZipPackage(source.ooxmlCopy!.data);
		const name = zip.names.find((item) => /data1\.xml$/.test(item))!;
		const xml = new TextDecoder().decode(zip.read(name));
		const ids = [...xml.matchAll(/\{[0-9A-F-]{36}\}/g)].map((item) => item[0]);
		for (let round = 0; round < 120; round++) {
			let damaged = xml;
			for (let i = 0; i < 1 + random(4); i++) {
				const at = random(damaged.length);
				if (random(2)) damaged = damaged.slice(0, at) + damaged.slice(at + random(400));
				else damaged = damaged.replace(ids[random(ids.length)]!, ids[random(ids.length)]!);
			}
			zip.set(name, new TextEncoder().encode(damaged));
			const session = new EditSession(new PptPackage(DECK), true);
			setComplexProp(findShape(session.edit(source.persistId), source.shapeId).shape, PROP.metroBlob, zip.serialize());
			const document = new PptDocument(session.commit(session.pkg.baseline), { ooxmlMirror: 'update' });
			try {
				const art = document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.shapeId === source.shapeId && shape.persistId === source.persistId)!.smartArt!;
				const [first] = art.nodes;
				if (first) art.setText(first.id, 'Still here');
			} catch (error) {
				expect(error).toBeInstanceOf(UnsupportedOle2EditError);
			}
		}
	});
});
