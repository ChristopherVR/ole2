import { describe, expect, it } from 'vitest';
import { PptDocument, type PptFallbackRequest, type PptShape, type PptSmartArt } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { readPicture } from '../src/ppt/edit/pictures.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { getProp, PROP } from '../src/ppt/edit/shape-props.js';
import { findShape } from '../src/ppt/edit/shape-tree.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

/** SmartArt that PowerPoint laid out, with presentation points and a drawing. */
const DECK = fixture('ppt/animation-copy.ppt');
const deck = (fallbackPicture?: (request: PptFallbackRequest) => Uint8Array | undefined): PptDocument => new PptDocument(DECK, { ooxmlMirror: 'update', ...(fallbackPicture ? { fallbackPicture } : {}) });
const diagram = (document: PptDocument): PptShape => document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt)!;
const part = (shape: PptShape, name: RegExp): string => {
	const zip = new ZipPackage(shape.ooxmlCopy!.data);
	return new TextDecoder().decode(zip.read(zip.names.find((item) => name.test(item))!));
};
const picture = (document: PptDocument): string => {
	const session = new EditSession(new PptPackage(document.getBytes()), false, true);
	const shape = diagram(document);
	return Buffer.from(readPicture(session.document, session.pictures, getProp(findShape(session.read(shape.persistId), shape.shapeId).shape, PROP.pictureIndex)!)!.data).toString('latin1');
};
const wide = (text: string): string => [...text].map((letter) => `${letter}\0`).join('');
/** Texts with a dash for every level below the first; an assistant has a plus sign. */
const tree = (art: PptSmartArt): string => art.nodes.map((node) => '-'.repeat(node.level - 1) + (node.assistant ? '+' : '') + node.text).join(' ');
const idOf = (art: PptSmartArt, text: string): string => art.nodes.find((node) => node.text === text)!.id;
/** A{B{C,D},E,F}, G */
function planted(document: PptDocument): PptSmartArt {
	const art = diagram(document).smartArt!;
	const old = art.nodes.map((node) => node.id);
	const a = art.addNode('A', { before: old[0]! });
	for (const id of old) art.removeNode(id);
	const b = art.addNode('B', { below: a });
	art.addNode('G', { after: a });
	const d = art.addNode('D', { below: b });
	art.addNode('C', { before: d });
	const e = art.addNode('E', { after: b });
	art.addNode('F', { after: e });
	return art;
}
interface Link { readonly type: string; readonly from: string; readonly to: string; readonly order: number; readonly target: number }
const links = (xml: string): Link[] =>
	[...xml.matchAll(/<dgm:cxn [^>]*>/g)].map(([tag]) => {
		const value = (name: string): string => new RegExp(` ${name}="([^"]*)"`).exec(tag)?.[1] ?? '';
		return { type: value('type') || 'parOf', from: value('srcId'), to: value('destId'), order: Number(value('srcOrd')), target: Number(value('destOrd')) };
	});

describe('nodes of SmartArt', () => {
	it('adds nodes at every kind of place', () => {
		const document = deck();
		planted(document);
		expect(tree(diagram(new PptDocument(document.getBytes())).smartArt!)).toBe('A -B --C --D -E -F G');
	});
	it('fills a graphic that has lost all of its nodes', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		while (art.nodes.length) art.removeNode(art.nodes[0]!.id);
		const emptied = new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
		const again = diagram(emptied).smartArt!;
		again.addNode('B', { below: again.addNode('A') });
		again.addNode('C');
		expect(tree(diagram(new PptDocument(emptied.getBytes())).smartArt!)).toBe('A -B C');
	});
	it('moves a node with what is below it', () => {
		const art = planted(deck());
		art.moveNode(idOf(art, 'B'), { after: idOf(art, 'G') });
		expect(tree(art)).toBe('A -E -F G B -C -D');
		art.moveNode(idOf(art, 'E'), { after: idOf(art, 'F') });
		art.moveNode(idOf(art, 'G'), { before: idOf(art, 'A') });
		expect(tree(art)).toBe('G A -F -E B -C -D');
	});
	it('promotes and demotes as PowerPoint does', () => {
		const art = planted(deck());
		art.promoteNode(idOf(art, 'B'));
		expect(tree(art)).toBe('A B -C -D -E -F G');
		art.demoteNode(idOf(art, 'B'));
		expect(tree(art)).toBe('A -B -C -D -E -F G');
	});
	it('lets the first node below take the place of a removed one', () => {
		const art = planted(deck());
		art.removeNode(idOf(art, 'B'));
		expect(tree(art)).toBe('A -C --D -E -F G');
		art.removeNode(idOf(art, 'D'));
		art.removeNode(idOf(art, 'A'));
		expect(tree(art)).toBe('C -E -F G');
	});
	it('adds an assistant', () => {
		const art = planted(deck());
		art.addNode('Helper', { below: idOf(art, 'G') }, { assistant: true });
		expect(tree(art)).toBe('A -B --C --D -E -F G -+Helper');
	});
	it('keeps every connection of the data valid', () => {
		const document = deck();
		const original = part(diagram(document), /data1\.xml$/);
		const first = diagram(document).smartArt!;
		const last = first.nodes.length - 1;
		first.moveNode(first.nodes[last]!.id, { before: first.nodes[0]!.id });
		first.removeNode(first.nodes[1]!.id);
		first.demoteNode(first.nodes[2]!.id);
		const xml = part(diagram(document), /data1\.xml$/);
		const points = new Set([...xml.matchAll(/<dgm:pt modelId="([^"]*)"/g)].map((item) => item[1]!));
		expect(points.size).toBeLessThan([...original.matchAll(/<dgm:pt /g)].length);
		const all = links(xml);
		for (const { from, to } of all) for (const end of [from, to]) expect(points).toContain(end);
		for (const [, id] of xml.matchAll(/presAssocID="([^"]*)"/g)) expect(points).toContain(id);
		for (const [, id] of xml.matchAll(/(?:parTransId|sibTransId)="([^"]*)"/g)) expect(points).toContain(id);
		for (const type of ['parOf', 'presParOf']) {
			const orders = new Map<string, number[]>();
			for (const link of all.filter((item) => item.type === type)) orders.set(link.from, [...(orders.get(link.from) ?? []), link.order]);
			for (const list of orders.values()) expect(new Set(list).size).toBe(list.length);
		}
	});
	it('brings the presentation points in the order of the nodes', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		const ids = art.nodes.filter((node) => node.level === 1).map((node) => node.id);
		art.moveNode(ids[0]!, { after: ids[ids.length - 1]! });
		const xml = part(diagram(document), /data1\.xml$/);
		const owner = new Map([...xml.matchAll(/<dgm:pt modelId="([^"]*)" type="pres"><dgm:prSet presAssocID="([^"]*)"/g)].map((item) => [item[1]!, item[2]!]));
		const shown = links(xml).filter((link) => link.type === 'presParOf').sort((a, b) => a.order - b.order).map((link) => owner.get(link.to)!).filter((id) => ids.includes(id));
		expect([...new Set(shown)]).toEqual([...ids.slice(1), ids[0]]);
	});
	it('lets PowerPoint find anew which shape shows a node', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		const shown = (): Link[] => links(part(diagram(document), /data1\.xml$/)).filter((link) => link.type === 'presOf');
		const nodes = new Set(art.nodes.map((node) => node.id));
		const own = shown().filter((link) => !nodes.has(link.from));
		expect(shown().length).toBeGreaterThan(own.length);
		art.addNode('More', { below: art.nodes[0]!.id });
		expect(own.length).toBeGreaterThan(0);
		expect(shown()).toEqual(own);
	});
	it('lists the nodes in the drawing and the picture for other programs', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		const gone = art.nodes[1]!.text;
		art.removeNode(art.nodes[1]!.id);
		const id = art.addNode('Brand new', { below: art.nodes[0]!.id });
		const texts = (): string[] => [...part(diagram(document), /drawing1\.xml$/).matchAll(/<a:t>([^<]*)/g)].map((item) => item[1]!);
		expect(texts()).toEqual(art.nodes.map((node) => node.text).filter(Boolean));
		expect(picture(document)).toContain(wide('Brand'));
		expect(picture(document)).not.toContain(wide(gone));
		art.setText(id, 'Later');
		expect(texts()).toContain('Later');
		expect(texts()).not.toContain('Brand new');
	});
	it('asks for a picture only when it cannot lay the graphic out', () => {
		const reasons: string[] = [];
		const document = deck((request) => { reasons.push(request.reason); return undefined; });
		const art = diagram(document).smartArt!;
		art.addNode('One more', { after: art.nodes[0]!.id });
		document.getBytes();
		expect(reasons).toEqual([]);
		art.setLayout('urn:microsoft.com/office/officeart/2005/8/layout/radial2');
		document.getBytes();
		expect(reasons).toEqual(['SmartArt has to be laid out again: Layout is not laid out here as PowerPoint does']);
	});
	it('refuses what PowerPoint cannot do either', () => {
		const document = deck();
		const art = planted(document);
		const b = idOf(art, 'B');
		expectRefusal(document, () => art.moveNode(idOf(art, 'A'), { below: b }), /below itself/);
		expectRefusal(document, () => art.moveNode(b, { after: b }), /next to itself/);
		expectRefusal(document, () => art.promoteNode(idOf(art, 'A')), /first level already/);
		expectRefusal(document, () => art.demoteNode(b), /none before it/);
		expectRefusal(document, () => art.addNode('x', { below: '{nobody}' }), /no such node/);
		expectRefusal(document, () => art.addNode('a\rb', { below: b }), /one paragraph/);
		const closed = new PptDocument(DECK, { ooxmlMirror: 'refuse' });
		expectRefusal(closed, () => { const other = diagram(closed).smartArt!; other.removeNode(other.nodes[0]!.id); }, /ooxmlMirror/);
	});
});

describe('style and colours of SmartArt', () => {
	const renamed = (xml: string, name: string): string => xml.replace(/uniqueId="[^"]*"/, `uniqueId="${name}"`).replace(/<dgm:cat type="[^"]*"/, '<dgm:cat type="colorful"');
	it('takes definitions', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		art.setColorDefinition(renamed(art.colorDefinition, 'urn:test:colors'));
		art.setStyleDefinition(renamed(art.styleDefinition, 'urn:test:style'));
		const saved = diagram(new PptDocument(document.getBytes()));
		expect(saved.smartArt!.colors).toBe('urn:test:colors');
		expect(saved.smartArt!.style).toBe('urn:test:style');
		expect(part(saved, /colors1\.xml$/)).toContain('uniqueId="urn:test:colors"');
		expect(part(saved, /quickStyle1\.xml$/)).toContain('uniqueId="urn:test:style"');
		expect(part(saved, /data1\.xml$/)).toContain('csCatId="colorful"');
	});
	it('refuses anything else', () => {
		const document = deck();
		const art = diagram(document).smartArt!;
		expectRefusal(document, () => art.setColorDefinition(art.styleDefinition), /dgm:colorsDef/);
		expectRefusal(document, () => art.setColorDefinition('<dgm:colorsDef'), /cannot be read/);
		expectRefusal(document, () => art.setStyleDefinition(art.styleDefinition.replace(/uniqueId="[^"]*"/, '')), /uniqueId/);
	});
});
