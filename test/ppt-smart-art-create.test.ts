import { describe, expect, it } from 'vitest';
import { PptDocument, pptSmartArtColors, pptSmartArtLayouts, pptSmartArtStyles, type PptShape, type PptSmartArt, type PptSmartArtOptions } from '../src/ppt-document.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/animation-copy.ppt');
const LAYOUT = 'urn:microsoft.com/office/officeart/2005/8/layout/';
const NUMBERED = 'urn:microsoft.com/office/officeart/2024/layout/NumberedLinearArrowProcess';
const bounds = { x: 400, y: 400, width: 4800, height: 3200 };
const nodes = [{ text: 'Plan' }, { text: 'Ask', level: 2 }, { text: 'Decide', level: 2 }, { text: 'Do' }, { text: 'Check & learn' }];
const deck = (): PptDocument => new PptDocument(DECK, { ooxmlMirror: 'update' });
const add = (document: PptDocument, change: Partial<PptSmartArtOptions> = {}): PptShape => document.slides[0]!.addSmartArt({ bounds, layout: `${LAYOUT}process1`, nodes, ...change });
const reopened = (document: PptDocument, shape: PptShape): PptShape => new PptDocument(document.getBytes(), { ooxmlMirror: 'update' }).slides[0]!.shapes.find((item) => item.shapeId === shape.shapeId)!;
const names = (shape: PptShape): readonly string[] => new ZipPackage(shape.ooxmlCopy!.data).names;
const part = (shape: PptShape, name: RegExp): string => {
	const zip = new ZipPackage(shape.ooxmlCopy!.data);
	return new TextDecoder().decode(zip.read(zip.names.find((item) => name.test(item))!));
};
const tree = (art: PptSmartArt): string => art.nodes.map((node) => '-'.repeat(node.level - 1) + (node.assistant ? '+' : '') + node.text).join(' ');
/** Texts of the transitions after the nodes of the first level. */
function numbers(shape: PptShape): string[] {
	const xml = part(shape, /data1\.xml$/);
	const root = /modelId="([^"]*)" type="doc"/.exec(xml)![1]!;
	const text = (id: string): string => /<a:t>([^<]*)/.exec(new RegExp(`<dgm:pt modelId="${id}".*?</dgm:pt>`).exec(xml)![0])?.[1] ?? '';
	return [...xml.matchAll(/<dgm:cxn [^>]*>/g)]
		.map(([tag]) => ({ from: /srcId="([^"]*)"/.exec(tag)![1]!, order: Number(/srcOrd="(\d+)"/.exec(tag)![1]), id: /sibTransId="([^"]*)"/.exec(tag)?.[1] ?? '' }))
		.filter((link) => link.from === root && link.id)
		.sort((a, b) => a.order - b.order)
		.map((link) => text(link.id));
}

describe('new SmartArt', () => {
	it('has the nodes, the place and the names that were asked for', () => {
		const document = deck();
		const shape = add(document, { name: 'Steps', description: 'Three steps' });
		const saved = reopened(document, shape);
		const art = saved.smartArt!;
		expect(tree(art)).toBe('Plan -Ask -Decide Do Check & learn');
		expect([saved.name, saved.description, saved.bounds]).toEqual(['Steps', 'Three steps', bounds]);
		expect([art.layout, art.style, art.colors]).toEqual([`${LAYOUT}process1`, expect.stringMatching(/quickstyle\/simple1$/), expect.stringMatching(/colors\/accent1_2$/)]);
		expect(part(saved, /e2oDoc\.xml$/)).toContain('descr="Three steps"');
	});
	it('leaves built-in definitions to PowerPoint and keeps others', () => {
		const document = deck();
		expect(names(add(document)).filter((name) => /layout|quickStyle|colors/.test(name))).toEqual([]);
		const source = document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt && /layout1\.xml/.test(names(shape).join()))!.smartArt!;
		const layout = source.layoutDefinition.replace(/uniqueId="[^"]*"/, 'uniqueId="urn:test:own"');
		const shape = reopened(document, add(document, { layout, style: source.styleDefinition, colors: source.colorDefinition }));
		expect(shape.smartArt!.layout).toBe('urn:test:own');
		expect(shape.smartArt!.layoutDefinition).toBe(layout);
		const relations = part(shape, /e2oDoc\.xml\.rels$/);
		for (const [attribute, type] of [['lo', 'diagramLayout'], ['qs', 'diagramQuickStyle'], ['cs', 'diagramColors']]) {
			const id = new RegExp(`r:${attribute}="([^"]*)"`).exec(part(shape, /e2oDoc\.xml$/))![1]!;
			expect(relations).toMatch(new RegExp(`Id="${id}" Type="[^"]*/${type}"`));
		}
	});
	it('lists what PowerPoint has built in', () => {
		expect([pptSmartArtLayouts().length, pptSmartArtStyles().length, pptSmartArtColors().length]).toEqual([176, 14, 38]);
		for (const list of [pptSmartArtLayouts(), pptSmartArtStyles(), pptSmartArtColors()]) expect(new Set(list.map((item) => item.id)).size).toBe(list.length);
		expect(pptSmartArtLayouts().find((item) => item.name === 'Organization Chart')).toEqual({ id: `${LAYOUT}orgChart1`, name: 'Organization Chart', category: 'hierarchy' });
	});
	it('takes the nodes of another graphic, assistants included', () => {
		const document = deck();
		const first = add(document, { layout: `${LAYOUT}orgChart1`, nodes: [{ text: 'Head' }, { text: 'Help', level: 2, assistant: true }, { text: 'Team', level: 2 }] });
		expect(tree(add(document, { layout: `${LAYOUT}hierarchy1`, nodes: first.smartArt!.nodes }).smartArt!)).toBe('Head -+Help -Team');
	});
	it('can be edited like any other', () => {
		const document = deck();
		const art = add(document).smartArt!;
		art.setText(art.nodes[0]!.id, 'Prepare');
		art.moveNode(art.addNode('Again'), { below: art.nodes[3]!.id });
		art.shape.bounds = { ...bounds, width: 2400 };
		document.compact();
		expect(tree(new PptDocument(document.getBytes()).slides[0]!.shapes.at(-1)!.smartArt!)).toBe('Prepare -Ask -Decide Do -Again Check & learn');
	});
	it('takes many nodes in a short time', () => {
		const art = add(deck(), { nodes: Array.from({ length: 5000 }, (_, i) => ({ text: `n${i}`, level: 1 + (i % 3) })) }).smartArt!;
		expect(art.nodes.length).toBe(5000);
	}, 20000);
	it('refuses what PowerPoint would not understand', () => {
		const document = deck();
		expectRefusal(document, () => add(document, { layout: 'urn:nobody:knows' }), /no built-in SmartArt layout/);
		expectRefusal(document, () => add(document, { style: `${LAYOUT}process1` }), /no built-in SmartArt style/);
		expectRefusal(document, () => add(document, { layout: '<dgm:layoutDef' }), /cannot be read/);
		expectRefusal(document, () => add(document, { nodes: [{ text: 'a' }, { text: 'b', level: 3 }] }), /Level/);
		expectRefusal(document, () => add(document, { nodes: [{ text: 'a', level: 2 }] }), /Level/);
		expectRefusal(document, () => add(document, { nodes: [{ text: 'a\rb' }] }), /one paragraph/);
		expectRefusal(document, () => add(document, { bounds: { ...bounds, width: 0 } }), /positive extents/);
		const closed = new PptDocument(DECK);
		expectRefusal(closed, () => add(closed), /ooxmlMirror/);
	});
});

describe('another layout, style and colours by name', () => {
	const original = (document: PptDocument): PptShape => document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt)!;
	it('keeps nodes with their formats and forgets the old shapes', () => {
		const document = deck();
		const shape = original(document);
		const [before, points] = [shape.smartArt!.nodes, part(shape, /data1\.xml$/).match(/<dgm:pt modelId="[^"]*">.*?<\/dgm:pt>/g)];
		shape.smartArt!.setLayout(`${LAYOUT}hierarchy1`);
		const now = original(new PptDocument(document.getBytes()));
		const xml = part(now, /data1\.xml$/);
		expect(now.smartArt!.nodes).toEqual(before);
		expect(xml.match(/<dgm:pt modelId="[^"]*">.*?<\/dgm:pt>/g)).toEqual(points);
		expect(xml).not.toMatch(/type="pres/);
		expect(xml).toContain('loCatId="hierarchy"');
		expect(names(now).some((name) => /layout1/.test(name))).toBe(false);
		expect(part(now, /Content_Types/)).not.toContain('diagramLayout');
	});
	it('goes back to a definition that the caller kept', () => {
		const document = deck();
		const art = original(document).smartArt!;
		const { layoutDefinition, layout } = art;
		art.setLayout(`${LAYOUT}default`);
		expectRefusal(document, () => art.layoutDefinition, /PowerPoint takes its own/);
		art.setLayout(layoutDefinition);
		expect([art.layout, art.layoutDefinition]).toEqual([layout, layoutDefinition]);
	});
	it('takes styles and colours by their identifiers', () => {
		const document = deck();
		const art = original(document).smartArt!;
		art.setStyle(pptSmartArtStyles()[6]!.id);
		art.setColors(pptSmartArtColors()[5]!.id);
		const xml = part(original(new PptDocument(document.getBytes())), /data1\.xml$/);
		expect(xml).toMatch(/qsTypeId="[^"]*3d2" qsCatId="3D"/);
		expect(xml).toMatch(/csTypeId="[^"]*colorful3" csCatId="colorful"/);
	});
	it('numbers the nodes where the layout does', () => {
		const document = deck();
		const shape = add(document, { layout: NUMBERED });
		const art = shape.smartArt!;
		expect(numbers(shape)).toEqual(['1', '2', '3']);
		art.removeNode(art.nodes[3]!.id);
		art.promoteNode(art.nodes[1]!.id);
		expect(tree(art)).toBe('Plan Ask -Decide Check & learn');
		expect(numbers(shape)).toEqual(['1', '2', '3']);
		art.setLayout(NUMBERED.replace('NumberedLinearArrowProcess', 'NumberedTitleCardList'));
		// Numbers that are there stay as they are.
		expect(numbers(shape)).toEqual(['1', '2', '3']);
		expect(numbers(add(document, { layout: NUMBERED.replace('NumberedLinearArrowProcess', 'NumberedTitleCardList') }))).toEqual(['01', '02', '03']);
	});
	it('keeps the numbers of a layout as texts where another one shows them', () => {
		const document = deck();
		const shape = add(document, { layout: NUMBERED });
		const art = shape.smartArt!;
		// The arrows of a process stand between the nodes, those of a cycle after each.
		art.setLayout(`${LAYOUT}process1`);
		expect(numbers(shape)).toEqual(['1', '2', '']);
		art.addNode('Last');
		expect(numbers(shape)).toEqual(['1', '2', '3', '']);
		art.setLayout(`${LAYOUT}cycle2`);
		expect(numbers(shape)).toEqual(['1', '2', '3', '']);
		art.setLayout(`${LAYOUT}default`);
		expect(numbers(shape)).toEqual(['', '', '', '']);
		art.setLayout(NUMBERED);
		expect(numbers(shape)).toEqual(['1', '2', '3', '4']);
	});
});
