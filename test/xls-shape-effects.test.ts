import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { storeWorkbookStream, workbookStream } from '../src/legacy-excel-edit-container.js';
import type { DrawingShape } from '../src/legacy-excel-drawing.js';
import { DrawingEdit } from '../src/legacy-excel-object-edit.js';
import { presetOutline } from '../src/legacy-excel-shape-guides.js';
import { XlsWorkbookEditor } from '../src/legacy-excel-workbook-editor.js';
import { parseXls, type XlsDocument } from '../src/index.js';
import { getComplexProp, getTextProp, PROP, setComplexProp } from '../src/ppt/edit/shape-props.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';

const file = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-shape-effects.xls', import.meta.url)));
const text = (bytes: Uint8Array | undefined): string => new TextDecoder().decode(bytes);

/** Change the drawing of the sheet, or of its chart, below the public API. */
function drawing(bytes: Uint8Array, change: (edit: DrawingEdit) => void, chart?: number): Uint8Array {
	const stream = workbookStream(bytes);
	const editor = new XlsWorkbookEditor(stream.bytes, bytes, 96);
	const edit = new DrawingEdit(editor, chart === undefined ? 0 : { tab: 0, chart });
	change(edit);
	edit.finish();
	return editor.storages.apply(storeWorkbookStream(bytes, stream.name, editor.finish()));
}
const named = (edit: DrawingEdit, name: string): DrawingShape => edit.drawing.shapes().find(({ node }) => getTextProp(node, PROP.name) === name)!;
/** The parts of the copy of a shape. */
function copy(bytes: Uint8Array, name: string, chart?: number): { shape: string; checks: string } | undefined {
	let found: { shape: string; checks: string } | undefined;
	drawing(bytes, (edit) => {
		const data = getComplexProp(named(edit, name).node, PROP.metroBlob);
		const parts = data && new ZipPackage(data);
		if (parts) found = { shape: text(parts.read(parts.names.find((part) => /^drs\/(?:shape|connector)xml\.xml$/.test(part))!)), checks: text(parts.read('drs/downrev.xml')) };
	}, chart);
	return found;
}
const open = (): { document: XlsDocument; shape: (name: string) => XlsDocument['sheets'][number]['shapes'][number] } => {
	const document = parseXls(file);
	return { document, shape: (name) => document.sheets[0]!.shapes.find((item) => item.name === name)! };
};
const GLOWS = { glow: '<a:glow rad="152400">', text: '<a:glow rad="76200">', one: '<a:glow rad="114300">', free: '<a:glow rad="88900">', link: '<a:glow rad="50800">', soft: '<a:softEdge rad="101600"/>', mirror: '<a:reflection ', bevel: '<a:bevelT' };

describe('effects that only Excel 2007 and later know', () => {
	it('keeps them when the fill and line change', () => {
		const { document, shape } = open();
		for (const name of ['glow', 'soft', 'mirror', 'bevel', 'text', 'one'] as const) shape(name).format({ fill: { color: { rgb: 'C01020' }, opacity: 0.5 }, line: { color: { index: 12 }, width: 3, dash: 'dash' } });
		const bytes = document.serialize();
		for (const name of ['glow', 'soft', 'mirror', 'bevel', 'text', 'one'] as const) {
			const { shape: xml, checks } = copy(bytes, name)!;
			expect(xml).toContain(GLOWS[name]);
			expect(xml).toMatch(/<a:solidFill[^>]*><a:srgbClr val="C01020"><a:alpha val="50000"\/>/);
			expect(xml).toMatch(/<a:ln [^>]*w="38100"[^>]*><a:solidFill[^>]*><a:srgbClr val="0000FF"\/>/);
			// Excel uses the copy only while the checksum is that of the records, or empty.
			expect(checks).toContain('shapeCheckSum=""');
		}
		// Text keeps its own effects.
		expect(copy(bytes, 'text')!.shape).toContain('<a:glow rad="63500">');
	});

	it('repeats gradients, patterns, pictures and no fill', () => {
		const { document, shape } = open();
		shape('glow').format({ fill: { gradient: { angle: 90, stops: [{ position: 0, rgb: 'FF0000' }, { position: 1, rgb: '0000FF' }] } } });
		shape('soft').format({ fill: { pattern: 'trellis', color: { rgb: 'FF0000' }, backColor: { rgb: '00FF00' } } });
		shape('mirror').format({ fill: { picture: { data: new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-a.png', import.meta.url))), tile: true } } });
		shape('bevel').format({ fill: { visible: false }, line: { visible: false } });
		const bytes = document.serialize();
		expect(copy(bytes, 'glow')!.shape).toMatch(/<a:gs pos="0"><a:srgbClr val="FF0000"\/><\/a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"\/>.*<a:lin ang="5400000"/);
		expect(copy(bytes, 'soft')!.shape).toMatch(/<a:pattFill[^>]*prst="trellis"[^>]*><a:fgClr><a:srgbClr val="FF0000"(?:\/>|><\/a:srgbClr>)<\/a:fgClr><a:bgClr><a:srgbClr val="00FF00"/);
		expect(copy(bytes, 'mirror')!.shape).toMatch(/<a:blipFill.*r:embed="rId1".*<a:tile /);
		expect(copy(bytes, 'bevel')!.shape.match(/<a:noFill/g)).toHaveLength(2);
	});

	it('follows turns, flips, hiding, other outlines and handles', () => {
		const { document, shape } = open();
		shape('glow').format({ rotation: 30, flipH: true, hidden: true });
		shape('soft').format({ type: 'rightArrow' });
		shape('mirror').format({ adjustments: [8000] });
		shape('free').setPath({ width: 100, height: 60, steps: [{ move: [0, 30] }, { curve: [20, 0, 80, 0, 100, 30] }, { line: [50, 60] }, { close: true }] });
		const bytes = document.serialize();
		expect(copy(bytes, 'glow')!.shape).toMatch(/<a:xfrm [^>]*rot="1800000" flipH="1"/);
		expect(copy(bytes, 'glow')!.shape).toMatch(/name="glow" hidden="1"/);
		expect(copy(bytes, 'soft')!.shape).toMatch(/prst="rightArrow"[^>]*><a:avLst><a:gd name="adj1" fmla="val 50000"\/><a:gd name="adj2" fmla="val 41\d{3}"\/>/);
		expect(copy(bytes, 'mirror')!.shape).toContain('<a:gd name="adj" fmla="val 37037"/>');
		expect(copy(bytes, 'free')!.shape).toMatch(/<a:path w="1270000" h="762000"><a:moveTo><a:pt x="0" y="381000"\/><\/a:moveTo><a:cubicBezTo>.*<a:close\/><\/a:path>/);
		for (const name of ['glow', 'soft', 'mirror', 'free'] as const) expect(copy(bytes, name)!.shape).toContain(GLOWS[name]);
		// Excel draws this one as a freeform, so the copy goes.
		shape('bevel').format({ type: 'heart' });
		expect(copy(document.serialize(), 'bevel')).toBeUndefined();
	});

	it('puts new text, fonts and alignment into the copy', () => {
		const { document, shape } = open();
		shape('glow').setText({ richText: [{ text: 'One & ' }, { text: 'two\n\nlast', font: { bold: true, size: 14, color: { rgb: 'FF00FF' }, script: 'superscript' } }], horizontal: 'right', vertical: 'bottom' });
		shape('soft').setText({ text: 'up', direction: 'up', autoSize: true });
		const bytes = document.serialize();
		const { shape: xml } = copy(bytes, 'glow')!;
		expect(xml).toContain(GLOWS.glow);
		expect(xml).toMatch(/<a:bodyPr [^>]*anchor="b"/);
		expect(xml.match(/<a:p [^>]*>|<a:p>/g)).toHaveLength(3);
		expect(xml).toMatch(/algn="r" rtl="0"\/><a:r><a:rPr[^>]*b="0"[^>]*>.*?<a:t>One &amp; <\/a:t><\/a:r><a:r><a:rPr[^>]*sz="1400" b="1"[^>]*baseline="30000"><a:solidFill><a:srgbClr val="FF00FF"\/>/);
		expect(xml).toMatch(/<a:endParaRPr[^>]*sz="1400"/);
		expect(copy(bytes, 'soft')!.shape).toMatch(/<a:bodyPr [^>]*anchor="t" vert="vert270" wrap="none">.*<a:spAutoFit/);
		expect(copy(bytes, 'soft')!.shape).toContain('algn="r"');
	});

	it('repeats the place, which Excel compares with the records', () => {
		const { document, shape } = open();
		expect(copy(file, 'soft')!.checks).toContain('<a:xlAnchor fResize="1">');
		shape('glow').place({ row: 10, col: 3, width: 50, height: 40, placement: 'free' });
		shape('soft').place({ placement: 'moveAndSize' });
		const bytes = document.serialize();
		const { shape: xml, checks } = copy(bytes, 'glow')!;
		expect(xml).toMatch(/<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>10<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from>/);
		expect(xml).toMatch(/<a:ext cx="63\d{4}" cy="50\d{4}"\/>/);
		expect(checks).toMatch(/<a:xlAnchor fMove="1" fResize="1"><a:from row="10" col="3" rowOffset="0" colOffset="0"\/>/);
		expect(copy(bytes, 'soft')!.shape).toContain('<xdr:twoCellAnchor><xdr:from>');
		// The connector follows the moved shape.
		expect(copy(bytes, 'link')!.shape).toContain(GLOWS.link);
	});

	it('takes copies into groups and out of them', () => {
		const { document, shape } = open();
		const sheet = document.sheets[0]!;
		expect(copy(file, 'one')!.shape).toContain('<xdr:object ');
		shape('pair').ungroup();
		sheet.groupShapes([shape('glow').id, shape('text').id], 'both');
		const bytes = document.serialize();
		expect(copy(bytes, 'one')!.shape).toMatch(/<xdr:anchor .*<xdr:sp .*<a:glow rad="114300">.*<xdr:clientData\/>/);
		expect(copy(bytes, 'one')!.checks).toContain('<a:xlAnchor');
		expect(copy(bytes, 'glow')!.shape).toMatch(/<xdr:object [^>]*><xdr:sp .*<a:glow rad="152400">/);
		expect(copy(bytes, 'glow')!.checks).not.toContain('<a:xlAnchor');
	});

	it('changes shapes in charts', () => {
		const { document } = open();
		const chart = document.sheets[0]!.charts[0]!;
		chart.shapes[0]!.format({ fill: { color: { rgb: '00FF00' } } });
		chart.shapes[0]!.setText({ text: 'New' });
		const { shape: xml } = copy(document.serialize(), 'inside', chart.id)!;
		expect(xml).toMatch(/<cdr:sp .*<a:srgbClr val="00FF00"\/>.*<a:glow rad="101600">.*<a:t>New<\/a:t>/);
	});

	it('drops a copy that no longer fits its shape', () => {
		const fill = { fill: { color: { rgb: '00FF00' } } };
		const after = (bytes: Uint8Array): ReturnType<typeof copy> => {
			const document = parseXls(bytes);
			document.sheets[0]!.shapes.find((item) => item.name === 'glow')!.format(fill);
			return copy(document.serialize(), 'glow');
		};
		expect(after(file)).toBeDefined();
		// Last saved by Excel 2003, which leaves copies alone when it changes a shape.
		const stream = workbookStream(file);
		const older = stream.bytes.slice();
		older[4 + 13] = (older[4 + 13]! & 0xf0) | 3;
		expect(after(storeWorkbookStream(file, stream.name, older))).toBeUndefined();
		const edited = (part: string, from: string, to: string): Uint8Array =>
			drawing(file, (edit) => {
				const { node } = named(edit, 'glow');
				const parts = new ZipPackage(getComplexProp(node, PROP.metroBlob)!);
				const old = text(parts.read(part));
				expect(old).toContain(from);
				parts.set(part, new TextEncoder().encode(old.replace(from, to)));
				setComplexProp(node, PROP.metroBlob, parts.serialize());
			});
		expect(after(edited('drs/shapexml.xml', '<a:xfrm ', '<a:xfrm rot="600000" '))).toBeUndefined();
		expect(after(edited('drs/shapexml.xml', '<a:effectLst', '<a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:effectLst'))).toBeUndefined();
		expect(after(edited('drs/shapexml.xml', '</xdr:sp>', ''))).toBeUndefined();
	});

	it('never fails on a damaged copy', () => {
		let seed = 5;
		const random = (limit: number): number => ((seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) >>> 8) % limit;
		for (let round = 0; round < 60; round++) {
			const damaged = drawing(file, (edit) => {
				const { node } = named(edit, 'glow');
				const data = getComplexProp(node, PROP.metroBlob)!.slice(0, round % 5 === 0 ? 100 + random(1500) : undefined);
				for (let i = 0; i < 1 + (round % 7); i++) data[random(data.length)] = random(256);
				setComplexProp(node, PROP.metroBlob, data);
			});
			const document = parseXls(damaged);
			const shape = document.sheets[0]!.shapes.find((item) => item.name === 'glow')!;
			shape.format({ fill: { color: { rgb: '00FF00' } }, rotation: 20 });
			shape.setText({ text: 'x' });
			expect(document.sheets[0]!.shapes.find((item) => item.name === 'glow')!.snapshot).toMatchObject({ rotation: 20, fill: { color: { rgb: '00FF00' } } });
		}
	});

	it('gives the guides Excel makes of the adjustments', () => {
		const guides = (type: number, values: (number | undefined)[], width: number, height: number): unknown => presetOutline(type, values, { width, height })?.guides.map(({ value }) => value);
		// From shapes that Excel 16 converted.
		expect(guides(13, [], 120, 90)).toEqual([50000, 33333]);
		expect(guides(43, [undefined, undefined, undefined, undefined, 5000, 7000, 9000, 4000], 100, 60)).toEqual([18519, 41667, 32407, 23148, 100000, 116667, 112963, 108333]);
		expect((guides(102, [8378, 14814, 18792], 100, 100) as number[]).map((value) => Math.round(value / 10))).toEqual([-162, 6121, 1300]);
		expect(presetOutline(74, [], { width: 1, height: 1 })).toBeUndefined();
	});
});
