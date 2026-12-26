import { describe, expect, it } from 'vitest';
import { PptDocument, type PptShape, type PptTable } from '../src/ppt-document.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { encodePng } from '../src/utils/png-encoder.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/ooxml-copies.ppt');
const deck = (policy: 'refuse' | 'update' | 'discard' = 'update'): PptDocument => new PptDocument(DECK, { ooxmlMirror: policy });
const find = (document: PptDocument, name: string): PptShape => document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.name === name)!;
const part = (shape: PptShape, name = shape.ooxmlCopy!.part!): string => new TextDecoder().decode(new ZipPackage(shape.ooxmlCopy!.data).read(name));
/** Shapes of which the binary records hold only a picture or a group. */
const STAND_INS = ['Glow', 'Reflection', 'Turned', 'Picture', 'Rounded picture', 'Line', 'Member', 'Columns', 'Title 1'];
/** Stand-ins with text in their picture, an EMF image or a solid body. */
const NOT_DRAWN = ['Reflection', 'Picture', 'Rounded picture', 'Columns', 'Title 1'];
const LOOKS = [...STAND_INS, 'Gradient', 'Star', 'Plain member'];

/** Edit one shape, save, and return it from the saved file. */
function edited(name: string, change: (shape: PptShape, document: PptDocument) => void): PptShape {
	const document = deck();
	change(find(document, name), document);
	const saved = find(new PptDocument(document.getBytes(), { ooxmlMirror: 'update' }), name);
	expect(saved.ooxmlCopy!.parts).toEqual(expect.arrayContaining([...find(deck(), name).ooxmlCopy!.parts]));
	return saved;
}
/** PowerPoint uses the copy only when its checksums are right or empty. */
const released = (shape: PptShape): boolean => /shapeCheckSum=""/.test(part(shape, 'drs/downrev.xml')) && /textCheckSum=""/.test(part(shape, 'drs/downrev.xml'));

describe('what the OOXML copies are', () => {
	it('names the content and gives the package', () => {
		const document = deck('refuse');
		const kinds = Object.fromEntries(document.slides.flatMap((slide) => slide.shapes).filter((shape) => shape.ooxmlCopy && shape.ooxmlCopy.kind !== 'checksum').map((shape) => [shape.name, shape.ooxmlCopy!.kind]));
		expect(kinds).toMatchObject({ Glow: 'shape', Line: 'connector', Picture: 'picture', Table: 'table', Diagram: 'smartArt' });
		const { part: main, contentUri, parts, data } = find(document, 'Diagram').ooxmlCopy!;
		expect(contentUri).toBe('http://schemas.openxmlformats.org/drawingml/2006/diagram');
		expect(parts).toContain(main);
		expect(parts.some((name) => /diagrams\/data/.test(name))).toBe(true);
		expect(new ZipPackage(data).names).toEqual(parts);
	});
	it('gives a copy of the bytes', () => {
		const document = deck('refuse');
		find(document, 'Glow').ooxmlCopy!.data.fill(0);
		expect(find(document, 'Glow').ooxmlCopy!.kind).toBe('shape');
	});
});

describe('edits of both copies', () => {
	it('stay refused by default and drop the copy on request', () => {
		const document = deck('refuse');
		for (const name of ['Star', 'Picture']) expectRefusal(document, () => find(document, name).setFill({ color: { rgb: '00FF00' } }), /mirror/);
		const dropped = deck('discard');
		find(dropped, 'Star').setFill({ color: { rgb: '00FF00' } });
		expect(find(dropped, 'Star').mirrored).toBe(false);
	});
	it('leave the file alone until something changes', () => {
		expect(Buffer.compare(deck().serialize(), DECK)).toBe(0);
	});
	it.each(LOOKS)('fill: %s', (name) => {
		const shape = edited(name, (item) => item.setFill({ color: { rgb: '00FF00' }, opacity: 0.5 }));
		expect(part(shape)).toMatch(/<a:solidFill[^>]*><a:srgbClr val="00FF00"><a:alpha val="50000"\/>/);
		// A stand-in keeps its records and checksums when its picture cannot be drawn again.
		expect(released(shape)).toBe(!NOT_DRAWN.includes(name));
	});
	it.each(LOOKS)('gradient, pattern and picture fill: %s', (name) => {
		const stops = [{ position: 0, color: { rgb: 'FF0000' } }, { position: 1, color: { rgb: '0000FF' } }];
		const linear = part(edited(name, (item) => item.setFill({ gradient: { angle: 0, stops }, opacity: 0.4 })));
		// PowerPoint gives the opacity to the start of a plain gradient, and to the end of one with a list of stops.
		expect(linear).toMatch(/<a:gs pos="0"><a:srgbClr val="FF0000"><a:alpha val="40000"\/><\/a:srgbClr><\/a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"\/>/);
		const listed = part(edited(name, (item) => item.setFill({ gradient: { shape: 'shape', stops: [...stops, { position: 0.5, color: { rgb: '00FF00' } }] }, opacity: 0.4 })));
		expect(listed).toMatch(/<a:srgbClr val="00FF00"><a:alpha val="70000"\/><\/a:srgbClr><\/a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"><a:alpha val="40000"\/>/);
		expect(listed).toContain('<a:path path="shape">');
		expect(part(edited(name, (item) => item.setFill({ pattern: 'trellis', color: { rgb: 'FF0000' }, backColor: { rgb: 'FFFF00' }, opacity: 1 })))).toContain('prst="trellis"');
		const data = encodePng(4, 4, new Uint8Array(4 * 4 * 4).fill(200));
		const filled = edited(name, (item) => item.setFill({ picture: { data } }));
		const id = /<a:blipFill[^>]*>.*?r:embed="([^"]+)"/s.exec(part(filled).slice(part(filled).search(/<(p:spPr|xdr:spPr|[a-z]+:spPr)/)))![1]!;
		const added = filled.ooxmlCopy!.parts.filter((item) => !find(deck(), name).ooxmlCopy!.parts.includes(item));
		expect(id).toBeTruthy();
		expect(added.some((item) => Buffer.compare(new ZipPackage(filled.ooxmlCopy!.data).read(item)!, data) === 0)).toBe(true);
	});
	it.each(LOOKS)('line: %s', (name) => {
		const shape = edited(name, (item) => item.setLine({ color: { rgb: 'FF0000' }, widthPoints: 4, dash: 'dash' }));
		expect(part(shape)).toMatch(/<a:ln [^>]*w="50800"/);
		expect(part(shape)).toContain('<a:prstDash');
		expect(shape.line).toMatchObject({ visible: true, color: { rgb: 'FF0000' }, widthPoints: 4, dash: 'dash' });
	});
	it.each(LOOKS)('position, size, rotation, name and link: %s', (name) => {
		const before = find(deck(), name);
		const [x, width] = [before.x!, before.width!];
		const document = deck();
		const shape = find(document, name);
		shape.x = x + 16;
		shape.width = width * 2;
		shape.rotation = 20;
		shape.setLink({ type: 'url', url: 'https://example.com/new', tooltip: 'Go' });
		shape.name = 'New name';
		const saved = find(new PptDocument(document.getBytes()), 'New name');
		expect([saved.width, saved.rotation]).toEqual([width * 2, 20]);
		expect(saved.link).toMatchObject({ url: 'https://example.com/new' });
		expect(part(saved)).toMatch(/name="New name"/);
		// The picture of a turned shape is drawn turned, so its own angle counts from there.
		const drawn = Number(/ rot="(\d+)"/.exec(part(before))?.[1] ?? 0);
		expect(part(saved)).toContain(`rot="${drawn + 20 * 60000}"`);
		const relations = saved.ooxmlCopy!.parts.filter((item) => item.endsWith('.rels')).map((item) => part(saved, item)).join('');
		expect(relations).toContain('https://example.com/new');
		expect(released(saved)).toBe(true);
	});
	it('writes the text and its format', () => {
		// The text of a stand-in group lies in its text box.
		const textOf = (document: PptDocument, name: string): PptShape => {
			const shape = find(document, name);
			return document.slides.flatMap((slide) => slide.shapes).find((item) => item.parentGroupId === shape.shapeId && item.text !== undefined) ?? shape;
		};
		for (const name of ['Glow', 'Reflection', 'Gradient', 'Title 1', 'Member', 'Columns']) {
			const document = deck();
			const shape = textOf(document, name);
			shape.text = 'Changed\rtext';
			shape.texts[0]?.formatCharacters(0, 3, { bold: true, color: { rgb: 'FF0000' } });
			const saved = new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
			expect(textOf(saved, name).text).toBe('Changed\rtext');
			expect(part(find(saved, name)).match(/<a:t>[^<]*/g)).toEqual(['<a:t>Changed', '<a:t>text']);
		}
	});
	it('replaces and crops a picture in the copy', () => {
		const data = encodePng(6, 4, new Uint8Array(6 * 4 * 4).fill(90));
		for (const name of ['Picture', 'Rounded picture']) {
			const shape = edited(name, (item) => {
				item.replacePicture(data);
				item.setCrop({ left: 0.25 });
			});
			expect(part(shape)).toMatch(/<a:srcRect [^>]*l="25000"/);
			const package_ = new ZipPackage(shape.ooxmlCopy!.data);
			expect(package_.names.some((item) => Buffer.compare(package_.read(item)!, data) === 0)).toBe(true);
			expect(shape.crop).toMatchObject({ left: 0.25 });
		}
	});
	it('keeps the effects and unknown parts', () => {
		const shape = edited('Glow', (item) => {
			item.setFill({ color: { rgb: '00FF00' } });
			item.rotation = 45;
		});
		const old = find(deck(), 'Glow');
		const effects = (text: string): string => /<a:effectLst[ >].*<\/a:effectLst>/s.exec(text)![0];
		expect(effects(part(shape))).toBe(effects(part(old)));
		const [before, after] = [new ZipPackage(old.ooxmlCopy!.data), new ZipPackage(shape.ooxmlCopy!.data)];
		for (const name of before.names.filter((item) => item !== old.ooxmlCopy!.part && item !== 'drs/downrev.xml')) expect(after.read(name)).toEqual(before.read(name));
	});
	it('follows a shape into and out of a group', () => {
		const document = deck();
		document.slides[0]!.group([find(document, 'Glow'), find(document, 'Line')], 'Made');
		find(document, 'Glow').setFill({ color: { rgb: '00FF00' } });
		find(document, 'Group').ungroup();
		find(document, 'Member').setFill({ color: { rgb: '0000FF' } });
		const saved = new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
		expect(part(find(saved, 'Glow'))).toContain('val="00FF00"');
		expect(find(saved, 'Glow').parentGroupId).toBe(find(saved, 'Made').shapeId);
		expect(part(find(saved, 'Member'))).toContain('val="0000FF"');
	});
	it('refuses what a copy cannot follow and changes nothing', () => {
		const document = deck();
		const of = (name: string): PptShape => find(document, name);
		expectRefusal(document, () => of('Glow').ungroup(), /mirror/);
		expectRefusal(document, () => { document.slides[0]!.shapes.find((item) => item.parentGroupId === of('Glow').shapeId && item.text !== undefined)!.x! += 10; }, /Part of a shape kept as OOXML/);
		expectRefusal(document, () => of('Diagram').setFill({ color: { rgb: '00FF00' } }), /smartArt kept as OOXML/);
		expectRefusal(document, () => { of('Member').rotation = 90; }, /inside a group/);
	});
	it('moves, names and describes objects that only the copy holds', () => {
		for (const name of ['Table', 'Diagram']) {
			const document = deck();
			const shape = find(document, name);
			const x = shape.x!;
			shape.x = x + 80;
			shape.description = 'About it';
			const saved = find(new PptDocument(document.getBytes()), name);
			expect([saved.x, saved.description, saved.ooxmlCopy!.kind]).toEqual([x + 80, 'About it', name === 'Table' ? 'table' : 'smartArt']);
			expect(part(saved)).toContain('descr="About it"');
		}
	});
});

describe('tables with an OOXML copy', () => {
	const cells = (shape: PptShape): string[] => part(shape).match(/<a:tc[ >].*?<\/a:tc>/gs)!;
	it('writes text, fill, borders and sizes in both', () => {
		const shape = edited('Table', (item) => {
			const table = item.table!;
			table.cell(0, 0).text = 'New head';
			table.cell(1, 1).text = 'A\rB';
			table.cell(1, 1).texts[0]!.formatCharacters(0, 1, { bold: true, color: { rgb: 'FF0000' }, fontSizePoints: 12 });
			table.cell(1, 0).shape!.setFill({ color: { rgb: '00FF00' } });
			table.setBorder(1, 0, ['left', 'bottom'], { color: { rgb: 'FF00FF' }, widthPoints: 6 });
			table.setColumnWidth(0, 1600);
			table.setRowHeight(1, 800);
		});
		expect(cells(shape)[0]).toContain('<a:t>New head</a:t>');
		expect(cells(shape)[4]).toMatch(/<a:rPr [^>]*sz="1200"[^>]*b="1"|<a:rPr [^>]*b="1"[^>]*sz="1200"/);
		expect(cells(shape)[4]!.match(/<a:p>/g)).toHaveLength(2);
		expect(cells(shape)[3]).toMatch(/<a:lnL [^>]*w="76200".*<a:lnB [^>]*w="76200".*<a:solidFill[^>]*><a:srgbClr val="00FF00"/s);
		expect(part(shape)).toContain(`<a:gridCol w="${1600 * 1587.5}"`);
		expect(part(shape)).toMatch(new RegExp(`<a:tr h="${800 * 1587.5}"`));
		expect(part(shape)).toContain('<a:tableStyleId>');
		expect(shape.table!.cell(0, 0).text).toBe('New head');
	});
	/** [row][column] of the copy: text, or a mark for a square that a merged cell covers. */
	const squares = (shape: PptShape): string[][] => part(shape).match(/<a:tr[ >].*?<\/a:tr>/gs)!.map((row) => row.match(/<a:tc[ >].*?<\/a:tc>/gs)!.map((cell) => (/^<a:tc[^>]*(hMerge|vMerge)="1"/.test(cell) ? '*' : [...cell.matchAll(/<a:p>(.*?)<\/a:p>/gs)].map((item) => [...item[1]!.matchAll(/<a:t>([^<]*)/g)].map((text) => text[1]).join('')).join('/'))));
	it('adds, removes and merges cells in both', () => {
		const changed = (change: (table: PptTable) => void): PptShape => {
			const shape = edited('Table', (item) => change(item.table!));
			// PowerPoint takes the copy of a table only when no cell has a checksum that is wrong.
			const cell = shape.table!.cells.find((item) => item.text === 'New');
			if (cell) expect(cell.shape!.mirrored).toBe(false);
			return shape;
		};
		expect(squares(changed((table) => { table.insertRow(2); table.cell(2, 1)!.text = 'New'; }))).toEqual([['Head', '', ''], ['One', 'Two', ''], ['', 'New', ''], ['', '', '*']]);
		expect(squares(changed((table) => { table.insertRow(3); table.cell(3, 1)!.text = 'New'; }))[3]).toEqual(['', 'New', '*']);
		expect(squares(changed((table) => { table.insertColumn(2); table.cell(0, 2)!.text = 'New'; }))).toEqual([['Head', '', 'New', ''], ['One', 'Two', '', ''], ['', '', '*', '*']]);
		expect(squares(changed((table) => table.deleteRow(0)))).toEqual([['One', 'Two', ''], ['', '', '*']]);
		expect(squares(changed((table) => table.deleteColumn(1)))).toEqual([['Head', ''], ['One', ''], ['', '']]);
		expect(squares(changed((table) => table.mergeCells(0, 0, 1, 1)))).toEqual([['Head/One/Two', '*', ''], ['*', '*', ''], ['', '', '*']]);
		expect(squares(changed((table) => { table.unmergeCell(2, 1); table.cell(2, 2)!.text = 'New'; }))[2]).toEqual(['', '', 'New']);
		expect(squares(changed((table) => { table.mergeCells(0, 0, 1, 0); table.deleteRow(0); }))[0]).toEqual(['Head/One', 'Two', '']);
	});
	it('gives moved cells the look of their new place', () => {
		const looks = (shape: PptShape): Array<string | undefined> => Array.from({ length: shape.table!.rowCount }, (_, row) => { const { color, opacity } = shape.table!.cell(row, 0)!.shape!.fill; return `${color?.rgb}${opacity}`; });
		const [head, one, two] = looks(find(deck(), 'Table'));
		expect(new Set([head, one, two]).size).toBe(3);
		expect(looks(edited('Table', (item) => item.table!.insertRow(1)))).toEqual([head, one, two, one]);
		expect(looks(edited('Table', (item) => item.table!.insertRow(0)))).toEqual([head, one, two, one]);
		const shape = edited('Table', (item) => item.table!.deleteRow(0));
		expect(looks(shape)).toEqual([head, one]);
		expect(shape.table!.cell(0, 0)!.shape!.texts[0]!.runs[0]!.effective).toEqual(find(deck(), 'Table').table!.cell(0, 0)!.shape!.texts[0]!.runs[0]!.effective);
	});
	it('stays regular through random changes', () => {
		const document = deck();
		let seed = 7;
		const next = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		for (let i = 0; i < 60; i++) {
			const table = find(document, 'Table').table!;
			const [rows, columns] = [table.rowCount, table.columnCount];
			const [row, column] = [next(rows), next(columns)];
			const steps = [() => table.insertRow(row), () => table.insertColumn(column), () => rows > 2 && table.deleteRow(row), () => columns > 2 && table.deleteColumn(column), () => table.mergeCells(row, column, Math.min(rows - 1, row + next(2)), Math.min(columns - 1, column + next(3))), () => table.unmergeCell(row, column)];
			try {
				steps[next(steps.length)]!();
			} catch (error) {
				expect(String(error)).toMatch(/overlap another merged cell/);
			}
		}
		const table = find(document, 'Table').table!;
		expect(squares(find(document, 'Table')).map((row) => row.length)).toEqual(Array.from({ length: table.rowCount }, () => table.columnCount));
	});
});

describe('text styles of a master with an OOXML copy', () => {
	it('changes both', () => {
		const document = deck();
		const master = document.masters.find((item) => item.kind === 'main')!;
		master.formatTextStyle('body', 0, { character: { fontSizePoints: 40, bold: true }, paragraph: { alignment: 'right' } });
		const saved = new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
		expect(saved.slides[1]!.shapes.find((item) => item.name === 'Text Placeholder 2')!.texts[0]!.paragraphs[0]!.effective).toMatchObject({ alignment: 'right' });
		// The copy is still there: the default policy refuses to touch it.
		const guard = new PptDocument(document.getBytes());
		expect(() => guard.masters.find((item) => item.kind === 'main')!.formatTextStyle('body', 0, { character: { bold: false } })).toThrow(/OOXML|mirror/);
	});
});
