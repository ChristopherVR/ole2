import { describe, expect, it } from 'vitest';
import { parsePub, UnsupportedOle2EditError, type PubDocument } from '../src/index.js';
import { CELL, gridOf } from '../src/pub/edit-table.js';
import { childrenOf, fieldOf, FT } from '../src/pub/fields.js';
import { PubSession } from '../src/pub/session.js';
import { bytes, describePage, describeShape, edit, near, ofType, PNG } from './pub-support.js';

/** Each attempt is refused and leaves the publication as it was. */
function expectRefusals(attempts: readonly ((document: PubDocument) => unknown)[], source = bytes): void {
	const document = parsePub(source);
	const { revision } = document;
	for (const attempt of attempts) expect(() => attempt(document)).toThrow(UnsupportedOle2EditError);
	expect([document.dirty, document.revision]).toEqual([false, revision]);
	expect(document.serialize()).toEqual(source);
}
const textBox = (document: PubDocument) => ofType(document, 'textBox').text!;

describe('Publisher pages', () => {
	it('changes the page size and keeps shapes at their distance from the centre', () => {
		const before = parsePub(bytes);
		const { width, height } = before.pageSize;
		const after = edit((document) => document.setPageSize({ width: 650, height: 500 }));
		expect(after.pageSize).toEqual({ width: 650, height: 500 });
		const [old, now] = [before, after].map((document) => document.pages[0]!.shapes[0]!.frame);
		near(now!.x - 325, old!.x - width / 2);
		near(now!.y - 250, old!.y - height / 2);
		expect(after.pages[0]!.shapes.map((shape) => shape.text?.text)).toEqual(before.pages[0]!.shapes.map((shape) => shape.text?.text));
	});
	it('turns the pages', () => {
		const { width, height } = parsePub(bytes).pageSize;
		const after = edit((document) => {
			expect(document.orientation).toBe('portrait');
			document.orientation = 'landscape';
		});
		expect(after.pageSize).toEqual({ width: height, height: width });
		expect(after.orientation).toBe('landscape');
	});
	it('adds, changes and removes backgrounds', () => {
		const after = edit((document) => {
			document.pages[0]!.setBackground({ color: { rgb: 'CCEEFF' } });
			document.masterPages[0]!.setBackground({ picture: { data: PNG } });
			document.pages[1]!.setBackground({ color: { rgb: '112233' } });
			document.pages[1]!.removeBackground();
		});
		expect(after.pages[0]!.background).toMatchObject({ type: 'solid', color: { rgb: 'CCEEFF' } });
		expect(after.masterPages[0]!.background).toMatchObject({ type: 'picture' });
		expect(after.pages[1]!.background).toBeUndefined();
		expect(describePage(after, 0)).toEqual(describePage(parsePub(bytes), 0));
	});
	it('copies a page with its texts, tables and pictures', () => {
		const before = parsePub(bytes);
		const after = edit((document) => {
			const copy = document.pages[0]!.duplicate();
			copy.shapes.find((shape) => shape.type === 'textBox')!.text!.text = 'Changed copy';
		});
		expect(after.pages).toHaveLength(before.pages.length + 1);
		expect(describePage(after, 0)).toEqual(describePage(before, 0));
		const content = (document: PubDocument, page: number) =>
			document.pages[page]!.shapes.map((shape) => [shape.type, shape.frame, shape.fill, shape.picture?.data, shape.children.length, shape.table?.cells.map((cell) => [cell.text.text, cell.fillColor, cell.border('top')])]);
		expect(content(after, 1)).toEqual(content(before, 0));
		expect(after.pages[1]!.shapes.find((shape) => shape.type === 'textBox')!.text!.text).toBe('Changed copy');
		const links = (page: number) => after.pages[page]!.shapes.flatMap((shape) => shape.text?.links ?? []);
		expect(links(0).length).toBeGreaterThan(0);
	});
	it('copies a chain of frames as a chain of its own', () => {
		const after = edit((document) => void document.pages[1]!.duplicate());
		const [old, copy] = [after.pages[1]!, after.pages[2]!];
		expect(copy.shapes[0]!.linkedShapeIds).toEqual(copy.shapes.map((shape) => shape.id));
		expect(old.shapes[0]!.linkedShapeIds).toEqual(old.shapes.map((shape) => shape.id));
		expect(copy.shapes[0]!.text!.text).toBe(old.shapes[0]!.text!.text);
		expect(copy.name).toBeUndefined();
	});
	it('gives pages another order', () => {
		const ids = parsePub(bytes).pages.map((page) => page.id);
		const after = edit((document) => {
			document.pages[0]!.move(2);
			document.pages[1]!.move(0);
		});
		expect(after.pages.map((page) => page.id)).toEqual([ids[2], ids[1], ids[0]]);
	});
	it('adds, assigns, copies and deletes master pages', () => {
		const after = edit((document) => {
			const master = document.addMasterPage({ name: 'Third', abbreviation: 'T' });
			master.addTextBox({ x: 40, y: 20, width: 200, height: 30 }, 'On the third');
			document.pages[1]!.ignoreMaster = true;
			document.pages[1]!.setMaster(master);
			const copy = master.duplicate();
			copy.name = 'Fourth';
			document.pages[0]!.setMaster(copy);
			document.masterPages[0]!.delete();
		});
		expect(after.masterPages.map((page) => page.name)).toEqual(['Second master', 'Third', 'Fourth']);
		expect(after.masterPages.map((page) => page.abbreviation)).toEqual(['B', 'T', 'C']);
		expect(after.pages[1]!.masterId).toBe(after.masterPages[1]!.id);
		expect(after.pages[1]!.ignoreMaster).toBe(false);
		expect(after.pages[0]!.masterId).toBe(after.masterPages[2]!.id);
		expect(after.masterPages[2]!.shapes[0]!.text!.text).toBe('On the third');
	});
	it('keeps the halves of a two-page master together', () => {
		const after = edit((document) => {
			const spread = document.addMasterPage({ twoPages: true, name: 'Spread' });
			document.masterPages[3]!.addShape('ellipse', { x: 20, y: 20, width: 50, height: 50 });
			spread.duplicate();
			spread.delete();
		});
		expect(after.masterPages.map((page) => page.isTwoPageMaster)).toEqual([false, false, true, true]);
		expect(after.masterPages[3]!.shapes[0]!.frame).toMatchObject({ x: 20, y: 20 });
	});
	it('refuses page changes that make no sense', () => {
		expectRefusals([
			(document) => document.setPageSize({ width: 1 }),
			(document) => document.setPageSize({ height: Number.NaN }),
			(document) => (document.orientation = 'sideways' as 'portrait'),
			(document) => document.pages[0]!.setBackground({ color: { rgb: 'nope' } }),
			(document) => document.pages[0]!.move(9),
			(document) => document.masterPages[0]!.move(0),
			(document) => document.pages[0]!.setMaster(document.pages[1]!),
			(document) => document.addMasterPage({ abbreviation: 'A' }),
			(document) => document.addMasterPage({ name: '' }),
		]);
	});
});

describe('Publisher text features', () => {
	it('inserts page numbers and dates', () => {
		const text = textBox(parsePub(bytes)).text;
		const after = edit((document) => {
			const box = textBox(document);
			box.insertField(0, { kind: 'pageNumber' });
			box.insertField(1, { kind: 'pageNumber', page: 'next' });
			box.insertField(5, { kind: 'date', format: 'dddd, MMMM d, yyyy', date: new Date(2020, 1, 3) });
		});
		const box = textBox(after);
		expect(box.text).toBe(`##${text.slice(0, 3)}Monday, February 3, 2020${text.slice(3)}`);
		expect(box.fields).toEqual([
			{ kind: 'pageNumber', start: 0, end: 1, page: 'current' },
			{ kind: 'pageNumber', start: 1, end: 2, page: 'next' },
			{ kind: 'date', start: 5, end: 29, format: 'dddd, MMMM d, yyyy' },
		]);
		const old = textBox(parsePub(bytes)).links.map((link) => link.text);
		expect(box.links.map((link) => link.text)).toEqual(old);
	});
	it('does not carry a page number over to text that replaces it', () => {
		const after = edit((document) => {
			textBox(document).insertField(0, { kind: 'pageNumber' });
			textBox(document).replaceText({ start: 0, end: 1 }, 'plain');
		});
		expect(textBox(after).fields).toEqual([]);
		expect(textBox(after).text.startsWith('plain')).toBe(true);
	});
	it('links and unlinks frames', () => {
		const after = edit((document) => {
			const page = document.pages[2]!;
			const [first, second, third] = [20, 120, 220].map((x) => page.addTextBox({ x, y: 20, width: 80, height: 60 }, x === 20 ? 'one two three' : ''));
			second!.linkTo(third!);
			first!.linkTo(second!);
			document.pages[1]!.shapes[0]!.unlink();
		});
		const [first, second, third] = after.pages[2]!.shapes.slice(-3);
		expect(first!.linkedShapeIds).toEqual([first!.id, second!.id, third!.id]);
		expect(third!.text!.text).toBe('one two three');
		const old = parsePub(bytes).pages[1]!.shapes[0]!.text!.text;
		expect(after.pages[1]!.shapes.slice(0, 2).map((shape) => shape.text!.text)).toEqual([old, '']);
	});
	it('refuses fields and links that cannot be', () => {
		expectRefusals([
			(document) => textBox(document).insertField(-1, { kind: 'pageNumber' }),
			(document) => textBox(document).insertField(0, { kind: 'date', format: 'q' as 'HH:mm' }),
			(document) => textBox(document).insertField(0, { kind: 'pageNumber', page: 'toString' as 'next' }),
			(document) => document.pages[1]!.shapes[0]!.linkTo(ofType(document, 'textBox')),
			(document) => document.pages[1]!.shapes[1]!.unlink(),
			(document) => document.pages[1]!.shapes[0]!.linkTo(document.pages[1]!.shapes[1]!),
		]);
	});
	it('creates, changes, renames and deletes text styles', () => {
		const after = edit((document) => {
			const base = document.addTextStyle('House', { character: { bold: true, fontName: 'Verdana', fontSizePoints: 14 }, paragraph: { alignment: 'center' } });
			document.addTextStyle('House small', { basedOn: 'House', character: { fontSizePoints: 8 } });
			document.addTextStyle('Gone');
			textBox(document).formatParagraphs({ styleName: 'House small' }, { start: 0, end: 0 });
			base.change({ character: { italic: true } });
			base.name = 'Office house';
			document.textStyle('Gone')!.delete();
		});
		expect(after.textStyles).not.toContain('Gone');
		const small = after.textStyle('House small')!;
		expect(small).toMatchObject({ basedOn: 'Office house', builtIn: false });
		expect(small.character).toMatchObject({ bold: true, italic: true, fontName: 'Verdana', fontSizePoints: 8 });
		expect(small.paragraph).toMatchObject({ alignment: 'center' });
		expect(textBox(after).paragraphs[0]!.effective).toMatchObject({ styleName: 'House small', alignment: 'center' });
	});
	it('gives paragraphs of a deleted style the first one', () => {
		const after = edit((document) => {
			const style = document.addTextStyle('Short lived');
			textBox(document).formatParagraphs({ styleName: 'Short lived' });
			style.delete();
		});
		expect(textBox(after).paragraphs[0]!.effective.styleName ?? 'Normal').toBe('Normal');
	});
	it('changes the colour scheme and uses its colours', () => {
		const before = parsePub(bytes).colorScheme;
		const after = edit((document) => {
			document.setColorScheme([undefined, 'AA0000', undefined, '0000AA'], 'House colours');
			document.pages[0]!.shapes[1]!.setFill({ color: { scheme: 3 } });
			document.pages[0]!.shapes[1]!.setLine({ color: { scheme: 1 }, widthPoints: 3 });
			textBox(document).format({ color: { scheme: 1 } }, { start: 0, end: 4 });
			ofType(document, 'table').table!.cell(0, 0).fillColor = { scheme: 3 };
		});
		expect(after.colorSchemeName).toBe('House colours');
		expect(after.colorScheme).toEqual([before[0], 'AA0000', before[2], '0000AA', ...before.slice(4)]);
		expect(after.pages[0]!.shapes[1]!.fill).toMatchObject({ color: { scheme: 3, rgb: '0000AA' } });
		expect(after.pages[0]!.shapes[1]!.line).toMatchObject({ color: { scheme: 1, rgb: 'AA0000' } });
		expect(textBox(after).runs[0]!.direct.color).toEqual({ scheme: 1, rgb: 'AA0000' });
		expect(ofType(after, 'table').table!.cell(0, 0).fillColor).toEqual({ scheme: 3, rgb: '0000AA' });
	});
	it('refuses style and scheme changes that cannot be', () => {
		expectRefusals([
			(document) => document.addTextStyle(''),
			(document) => document.addTextStyle('x'.repeat(32)),
			(document) => document.addTextStyle('Normal'),
			(document) => document.addTextStyle('New', { basedOn: 'Missing' }),
			(document) => document.textStyle('Normal')!.delete(),
			(document) => (document.textStyle('Normal')!.name = 'Other'),
			(document) => document.setColorScheme(['zzz']),
			(document) => document.setColorScheme([], ''),
		]);
	});
});

describe('Publisher tables with merged cells', () => {
	const table = (document: PubDocument) => ofType(document, 'table').table!;
	const layout = (document: PubDocument) => table(document).cells.map((cell) => [cell.row, cell.column, cell.rowSpan, cell.columnSpan, cell.text.text]);
	it('merges cells and joins their texts', () => {
		const after = edit((document) => {
			table(document).cell(0, 0).fillColor = { rgb: 'FF0000' };
			table(document).cell(2, 0).fillColor = { rgb: '00FF00' };
			table(document).mergeCells({ row: 0, column: 0, rowSpan: 2, columnSpan: 2 });
		});
		expect(layout(after)).toEqual([[0, 0, 2, 2, 'r1c1 r1c2 r2c1 r2c2'], [0, 2, 1, 1, 'r1c3'], [1, 2, 1, 1, 'r2c3'], [2, 0, 1, 1, 'r3c1'], [2, 1, 1, 1, 'r3c2'], [2, 2, 1, 1, 'r3c3']]);
		expect(table(after).cell(1, 1).fillColor).toMatchObject({ rgb: 'FF0000' });
		expect(table(after).cell(2, 0).fillColor).toMatchObject({ rgb: '00FF00' });
	});
	it('takes a merged cell apart', () => {
		const after = edit((document) => {
			table(document).mergeCells({ row: 0, column: 0, rowSpan: 1, columnSpan: 3 });
			table(document).cell(0, 2).unmerge();
			table(document).cell(0, 1).text.text = 'free';
		});
		expect(layout(after).slice(0, 3)).toEqual([[0, 0, 1, 1, 'r1c1 r1c2 r1c3'], [0, 1, 1, 1, 'free'], [0, 2, 1, 1, '']]);
	});
	it('inserts and deletes lines through merged cells', () => {
		const after = edit((document) => {
			table(document).cell(0, 0).setBorder('bottom', { widthPoints: 2, color: { rgb: '123456' } });
			table(document).mergeCells({ row: 0, column: 0, rowSpan: 1, columnSpan: 2 });
			table(document).insertColumn(1);
			table(document).insertRow(1);
			table(document).deleteRow(2);
			table(document).deleteColumn(0);
		});
		expect([table(after).rowCount, table(after).columnCount]).toEqual([3, 3]);
		expect(layout(after)[0]).toEqual([0, 0, 1, 2, 'r1c1 r1c2']);
		expect(table(after).cell(0, 0).border('bottom')).toMatchObject({ widthPoints: 2, color: { rgb: '123456' } });
		expect(layout(after).at(-1)).toEqual([2, 2, 1, 1, 'r3c3']);
	});
	it('divides cells the way Publisher stores them', () => {
		const divided = edit((document) => {
			const cell = table(document).cell(0, 0);
			cell.diagonal = 'up';
			cell.secondText!.text = 'second';
			cell.setBorder('diagonal', { widthPoints: 2, color: { rgb: '00FF00' } });
		});
		const cell = table(divided).cell(0, 0);
		expect([cell.diagonal, cell.text.text, cell.secondText!.text]).toEqual(['up', 'r1c1', 'second']);
		expect(cell.border('diagonal')).toMatchObject({ widthPoints: 2, color: { rgb: '00FF00' } });
		expect(layout(divided).slice(0, 2)).toEqual([[0, 0, 1, 1, 'r1c1'], [0, 1, 1, 1, 'r1c2']]);
		// Publisher cannot open a file with these bits in a field of another type.
		const session = new PubSession(divided.serialize());
		const stored = childrenOf(session.fields(gridOf(session, ofType(divided, 'table').id).cellsObject), 2);
		const bits = stored.map((item) => fieldOf(item.fields, CELL.diagonal));
		expect(bits.map((field) => field?.type)).toEqual([FT.short, ...Array.from({ length: 8 }), FT.short]);
		cell.diagonal = undefined;
		expect([cell.diagonal, cell.secondText, cell.text.text]).toEqual([undefined, undefined, 'r1c1 second']);
	});
	it('refuses ranges that cut a merged cell or leave the table', () => {
		const document = parsePub(bytes);
		table(document).mergeCells({ row: 0, column: 0, rowSpan: 2, columnSpan: 2 });
		expectRefusals(
			[
				(next) => table(next).mergeCells({ row: 1, column: 1, rowSpan: 2, columnSpan: 2 }),
				(next) => table(next).mergeCells({ row: 0, column: 0, rowSpan: 9, columnSpan: 1 }),
				(next) => table(next).mergeCells({ row: 0, column: 0, rowSpan: 1, columnSpan: 1 }),
				(next) => table(next).cell(2, 2).unmerge(),
				(next) => (table(next).cell(2, 2).diagonal = 'sideways' as 'up'),
			],
			document.serialize(),
		);
	});
});

describe('Publisher groups', () => {
	it('moves and turns shapes inside a turned group without moving the others', () => {
		const document = parsePub(bytes);
		ofType(document, 'group').rotationDegrees = 30;
		const other = describeShape(ofType(document, 'group').children[1]!);
		const [child] = ofType(document, 'group').children;
		expect(child!.rotationDegrees).toBe(30);
		child!.setFrame({ x: child!.frame.x + 20, width: 90 });
		child!.rotationDegrees = 75;
		const after = ofType(parsePub(document.serialize()), 'group');
		expect(after.children[0]!.rotationDegrees).toBe(75);
		near(after.children[0]!.frame.width, 90);
		expect(describeShape(after.children[1]!)).toEqual(other);
	});
	it('ungroups turned, flipped and nested groups in place', () => {
		const document = parsePub(bytes);
		const page = document.pages[0]!;
		const outer = page.group([ofType(document, 'group'), page.shapes[1]!]);
		outer.rotationDegrees = 25;
		outer.flipHorizontal = true;
		const looks = (shapes: readonly ReturnType<typeof ofType>[]): unknown[] =>
			shapes.flatMap((shape) => (shape.children.length ? looks(shape.children) : [[shape.id, shape.rotationDegrees, shape.flipHorizontal, ...[shape.frame.x, shape.frame.y, shape.frame.width].map((value) => value.toFixed(1))]]));
		const before = looks([outer]);
		const inner = outer.ungroup().find((shape) => shape.type === 'group')!;
		inner.ungroup();
		const after = parsePub(document.serialize());
		const ids = new Set(before.map((look) => (look as unknown[])[0]));
		const now = looks(after.pages[0]!.shapes.filter((shape) => ids.has(shape.id)));
		expect([...now].sort()).toEqual([...before].sort());
		expect(after.pages[0]!.shapes.some((shape) => shape.type === 'group')).toBe(false);
	});
});
