import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument, type XlsNewControlKind } from '../src/index.js';
import { bmpImage } from './helpers/images.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}
function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	const { revision, workbook } = document;
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect(document.revision).toBe(revision);
	expect(document.workbook).toEqual(workbook);
}
const cell = (document: XlsDocument, row: number, col: number, sheet = 0) =>
	document.workbook.sheets[sheet]!.cells.find((item) => item.row === row && item.col === col)?.value;
const storages = (document: XlsDocument): string[] =>
	document.entries.map((entry) => entry.name).filter((name) => name.startsWith('MBD'));

function form(): XlsDocument {
	const document = createXls({ sheets: ['Form', 'My list'] });
	['Red', 'Green', 'Blue'].forEach((value, row) => document.sheets[1]!.setCell(row, 0, value));
	return document;
}

describe('XLS form controls', () => {
	it('creates every kind and stores the values in the linked cells', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		const at = { row: 1, col: 1 };
		const button = sheet.insertControl('button', { ...at, text: 'Run', macro: 'Module1.Run', name: 'Go' });
		const check = sheet.insertControl('checkBox', { ...at, text: 'On', checked: true, linkedCell: 'H1' });
		const label = sheet.insertControl('label', { ...at, text: 'Label' });
		const spinner = sheet.insertControl('spinner', { ...at, min: 1, max: 9, step: 2, value: 5, linkedCell: "'My list'!C1" });
		const bar = sheet.insertControl('scrollBar', { ...at, horizontal: true, page: 20, value: 40, linkedCell: 'H2' });
		const list = sheet.insertControl('listBox', { ...at, listRange: "'My list'!A1:A3", value: 2, linkedCell: 'H3' });
		const several = sheet.insertControl('listBox', { ...at, items: ['a', 'bb', 'ccc'], selection: 'multiple', selected: [1, 3] });
		const drop = sheet.insertControl('dropDown', { ...at, listRange: "'My list'!A1:A3", value: 3, dropDownLines: 4, linkedCell: 'H4' });
		const box = sheet.insertControl('groupBox', { ...at, text: 'Box', shaded: true, enabled: false });
		expect(sheet.controls.map((item) => item.kind)).toEqual([
			'button', 'checkBox', 'label', 'spinner', 'scrollBar', 'listBox', 'listBox', 'dropDown', 'groupBox',
		]);
		expect(button.snapshot).toMatchObject({ name: 'Go', macro: 'Module1.Run', text: { text: 'Run', horizontal: 'center' } });
		expect(check.snapshot).toMatchObject({ checked: true, linkedCell: '$H$1', shaded: false });
		expect(label.text).toBe('Label');
		expect(spinner.snapshot).toMatchObject({ value: 5, min: 1, max: 9, step: 2, linkedCell: "'My list'!$C$1" });
		expect(bar.snapshot).toMatchObject({ value: 40, page: 20, horizontal: true });
		expect(Math.round(bar.bounds!.width)).toBe(96);
		expect(list.snapshot).toMatchObject({ value: 2, listRange: "'My list'!$A$1:$A$3", selection: 'single' });
		expect(several.snapshot).toMatchObject({ items: ['a', 'bb', 'ccc'], selection: 'multiple', selected: [1, 3] });
		expect(drop.snapshot).toMatchObject({ value: 3, dropDownLines: 4 });
		expect(box.snapshot).toMatchObject({ shaded: true, enabled: false });
		expect([0, 1, 2, 3].map((row) => cell(document, row, 7))).toEqual([true, 40, 2, 3]);
		expect(cell(document, 0, 2, 1)).toBe(5);
		expect(document.workbook.sheets[0]!.unsupported).toEqual([]);
		reopen(document);
	});

	it('changes, moves and removes controls', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		const list = sheet.insertControl('dropDown', { row: 1, col: 1, items: ['x', 'y'], value: 2 });
		const check = sheet.insertControl('checkBox', { row: 3, col: 1, linkedCell: 'H1' });
		list.set({ listRange: "'My list'!A1:A2", value: 1 });
		expect(list.snapshot).toMatchObject({ value: 1, listRange: "'My list'!$A$1:$A$2" });
		expect(list.snapshot.items).toBeUndefined();
		check.set({ checked: 'mixed', text: { text: 'Bold', horizontal: 'right' }, macro: 'Later' });
		expect(cell(document, 0, 7)).toEqual({ error: '#N/A' });
		check.set({ linkedCell: null, macro: null });
		expect(check.snapshot.linkedCell).toBeUndefined();
		expect(check.snapshot.macro).toBeUndefined();
		check.place({ row: 10, col: 2, width: 50, height: 20, name: 'Moved' });
		expect(check.snapshot).toMatchObject({ name: 'Moved', anchor: { from: { row: 10, col: 2 } } });
		check.order('back');
		expect(sheet.controls[0]!.id).toBe(check.id);
		reopen(document);
		check.remove();
		expect(sheet.controls.map((item) => item.id)).toEqual([list.id]);
		expect(() => check.kind).toThrow('control-not-found');
	});

	it('keeps option buttons in the groups their place gives them', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		const option = (row: number, col: number, more = {}) => sheet.insertControl('optionButton', { row, col, width: 60, ...more });
		sheet.insertControl('groupBox', { row: 0, col: 5, width: 150, height: 120 });
		const first = option(1, 0, { linkedCell: 'H1' });
		const second = option(2, 0, { checked: true });
		const third = option(3, 0);
		const inside = option(2, 5, { linkedCell: 'H2', checked: true });
		expect([first, second, third].map((item) => item.snapshot.linkedCell)).toEqual(['$H$1', '$H$1', '$H$1']);
		expect(cell(document, 0, 7)).toBe(2);
		third.set({ checked: true });
		expect([first, second, third, inside].map((item) => item.snapshot.checked)).toEqual([false, false, true, true]);
		expect(cell(document, 0, 7)).toBe(3);
		first.remove();
		expect(second.snapshot.linkedCell).toBe('$H$1');
		expect(cell(document, 0, 7)).toBe(2);
		second.place({ row: 4, col: 5 });
		expect(second.snapshot.linkedCell).toBe('$H$2');
		expect(cell(document, 0, 7)).toBe(1);
		expect(cell(document, 1, 7)).toBe(2);
		reopen(document);
	});

	it('follows sheet copies and renames, also with a password', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		sheet.insertControl('listBox', { row: 1, col: 1, listRange: "'My list'!A1:A3", linkedCell: 'Form!H1', value: 1 });
		sheet.insertControl('spinner', { row: 1, col: 4, linkedCell: "'My list'!B1", value: 4 });
		document.renameSheet(1, 'Colours');
		const copy = document.copySheet(0, 'Second');
		expect(copy.controls.map((item) => item.snapshot.linkedCell)).toEqual(['$H$1', 'Colours!$B$1']);
		expect(copy.controls[0]!.snapshot.listRange).toBe('Colours!$A$1:$A$3');
		document.removeSheet(document.sheets.findIndex((item) => item.name === 'Colours'));
		expect(copy.controls[0]!.snapshot.listRange).toContain('#REF!');
		const protectedFile = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(protectedFile.workbook).toEqual(document.workbook);
	});

	it('refuses settings a control does not have and leaves the file alone', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		const button = sheet.insertControl('button', { row: 1, col: 1 });
		const bar = sheet.insertControl('scrollBar', { row: 1, col: 3 });
		const list = sheet.insertControl('listBox', { row: 1, col: 5, items: ['a'] });
		refuses(document, () => button.set({ value: 1 }), 'control-has-no-such-setting');
		refuses(document, () => bar.set({ value: 500 }), 'invalid-control');
		refuses(document, () => bar.set({ min: 200 }), 'invalid-control');
		refuses(document, () => bar.set({ linkedCell: 'A1:B2' }), 'invalid-object-reference');
		refuses(document, () => list.set({ value: 2 }), 'invalid-control');
		refuses(document, () => list.set({ items: ['a'], listRange: 'A1:A2' }), 'invalid-control');
		refuses(document, () => button.set({ macro: 'not a name' }), 'invalid-macro-name');
		refuses(document, () => sheet.insertControl('slider' as XlsNewControlKind, { row: 0, col: 0 }), 'unknown-control-kind');
	});
});

describe('XLS controls of Excel', () => {
	const load = () => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-controls.xls', import.meta.url))));

	it('reads and changes them', () => {
		const document = load();
		const [sheet, , objects] = document.sheets;
		const control = (name: string) => sheet!.controls.find((item) => item.name === name)!;
		expect(sheet!.controls.map((item) => item.kind)).toEqual([
			'button', 'checkBox', 'optionButton', 'optionButton', 'groupBox', 'optionButton', 'label', 'spinner', 'scrollBar', 'listBox', 'dropDown',
		]);
		expect(control('two').snapshot).toMatchObject({ checked: true, linkedCell: '$J$4' });
		expect(control('spinner').snapshot).toMatchObject({ value: 7, min: 1, max: 50, step: 2, linkedCell: '$J$6' });
		expect(control('scroll').snapshot).toMatchObject({ value: 40, max: 200, page: 20, horizontal: true });
		expect(control('drop').snapshot).toMatchObject({ value: 4, dropDownLines: 3, listRange: "'List data'!$A$1:$A$4" });
		expect(objects!.oleObjects.map((item) => [item.kind, item.progId])).toEqual([
			['activeX', 'Forms.CheckBox.1'], ['activeX', 'Forms.ComboBox.1'], ['camera', undefined],
		]);
		expect(objects!.oleObjects[2]!.snapshot.formula).toBe('Form!$A$1:$B$3');
		refuses(document, () => objects!.oleObjects[0]!.replace({ data: Uint8Array.of(1), fileName: 'a' }), 'object');
		control('one').set({ checked: true });
		control('list').set({ value: 3 });
		control('inside').place({ row: 20, col: 0 });
		control('box').remove();
		expect(control('two').snapshot.checked).toBe(false);
		expect(control('inside').snapshot.linkedCell).toBe('$J$4');
		document.sheets[1]!.name = 'Colours';
		const copy = objects!.copy();
		expect(copy.oleObjects[1]!.snapshot.listRange).toBe('Colours!$A$1:$A$4');
		reopen(document);
	});
});

describe('damaged XLS controls and objects', () => {
	it('opens or refuses files with damaged object records', () => {
		const document = form();
		const sheet = document.sheets[0]!;
		sheet.insertControl('dropDown', { row: 1, col: 1, items: ['a', 'bb'], value: 1 });
		sheet.insertControl('optionButton', { row: 3, col: 1, linkedCell: 'H1' });
		sheet.insertOleObject({ row: 5, col: 1, data: Uint8Array.of(1), fileName: 'a', preview: bmpImage(4, 4) });
		const bytes = document.serialize();
		const starts = [...bytes.keys()].filter((at) => bytes[at] === 0x5d && bytes[at + 1] === 0 && bytes[at + 4] === 0x15 && bytes[at + 6] === 0x12);
		expect(starts).toHaveLength(3);
		for (const start of starts)
			for (let at = start + 4; at < start + 90; at += 3) {
				const damaged = new Uint8Array(bytes);
				damaged[at] = damaged[at]! ^ 0xff;
				let open: XlsDocument;
				try {
					open = parseXls(damaged);
				} catch (error) {
					expect((error as Error).name).toMatch(/Ole2|Xls/);
					continue;
				}
				for (const object of open.sheets[0]!.oleObjects) void object.file;
				for (const control of open.sheets[0]!.controls)
					try {
						control.remove();
					} catch (error) {
						expect((error as Error).name).toBe('UnsupportedOle2EditError');
					}
			}
	}, 30_000);
});

describe('XLS embedded objects', () => {
	const fixture = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));

	it('embeds, extracts, replaces and removes files', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const inner = createXls({ sheets: ['Inner'] });
		inner.sheets[0]!.setCell(0, 0, 'inside');
		const at = { row: 1, col: 1, preview: bmpImage(20, 10) };
		const book = sheet.insertOleObject({ ...at, data: inner.serialize(), name: 'Book' });
		const text = sheet.insertOleObject({ ...at, data: new TextEncoder().encode('hello'), fileName: 'note.txt', icon: true });
		const doc = sheet.insertOleObject({ ...at, data: fixture('doc/main-field.doc') });
		expect([book, text, doc].map((item) => [item.kind, item.progId, item.snapshot.icon])).toEqual([
			['embedded', 'Excel.Sheet.8', false],
			['embedded', 'Package', true],
			['embedded', 'Word.Document.8', false],
		]);
		expect(parseXls(book.file!.data).sheets[0]!.name).toBe('Inner');
		expect(text.file).toMatchObject({ type: 'file', name: 'note.txt', data: new TextEncoder().encode('hello') });
		expect(book.preview!.length).toBeGreaterThan(50);
		expect(sheet.pictures).toEqual([]);
		expect(document.workbook.sheets[0]!.unsupported).toEqual([]);
		inner.renameSheet(0, 'Other');
		book.replace({ data: inner.serialize(), preview: bmpImage(8, 8) });
		text.replace({ data: new TextEncoder().encode('bye'), fileName: 'b.txt' });
		expect(parseXls(book.file!.data).sheets[0]!.name).toBe('Other');
		expect(text.file).toMatchObject({ name: 'b.txt' });
		refuses(document, () => book.replace({ data: fixture('doc/main-field.doc') }), 'same application');
		const next = reopen(document);
		expect(next.sheets[0]!.oleObjects[0]!.file).toEqual(book.file);
		book.remove();
		expect(storages(document)).toHaveLength(2);
		expect(sheet.oleObjects).toHaveLength(2);
	});

	it('gives copies files of their own and drops the files of removed sheets and groups', () => {
		const document = createXls({ sheets: ['One', 'Two'] });
		const sheet = document.sheets[0]!;
		const at = { row: 1, col: 1, preview: bmpImage(20, 10) };
		const object = sheet.insertOleObject({ ...at, data: Uint8Array.of(1, 2, 3), fileName: 'a.bin' });
		const shape = sheet.insertShape('rectangle', { row: 8, col: 1 });
		const copy = document.copySheet(0);
		expect(storages(document)).toHaveLength(2);
		copy.oleObjects[0]!.replace({ data: Uint8Array.of(9) });
		expect(object.file!.data).toEqual(Uint8Array.of(1, 2, 3));
		const open = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(open.sheets.map((item) => item.oleObjects[0]?.file?.data.length)).toEqual([3, 1, undefined]);
		const group = sheet.groupShapes([object.id, shape.id]);
		expect(object.snapshot.groupId).toBe(group.id);
		group.remove();
		expect(storages(document)).toHaveLength(1);
		document.removeSheet(1);
		expect(storages(document)).toEqual([]);
	});
});
