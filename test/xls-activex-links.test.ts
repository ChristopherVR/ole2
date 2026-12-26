import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildCompoundFile, createXls, listCompoundFile, parseXls, readCompoundFileStream, type XlsActiveXType, type XlsDocument } from '../src/index.js';
import { bmpImage } from './helpers/images.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const native = () => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-controls.xls', import.meta.url))));
const preview = bmpImage(4, 3);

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
/** Streams of links and controls with their sizes. */
const parts = (document: XlsDocument) =>
	listCompoundFile(document.serialize())
		.nodes.filter(({ path, data }) => data && /^(LNK|Ctls)/.test(path[0]!))
		.map(({ path, data }) => ({ name: path[0]!, size: data!.length }));
const cell = (document: XlsDocument, row: number, col: number, sheet = 0) =>
	document.workbook.sheets[sheet]!.cells.find((item) => item.row === row && item.col === col)?.value;

describe('ActiveX controls of Microsoft Forms in XLS', () => {
	it('reads and changes controls that Excel wrote', () => {
		const document = native();
		const objects = () => document.sheets.find((sheet) => sheet.name === 'Objects')!.oleObjects;
		const [check, combo, camera] = objects();
		expect(check!.control).toMatchObject({ type: 'checkBox', caption: 'CheckBox1', enabled: true, locked: false, groupName: 'Objects' });
		expect(combo!.control).toMatchObject({ type: 'comboBox', text: '' });
		expect(camera!.control).toBeUndefined();
		check!.setControl({ caption: 'A longer caption than before', checked: true });
		combo!.setControl({ text: 'Green', linkedCell: 'C3' });
		expect(check!.control).toMatchObject({ caption: 'A longer caption than before', checked: true });
		expect(check!.snapshot.linkedCell).toBe('$A$1');
		expect(combo!.snapshot).toMatchObject({ linkedCell: '$C$3', listRange: "'List data'!$A$1:$A$4" });
		expect(combo!.control).toMatchObject({ text: 'Green' });
		combo!.setControl({ linkedCell: null, listRange: null });
		expect(combo!.snapshot.linkedCell ?? combo!.snapshot.listRange).toBeUndefined();
		refuses(document, () => camera!.setControl({ text: 'x' }), 'object-is-not-a-forms-control');
		reopen(document);
	});

	it('creates every type', () => {
		const document = createXls({ sheets: ['Form', 'Lists'] });
		const sheet = document.sheets[0]!;
		const types: XlsActiveXType[] = [
			'commandButton', 'label', 'textBox', 'checkBox', 'optionButton', 'toggleButton',
			'comboBox', 'listBox', 'spinButton', 'scrollBar', 'image',
		];
		types.forEach((type, index) => sheet.insertActiveX(type, { row: index * 5, col: 1 }));
		expect(sheet.oleObjects.map((item) => item.control?.type)).toEqual(types);
		expect(sheet.oleObjects.map((item) => item.kind)).toEqual(types.map(() => 'activeX'));
		expect(sheet.oleObjects[0]!.snapshot).toMatchObject({ name: 'CommandButton1', progId: 'Forms.CommandButton.1' });
		expect(sheet.insertActiveX('commandButton', { row: 60, col: 1 }).snapshot.name).toBe('CommandButton2');
		reopen(document);
	});

	it('stores the value in the linked cell', () => {
		const document = createXls({ sheets: ['Form', 'Lists'] });
		const sheet = document.sheets[0]!;
		const check = sheet.insertActiveX('checkBox', { row: 1, col: 1, caption: 'Done', checked: true, linkedCell: 'Lists!C4' });
		const bar = sheet.insertActiveX('scrollBar', { row: 3, col: 1, value: 7, max: 9, linkedCell: 'A3' });
		const list = sheet.insertActiveX('listBox', { row: 9, col: 1, listRange: 'Lists!A1:A3' });
		expect([cell(document, 3, 2, 1), cell(document, 2, 0)]).toEqual([true, 7]);
		check.setControl({ checked: false });
		bar.setControl({ value: 2 });
		expect([cell(document, 3, 2, 1), cell(document, 2, 0)]).toEqual([false, 2]);
		expect(list.snapshot.listRange).toBe('Lists!$A$1:$A$3');
		document.sheets[1]!.name = 'Choices';
		expect(list.snapshot.listRange).toBe('Choices!$A$1:$A$3');
		reopen(document);
	});

	it('copies and removes the data with the control, also in a protected file', () => {
		const document = createXls({ sheets: ['Form'] });
		const sheet = document.sheets[0]!;
		const first = sheet.insertActiveX('label', { row: 1, col: 1, caption: 'One' });
		sheet.insertActiveX('textBox', { row: 4, col: 1, text: 'Two' });
		const [before] = parts(document);
		sheet.copy();
		expect(parts(document)).toEqual([{ name: 'Ctls', size: before!.size * 2 }]);
		document.sheets[1]!.oleObjects[0]!.setControl({ caption: 'Another caption' });
		expect(first.control?.caption).toBe('One');
		first.remove();
		const opened = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.sheets.map((item) => item.oleObjects.map(({ control }) => control?.caption ?? control?.text))).toEqual([
			['Two'], ['Another caption', 'Two'],
		]);
		document.sheets[1]!.remove();
		sheet.oleObjects[0]!.remove();
		expect(parts(document)).toEqual([]);
		reopen(document);
	});

	it('refuses what a control cannot hold', () => {
		const document = createXls({ sheets: ['Form'] });
		const sheet = document.sheets[0]!;
		const at = { row: 1, col: 1 };
		refuses(document, () => sheet.insertActiveX('calendar' as XlsActiveXType, at), 'unknown-control-type');
		refuses(document, () => sheet.insertActiveX('label', { ...at, linkedCell: 'A1' }), 'control-has-no-linked-cell');
		refuses(document, () => sheet.insertActiveX('checkBox', { ...at, listRange: 'A1:A2' }), 'control-has-no-list');
		refuses(document, () => sheet.insertActiveX('checkBox', { ...at, min: 4 }), 'invalid-control-settings');
	});
});

describe('ActiveX controls of other libraries in XLS', () => {
	const at = { progId: 'Sample.Dial.1', classId: '{01234567-89AB-CDEF-0123-456789ABCDEF}', preview, row: 1, col: 1 };

	it('stores the state the caller passes', () => {
		const document = createXls({ sheets: ['One', 'Two'] });
		const sheet = document.sheets[0]!;
		const dial = sheet.insertCustomActiveX({ ...at, state: Uint8Array.of(1, 2, 3), licenceKey: 'key-ü', linkedCell: 'B2', width: 90, height: 60 });
		expect(dial.snapshot).toMatchObject({ kind: 'activeX', progId: 'Sample.Dial.1', name: 'Dial1', linkedCell: '$B$2' });
		expect(dial.activeXState).toEqual({ classId: at.classId, state: Uint8Array.of(1, 2, 3), kind: 'stream', licenceKey: 'key-ü' });
		// The class identifier comes first, its numbers little-endian.
		expect(Buffer.from(dial.file!.data!).toString('hex')).toBe('67452301ab89efcd0123456789abcdef010203');
		const check = sheet.insertActiveX('checkBox', { row: 9, col: 1, checked: true });
		dial.setActiveXState(Uint8Array.of(9));
		expect(dial.activeXState!.state).toEqual(Uint8Array.of(9));
		expect(check.control).toMatchObject({ checked: true });
		sheet.copy();
		dial.remove();
		expect(document.sheets[1]!.oleObjects[0]!.activeXState).toMatchObject({ state: Uint8Array.of(9), licenceKey: 'key-ü' });
		reopen(document);
	});

	it('keeps the state of a control of several streams in a storage', () => {
		const document = createXls();
		const file = (byte: number) => buildCompoundFile([{ path: ['f'], data: Uint8Array.of(byte) }, { path: ['i02'] }, { path: ['i02', 'o'], data: Uint8Array.of(byte, byte) }]);
		const frame = document.sheets[0]!.insertCustomActiveX({ ...at, state: file(1), kind: 'storage' });
		const contents = () => listCompoundFile(frame.activeXState!.state).nodes.filter(({ data }) => data).map(({ path, data }) => [path.join('/'), ...data!]);
		expect(frame.snapshot.storage).toBe('MBD00010001');
		expect(frame.activeXState).toMatchObject({ classId: at.classId, kind: 'storage' });
		expect(contents()).toEqual([['f', 1], ['i02/o', 1, 1]]);
		frame.setActiveXState(file(7));
		expect(contents()).toEqual([['f', 7], ['i02/o', 7, 7]]);
		reopen(document);
		frame.remove();
		expect(listCompoundFile(document.serialize()).nodes.some(({ path }) => path[0]!.startsWith('MBD'))).toBe(false);
	});

	it('refuses what cannot be a control', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const state = Uint8Array.of(1);
		refuses(document, () => sheet.insertCustomActiveX({ ...at, state, classId: 'dial' }), 'invalid-class-id');
		refuses(document, () => sheet.insertCustomActiveX({ ...at, state, progId: 'no name' }), 'invalid-class-name');
		refuses(document, () => sheet.insertCustomActiveX({ ...at, state, progId: 'Forms.CheckBox.1' }), 'control-is-a-forms-control');
		refuses(document, () => sheet.insertCustomActiveX({ ...at, state, kind: 'storage' }), 'invalid-control-settings');
		const file = sheet.insertOleObject({ data: state, fileName: 'a.bin', preview, row: 1, col: 1 });
		refuses(document, () => file.setActiveXState(state), 'object-is-not-an-activex-control');
	});
});

describe('Linked objects in XLS', () => {
	function linked() {
		const document = createXls({ sheets: ['Links', 'Other'] });
		const sheet = document.sheets[0]!;
		const book = sheet.insertOleObject({ path: 'C:/data/Prices.xlsx', preview, row: 1, col: 1 });
		const text = sheet.insertOleObject({ path: 'C:\\data\\Größe.txt', autoUpdate: true, icon: true, preview, row: 9, col: 1 });
		return { document, sheet, book, text };
	}

	it('links to files and reads the links again', () => {
		const { document, sheet } = linked();
		expect(sheet.oleObjects.map(({ snapshot }) => snapshot)).toMatchObject([
			{ kind: 'linked', progId: 'Excel.Sheet.12', path: 'C:\\data\\Prices.xlsx', autoUpdate: false, icon: false },
			{ kind: 'linked', progId: 'Package', path: 'C:\\data\\Größe.txt', autoUpdate: true, icon: true },
		]);
		expect(sheet.oleObjects[0]!.path).toBe('C:\\data\\Prices.xlsx');
		expect(parts(document).map(({ name }) => name)).toEqual(['LNK00010001', 'LNK00010002']);
		reopen(document);
	});

	it('changes one object and leaves its copy alone', () => {
		const { document, sheet, book, text } = linked();
		sheet.copy();
		expect(parts(document)).toHaveLength(2);
		book.replace({ path: 'C:\\data\\Report.docx' });
		text.replace({ autoUpdate: false });
		const paths = () => document.sheets.map((item) => item.oleObjects.map(({ snapshot }) => [snapshot.path, snapshot.autoUpdate]));
		expect(paths()).toEqual([
			[['C:\\data\\Report.docx', false], ['C:\\data\\Größe.txt', false]],
			[['C:\\data\\Prices.xlsx', false], ['C:\\data\\Größe.txt', true]],
			[],
		]);
		expect(book.snapshot.progId).toBe('Word.Document.12');
		expect(parts(document)).toHaveLength(4);
		// Now that each has a link of its own, a change needs no other one.
		book.replace({ path: 'C:\\data\\Final.docx' });
		expect(parts(document)).toHaveLength(4);
		reopen(document);
	});

	it('links to a part of a file', () => {
		const { document, sheet, book } = linked();
		const stream = (name: string) => readCompoundFileStream(document.serialize(), [name, '\u0001Ole'])!;
		const range = sheet.insertOleObject({ path: 'C:\\data\\Prices.xls', part: 'List!R1C1:R5C3', preview, row: 20, col: 1 });
		expect(range.snapshot).toMatchObject({ kind: 'linked', path: 'C:\\data\\Prices.xls', part: 'List!R1C1:R5C3' });
		// The moniker Windows makes of this file and item.
		const moniker = '0903000000000000c000000000000046020000000303000000000000c00000000000004600001300000043' +
			'3a5c646174615c5072696365732e786c7300ffffadde' + '00'.repeat(20) + '00000000' +
			'0403000000000000c0000000000000460200000021000f0000004c697374215231433' + '13a5235433300';
		expect(Buffer.from(stream('LNK00010003')).toString('hex').replace(/ffffadde(00){20}.*?0403/, `ffffadde${'00'.repeat(20)}000000000403`)).toContain(moniker);
		// The name of the part belongs to the old file.
		refuses(document, () => range.replace({ path: 'C:\\data\\Other.xls' }), 'object-is-linked-to-a-part-of-a-file');
		refuses(document, () => range.replace({ part: '' }), 'invalid-link-part');
		range.replace({ path: 'C:\\data\\Report.docx', part: 'Größe' });
		expect(range.snapshot).toMatchObject({ progId: 'Word.Document.12', path: 'C:\\data\\Report.docx', part: 'Größe' });
		range.replace({ part: null });
		expect(range.snapshot.part).toBeUndefined();
		book.replace({ part: 'List!R1C1' });
		expect(book.snapshot).toMatchObject({ path: 'C:\\data\\Prices.xlsx', part: 'List!R1C1' });
		expect(parts(document)).toHaveLength(3);
		reopen(document);
	});

	it('removes a link with its last object and keeps references to other workbooks', () => {
		const { document, sheet, book, text } = linked();
		sheet.copy();
		document.sheets[2]!.setCell(0, 0, 1);
		document.sheets[2]!.cell(0, 0).formula = '=Links!A1';
		book.remove();
		expect(parts(document)).toHaveLength(2);
		document.sheets[1]!.remove();
		expect(parts(document)).toHaveLength(1);
		expect(text.path).toBe('C:\\data\\Größe.txt');
		text.remove();
		expect(parts(document)).toEqual([]);
		// The getter gives the text of a formula without the equals sign, as everywhere.
		expect(document.sheets[1]!.cell(0, 0).formula).toBe('Links!A1');
		reopen(document);
	});

	it('shows a live picture of cells', () => {
		const { document, sheet } = linked();
		const camera = sheet.insertOleObject({ range: 'Other!A1:B3', preview, row: 20, col: 1 });
		expect(camera.snapshot).toMatchObject({ kind: 'camera', formula: 'Other!$A$1:$B$3' });
		camera.replace({ range: 'C1:C2' });
		expect(camera.snapshot.formula).toBe('$C$1:$C$2');
		refuses(document, () => camera.replace({ range: 'nowhere!A1' }), 'formula-unknown-sheet');
		refuses(document, () => sheet.oleObjects[0]!.replace({ range: 'A1' }), 'object-is-not-a-camera-picture');
		refuses(document, () => sheet.insertOleObject({ range: 'A1', path: 'a.txt', preview, row: 1, col: 1 }), 'object-is-linked-or-embedded');
		reopen(document);
	});

	it('refuses mixed or impossible input', () => {
		const { document, sheet, book } = linked();
		const at = { preview, row: 1, col: 1 };
		refuses(document, () => sheet.insertOleObject({ ...at, path: 'a.txt', data: Uint8Array.of(1) }), 'object-is-linked-or-embedded');
		refuses(document, () => sheet.insertOleObject({ ...at, data: Uint8Array.of(1), fileName: 'a.bin', autoUpdate: true }), 'object-is-linked-or-embedded');
		refuses(document, () => sheet.insertOleObject({ ...at, path: 'a?.txt' }), 'invalid-link-path');
		refuses(document, () => book.replace({ path: '' }), 'invalid-link-path');
		const embedded = sheet.insertOleObject({ ...at, data: Uint8Array.of(1), fileName: 'a.bin' });
		refuses(document, () => embedded.replace({ path: 'a.txt' }), 'object-is-not-linked');
	});
});
