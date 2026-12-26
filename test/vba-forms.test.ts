import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-document.js';
import { readFormTree, writeFormTree } from '../src/vba-form-tree.js';
import { createVbaForm, createVbaProject, editVbaForm, readVbaForm, readVbaUserForm, VbaError, type VbaFormControl, type VbaNewFormControl } from '../src/vba.js';
import type { XlsDocument } from '../src/xls-document.js';

const FILE = new Uint8Array(readFileSync(new URL('./fixtures/vba/model-forms.xls', import.meta.url)));
const open = (): XlsDocument => parseOle2(FILE) as unknown as XlsDocument;
const again = (book: XlsDocument): XlsDocument => parseOle2(book.getBytes()) as unknown as XlsDocument;
const all = (controls: readonly VbaFormControl[]): VbaFormControl[] => controls.flatMap((item) => [item, ...all(item.controls ?? [])]);
const find = (book: XlsDocument, name: string, form = 'MainForm'): VbaFormControl => all(book.vba.form(form)!.controls).find((item) => item.name === name)!;
/** A bitmap of one pixel. */
const BITMAP = (() => {
	const bytes = new Uint8Array(58);
	const view = new DataView(bytes.buffer);
	bytes.set([0x42, 0x4d]);
	for (const [at, value] of [[2, 58], [10, 54], [14, 40], [18, 1], [22, 1], [34, 4]] as const) view.setUint32(at, value, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	bytes.set([0, 0, 255], 54);
	return bytes;
})();

describe('forms that Office wrote', () => {
	it('reads the form and its settings', () => {
		expect(open().vba.form('MainForm')).toMatchObject({
			name: 'MainForm', caption: 'Main "form"', fillColor: '332211', tag: 'form tag', cycle: 'currentForm', showModal: false,
			startUpPosition: 'centerScreen', scrollBars: 'both', scrollHeight: 500, helpContextId: 77, enabled: true, zoom: 100,
		});
		expect(open().vba.form('EmptyForm')).toMatchObject({ name: 'EmptyForm', controls: [] });
		expect(open().vba.form('Module1')).toBeUndefined();
		// The older reader knows forms without frames and pages only.
		expect(readVbaUserForm(open().vba.read()!, 'MainForm')).toBeUndefined();
		expect(readVbaUserForm(open().vba.read()!, 'EmptyForm')).toMatchObject({ name: 'EmptyForm', controls: [] });
	});

	it('reads every kind of control', () => {
		const book = open();
		expect(all(book.vba.form('MainForm')!.controls).map(({ type, name }) => `${type} ${name}`)).toEqual([
			'label title', 'textBox entry', 'comboBox combo', 'listBox list', 'checkBox check', 'optionButton choice', 'toggleButton toggle', 'commandButton okButton',
			'tabStrip tabs', 'scrollBar scroll', 'spinButton spin', 'image picture', 'frame outer', 'commandButton inFrame', 'frame inner', 'optionButton deep',
			'multiPage multi', 'page Page1', 'textBox onPage1', 'page Page2', 'page ThirdPage', 'checkBox onPage3',
		]);
		expect(find(book, 'title')).toMatchObject({ caption: 'A label', tag: 'tg', tip: 'tip', textColor: 'FF0000', font: { name: 'Arial', size: 12, bold: true } });
		expect(find(book, 'entry')).toMatchObject({ text: 'Typed', multiLine: true, scrollBars: 'vertical', maxLength: 9 });
		expect(find(book, 'combo')).toMatchObject({ dropDownList: true, listRows: 4, columnCount: 3, boundColumn: 2 });
		expect(find(book, 'combo').columnWidths!.map((width) => width && Math.round(width))).toEqual([20, undefined, 40]);
		expect(find(book, 'list')).toMatchObject({ multiSelect: 'extended', listStyle: 'option', rowSource: 'Sheet1!A1:B3' });
		expect(find(book, 'check')).toMatchObject({ caption: 'Check', checked: true, accelerator: 'k' });
		expect(find(book, 'okButton')).toMatchObject({ default: true, cancel: false, accelerator: 'o' });
		expect(find(book, 'tabs').tabs!.map(({ name, caption, tip }) => [name, caption, tip])).toEqual([['Tab1', 'First tab', ''], ['Tab2', 'Tab2', 'tab tip'], ['Named', 'Third', '']]);
		expect(find(book, 'scroll')).toMatchObject({ min: 5, max: 50, value: 20, smallChange: 2, largeChange: 7 });
		expect(find(book, 'multi').controls!.map(({ caption }) => caption)).toEqual(['Page1', 'Page2', 'Third']);
	});

	it('writes the storages of a form as they were, but for bytes that mean nothing', () => {
		const project = open().vba.read()!;
		const tree = readFormTree(project.preserved, ['MainForm']);
		const written = writeFormTree(tree, ['MainForm']);
		expect(readVbaForm({ ...project, preserved: [...project.preserved.filter(({ path }) => path.at(-1) === '\u0003VBFrame'), ...written] }, 'MainForm')).toEqual(readVbaForm(project, 'MainForm'));
		for (const { path, data } of written) expect(project.preserved.find((entry) => entry.path.join('/') === path.join('/'))?.data?.length).toBe(data?.length);
	});
});

describe('changing a form', () => {
	it('changes only what it is told to', () => {
		const book = open();
		const before = book.vba.form('MainForm')!;
		book.vba.editForm('MainForm', (form) => {
			form.set({ caption: 'Größe', fillColor: 'buttonFace', width: 500 });
			form.change('deep', { caption: 'Deeper ✓', left: 10 });
			form.change('okButton', { name: 'closeButton', font: { size: 14, italic: true }, picture: BITMAP });
			form.change('combo', { columnWidths: [30, 60, undefined] });
		});
		const next = again(book);
		const form = next.vba.form('MainForm')!;
		expect(form).toMatchObject({ caption: 'Größe', fillColor: 'buttonFace' });
		expect(form.width).toBeCloseTo(500, 1);
		expect(find(next, 'deep')).toMatchObject({ caption: 'Deeper ✓' });
		expect(find(next, 'closeButton')).toMatchObject({ caption: 'OK', default: true, font: { italic: true, bold: false }, picture: BITMAP });
		expect(find(next, 'closeButton').font!.size).toBeCloseTo(14, 0);
		const untouched = (controls: readonly VbaFormControl[]): VbaFormControl[] => all(controls).filter(({ type }) => !['frame', 'commandButton', 'comboBox'].includes(type)).filter(({ name }) => name !== 'deep');
		expect(untouched(form.controls)).toEqual(untouched(before.controls));
		expect(next.vba.code('MainForm')).toContain('okButton_Click');
	});

	it('adds, moves and removes controls, frames and pages', () => {
		const book = open();
		book.vba.editForm('MainForm', (form) => {
			form.add({ type: 'page', name: 'Fourth', caption: 'New', controls: [{ type: 'label', caption: 'On it' }] }, 'multi');
			form.remove('Page2');
			form.move('inFrame', 'Fourth');
			form.move('inner', null);
			form.remove('outer');
			form.remove('tabs');
		});
		const next = again(book);
		const form = next.vba.form('MainForm')!;
		expect(find(next, 'multi').controls!.map(({ name }) => name)).toEqual(['Page1', 'ThirdPage', 'Fourth']);
		expect(find(next, 'Fourth').controls!.map(({ name }) => name)).toEqual(['Label1', 'inFrame']);
		expect(form.controls.at(-1)).toMatchObject({ name: 'inner', controls: [{ name: 'deep' }] });
		expect(all(form.controls).some(({ name }) => name === 'outer' || name === 'tabs')).toBe(false);
		expect(form.controls.map(({ tabIndex }) => tabIndex).toSorted((a, b) => a - b)).toEqual(form.controls.map((_, index) => index));
	});

	it('stores nothing when it refuses', () => {
		const book = open();
		const before = book.getBytes();
		const refused = (change: Parameters<XlsDocument['vba']['editForm']>[1], reason = 'vba-invalid-form'): void => expect(() => book.vba.editForm('MainForm', change)).toThrow(reason);
		refused((form) => form.change('missing', {}));
		refused((form) => form.change('title', { name: 'ENTRY' }));
		refused((form) => form.change('title', { name: 'a b' }));
		refused((form) => form.change('title', { width: Number.NaN }));
		refused((form) => form.change('title', { textColor: 'red' }));
		refused((form) => form.change('title', { listRows: 3 }));
		refused((form) => form.change('okButton', { picture: Uint8Array.of(1, 2, 3) }));
		refused((form) => form.add({ type: 'page' }));
		refused((form) => form.add({ type: 'label' }, 'title'));
		refused((form) => form.move('outer', 'inner'));
		// Office keeps the title of a form, unlike that of a control, in the code page of the project.
		refused((form) => form.set({ caption: '✓' }), 'vba-unencodable-text');
		expect(() => book.vba.editForm('Module1', () => undefined)).toThrow('vba-not-a-form');
		expect(book.getBytes()).toEqual(before);
	});

	it('gives up on a form with damaged storages', () => {
		const project = open().vba.read()!;
		for (const stream of ['f', 'o']) {
			for (const cut of [0, 3, 9, 40]) {
				const damaged = { ...project, preserved: project.preserved.map((entry) => (entry.path.join('/') === `MainForm/${stream}` ? { ...entry, data: entry.data!.slice(0, cut) } : entry)) };
				expect(() => readVbaForm(damaged, 'MainForm')).toThrow(VbaError);
			}
		}
		// Any single byte may be wrong: the reader either copes or refuses.
		const target = project.preserved.find(({ path }) => path.join('/') === 'MainForm/f')!;
		for (let at = 0; at < target.data!.length; at += 3) {
			const data = target.data!.slice();
			data[at] = data[at]! ^ 0xff;
			try {
				readVbaForm({ ...project, preserved: project.preserved.map((entry) => (entry === target ? { ...entry, data } : entry)) }, 'MainForm');
			} catch (error) {
				expect(error).toBeInstanceOf(VbaError);
			}
		}
	});
});

describe('new forms', () => {
	const kinds = ['label', 'textBox', 'comboBox', 'listBox', 'checkBox', 'optionButton', 'toggleButton', 'commandButton', 'scrollBar', 'spinButton', 'image'] as const;
	const controls: VbaNewFormControl[] = [
		...kinds.map((type, index) => ({ type, left: 10, top: 20 * index, width: 60, height: 18 })),
		{ type: 'tabStrip', tabs: [{ caption: 'One' }, { caption: 'Two', name: 'second' }], selected: 1 },
		{ type: 'frame', caption: 'Group', font: { name: 'Arial', size: 10 }, controls: [{ type: 'frame', name: 'nested', controls: [{ type: 'multiPage', controls: [{ type: 'page' }, { type: 'page', controls: [{ type: 'textBox', name: 'innermost', text: 'Hi' }] }] }] }] },
	];

	it.each(['model-forms.xls', 'model-word.doc', 'model-slides.ppt', 'model-drawing.vsd'])('are stored in %s', (name) => {
		const document = parseOle2(new Uint8Array(readFileSync(new URL(`./fixtures/vba/${name}`, import.meta.url)))) as unknown as XlsDocument;
		document.vba.addForm({ name: 'NewForm', caption: 'New', width: 300, height: 200, picture: BITMAP, controls, code: 'Private Sub UserForm_Click()\nEnd Sub' });
		const { vba } = again(document);
		const form = vba.form('NewForm')!;
		expect(form).toMatchObject({ caption: 'New', picture: BITMAP });
		expect(form.controls.map(({ type }) => type)).toEqual([...kinds, 'tabStrip', 'frame']);
		expect(new Set(all(form.controls).map((item) => item.name)).size).toBe(all(form.controls).length);
		expect(all(form.controls).find((item) => item.name === 'innermost')).toMatchObject({ text: 'Hi', font: { name: 'Arial' } });
		expect(vba.code('NewForm')).toBe('Private Sub UserForm_Click()\r\nEnd Sub\r\n');
		expect(vba.read()!.references.some((reference) => reference.name === 'MSForms')).toBe(true);
		expect(() => vba.addForm({ name: 'newform' })).toThrow('vba-module-exists');
	});

	it('refuses frames in frames without end', () => {
		const book = open();
		let control: VbaNewFormControl = { type: 'label' };
		for (let depth = 0; depth < 40; depth++) control = { type: 'frame', controls: [control] };
		expect(() => book.vba.addForm({ name: 'Deep', controls: [control] })).toThrow('vba-');
	});

	it('have no designer in a project without them', () => {
		expect(readVbaForm(createVbaProject({ host: 'excel' }), 'UserForm1')).toBeUndefined();
	});

	it('selects the first tab of a new strip, and marks fonts with a style like Office', () => {
		const project = createVbaProject({ host: 'excel' });
		createVbaForm(project, { name: 'Look', controls: [
			{ type: 'tabStrip', name: 'Strip', tabs: [{ caption: 'One' }, { caption: 'Two' }] }, { type: 'tabStrip', name: 'Empty', tabs: [] },
			{ type: 'label', name: 'Slanted', caption: 'x', font: { italic: true } },
		] });
		const { controls } = readVbaForm(project, 'Look')!;
		expect(controls.map(({ selected }) => selected)).toEqual([0, -1, undefined]);
		// fAutoColor and fItalic: a form without the first is drawn a little differently by Excel 16.
		const states = project.preserved.find(({ path }) => path.join('/') === 'Look/o')!.data!;
		expect(Buffer.from(states).includes(Buffer.from([2, 0, 0, 0x40]))).toBe(true);
	});

	it('lets a single border and an effect replace each other, like Office', () => {
		const project = createVbaProject({ host: 'excel' });
		createVbaForm(project, { name: 'Look', controls: [
			{ type: 'frame', name: 'Box', borderStyle: 'single' }, { type: 'textBox', name: 'Text', borderStyle: 'single' }, { type: 'image', name: 'Raised', effect: 'raised' },
			{ type: 'label', name: 'Both', borderStyle: 'single', effect: 'etched' }, { type: 'checkBox', name: 'Third', tripleState: true },
		] });
		const look = () => Object.fromEntries(readVbaForm(project, 'Look')!.controls.map(({ name, borderStyle, effect }) => [name, [borderStyle, effect]]));
		expect(look()).toEqual({ Box: ['single', 'flat'], Text: ['single', 'flat'], Raised: ['none', 'raised'], Both: ['single', 'etched'], Third: [undefined, 'sunken'] });
		expect(readVbaForm(project, 'Look')!.controls.at(-1)!.tripleState).toBe(true);
		editVbaForm(project, 'Look', (form) => { form.change('Text', { effect: 'sunken' }); form.change('Box', { fillColor: 'FFFFFF' }); form.change('Third', { tripleState: false }); });
		expect(look()).toMatchObject({ Box: ['single', 'flat'], Text: ['none', 'sunken'] });
		expect(readVbaForm(project, 'Look')!.controls.at(-1)!.tripleState).toBe(false);
	});
});
