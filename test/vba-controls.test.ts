import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createPpt, createVbaModule, createVbaProject, createXls, parsePpt, parseXls, readVbaProject, type VbaProject } from '../src/index.js';
import { controlClass } from '../src/vba-control-libraries.js';
import { renumberControlLines, syncControlLines } from '../src/vba-control-lines.js';

const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const lines = (project: VbaProject | undefined, module: string): string[] =>
	[...(project?.modules.find(({ name }) => name === module)?.source ?? '').matchAll(/^Attribute VB_Control = "(.*)"\r\n/gm)].map((match) => match[1]!);
const libraries = (project: VbaProject | undefined): string[] => (project?.references ?? []).flatMap((item) => (item.kind === 'control' ? [item.name ?? ''] : []));
const bounds = (y: number) => ({ x: 100, y, width: 1000, height: 300 });

describe('controls of documents as members of their modules', () => {
	it('names the controls of sheets, whether they or the project come first', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.insertActiveX('checkBox', { row: 1, col: 1 });
		sheet.insertActiveX('commandButton', { row: 5, col: 1 });
		document.vba.create();
		expect(lines(document.vba.read(), 'Sheet1')).toEqual(['CheckBox1, 1, 0, MSForms, CheckBox', 'CommandButton1, 2, 1, MSForms, CommandButton']);
		expect(libraries(document.vba.read())).toEqual(['MSForms']);
		document.vba.setCode('Sheet1', 'Private Sub CheckBox1_Click()\nEnd Sub');
		sheet.insertActiveX('listBox', { row: 9, col: 1 });
		// The lines are hidden, like in the editor.
		expect(document.vba.code('Sheet1')).toBe('Private Sub CheckBox1_Click()\r\nEnd Sub\r\n');
		expect(lines(document.vba.read(), 'Sheet1')[2]).toBe('ListBox1, 3, 2, MSForms, ListBox');

		// Copies have controls of the same numbers; a removed control loses its line, which Excel would report as an error.
		sheet.copy('Copy');
		sheet.oleObjects[0]!.remove();
		const next = parseXls(document.serialize()).vba.read();
		expect(lines(next, 'Sheet1').map((line) => line.split(',')[0])).toEqual(['CommandButton1', 'ListBox1']);
		expect(lines(next, 'Sheet2').map((line) => line.split(',')[0])).toEqual(['CheckBox1', 'CommandButton1', 'ListBox1']);
		expect(libraries(next)).toEqual(['MSForms']);
	});

	it('keeps the names that Excel gave the controls of a workbook', () => {
		const document = parseXls(file('xls/workbook-controls.xls'));
		const read = (): VbaProject => readVbaProject(document.serialize(), { storagePath: ['_VBA_PROJECT_CUR'] });
		const before = read().modules.map(({ source }) => source);
		expect(before.join('').match(/VB_Control/g)!.length).toBeGreaterThan(0);
		document.vba.addModule({ name: 'Another' });
		expect(read().modules.slice(0, before.length).map(({ source }) => source)).toEqual(before);
	});

	it('names the controls of slides and of their copies', () => {
		const document = createPpt();
		const slide = document.slides[0] ?? document.addSlide();
		slide.addControl({ type: 'checkBox', caption: 'A', bounds: bounds(100) });
		document.vba.create();
		slide.addControl({ type: 'toggleButton', caption: 'B', bounds: bounds(500), name: 'My button' });
		expect(lines(document.vba.read(), 'Slide1')).toEqual(['CheckBox1, 1, 0, MSForms, CheckBox', 'Mybutton, 2, 1, MSForms, ToggleButton']);
		// The first control of a slide gives it a module.
		document.addSlide().addControl({ type: 'spinButton', bounds: bounds(100) });
		expect(lines(document.vba.read(), 'Slide2')).toEqual(['SpinButton1, 3, 0, MSForms, SpinButton']);
		document.slides[0]!.duplicate();
		const copied = parsePpt(document.serialize());
		expect(lines(copied.vba.read(), 'Slide3')).toEqual(['CheckBox1, 4, 0, MSForms, CheckBox', 'Mybutton, 5, 1, MSForms, ToggleButton']);
		copied.slides[0]!.shapes.find(({ object }) => object)!.delete();
		expect(lines(copied.vba.read(), 'Slide1')).toEqual(['Mybutton, 2, 1, MSForms, ToggleButton']);
		// Other edits leave the project alone.
		const bytes = parsePpt(copied.serialize());
		const before = JSON.stringify(bytes.vba.read());
		bytes.slides[0]!.addTextBox({ text: 'text', bounds: bounds(900) });
		expect(JSON.stringify(bytes.vba.read())).toBe(before);
	});

	it('finds names that code can use, and leaves controls of unknown libraries out', () => {
		const project = createVbaProject({ host: 'excel' });
		const module = createVbaModule({ kind: 'document', name: 'Sheet9', base: '0{00020820-0000-0000-C000-000000000046}' });
		module.source += 'Attribute VB_Control = "Old, 4, 7, MSForms, Label"\r\nAttribute VB_Control = ", 5, 2, MSForms, Label"\r\nAttribute VB_Control = "Gone, 6, 3, MSForms, Label"\r\nSub A()\r\nEnd Sub\r\n';
		const controls = [
			{ id: 4, name: 'Other name', progId: 'Forms.Label.1' },
			{ id: 5, name: '1st', progId: 'Forms.Label.1' },
			{ id: 7, name: 'old', progId: 'Forms.TextBox.1' },
			{ id: 8, name: 'Kästchen 1', progId: 'Forms.CheckBox.1' },
			{ id: 9, progId: 'MSComctlLib.ProgCtrl.2' },
			{ id: 10, name: 'Player', progId: 'WMPlayer.OCX.7' },
		];
		expect(syncControlLines(project, module, controls)).toBe(true);
		project.modules.push(module);
		expect(lines(project, 'Sheet9')).toEqual([
			'Old, 4, 7, MSForms, Label', 'Label1, 5, 8, MSForms, Label', 'old2, 7, 9, MSForms, TextBox', 'Kästchen1, 8, 10, MSForms, CheckBox', 'ProgressBar1, 9, 11, MSComctlLib, ProgressBar',
		]);
		expect(module.source.endsWith('ProgressBar"\r\nSub A()\r\nEnd Sub\r\n')).toBe(true);
		expect(libraries(project)).toEqual(['MSForms', 'MSComctlLib']);
		expect(syncControlLines(project, module, controls)).toBe(false);
		renumberControlLines(module, new Map([[4, 5], [5, 40]]));
		expect(lines(project, 'Sheet9').slice(0, 2)).toEqual(['Old, 5, 7, MSForms, Label', 'Label1, 40, 8, MSForms, Label']);
		expect(controlClass('RefEdit.Ctrl')?.className).toBe('RefEdit');
		for (const id of [undefined, '', 'Forms', 'Forms.HTML:Text.1', 'MSComctlLib.Other.2']) expect(controlClass(id)).toBeUndefined();
	});
});
