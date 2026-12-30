import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVbaProject, createVbaForm, editVbaForm, readVbaForm, readVbaProject, VbaError, writeVbaProject, type VbaFormControl, type VbaProject } from '../src/index.js';

/** Written by Excel 16, with the settings that its designer reported. */
const project = (file = 'library-controls.bin'): VbaProject => readVbaProject(new Uint8Array(readFileSync(new URL(`./fixtures/vba/${file}`, import.meta.url))));
function* all(controls: readonly VbaFormControl[] = [], place = ''): Generator<VbaFormControl & { place: string }> {
	for (const control of controls) {
		yield { ...control, place };
		yield* all(control.controls, control.name);
	}
}
const controls = (from: VbaProject): Record<string, VbaFormControl & { place: string }> => Object.fromEntries([...all(readVbaForm(from, 'F')!.controls)].map((control) => [control.name, control]));

describe('controls of other libraries on a form', () => {
	it('reads what Excel wrote, also in frames and on pages', () => {
		const found = controls(project());
		expect(found['ProgressBar1']).toMatchObject({
			type: 'other', className: 'ProgressBar', place: 'Fr', height: 90, borderStyle: 'single', mousePointer: 'hourglass',
			settings: { min: 12.5, max: 40, orientation: 'vertical', scrolling: 'smooth', threeD: false },
		});
		expect(found['Slider1']).toMatchObject({
			place: 'Page2',
			settings: { min: -5, max: 77, value: 33, smallChange: 4, largeChange: 9, orientation: 'vertical', selectRange: true, tickStyle: 'both', tickFrequency: 6, textPosition: 'belowRight' },
		});
		expect(found['ListView1']).toMatchObject({
			enabled: false, fillColor: 'FFEEDD', textColor: 'highlight', mousePointer: 'sizeAll',
			settings: { view: 'report', arrange: 'top', labelEdit: 'manual', sortOrder: 'descending', labelWrap: false, hideSelection: false, gridLines: true, hoverSelection: true },
		});
		expect(found['TreeView1']!.settings).toEqual({
			dragMode: 'manual', dropMode: 'none', imageList: '', pathSeparator: '\\',
			threeD: true, lineStyle: 'rootLines', treeStyle: 'plusMinusText', labelEdit: 'manual', hideSelection: false, sorted: true, indentation: 14, checkBoxes: true, fullRowSelect: true, hotTracking: true, scroll: false, singleSelect: true,
		});
		expect(found['StatusBar1']!.settings).toMatchObject({ barStyle: 'simple', simpleText: 'Ready now', showTips: false });
		expect(found['Toolbar1']!.settings).toMatchObject({ showTips: false });
		expect(found['TabStrip1']!.settings).toMatchObject({ hotTracking: true, multiSelect: true });
		expect(found['ImageCombo1']).toMatchObject({ className: 'ImageCombo', fillColor: '102030' });
		expect(found['ImageList1']).toMatchObject({ className: 'ImageList', width: 27.01, settings: { images: [], imageWidth: 0 } });
		// RefEdit is a text box with a button.
		expect(found['RefEdit1']).toMatchObject({ className: 'RefEdit', place: 'Page2', width: 130, text: 'Sheet1!$A$1:$B$2', font: { name: 'Arial', size: 11, bold: true }, fillColor: 'FFFF00', locked: true });
	});

	it('changes them and moves them between frames, pages and the form', () => {
		const next = project();
		editVbaForm(next, 'F', (form) => {
			form.change('ProgressBar1', { width: 100, height: 12, enabled: false, settings: { min: 0, max: 7.25, orientation: 'horizontal' } });
			form.change('StatusBar1', { settings: { simpleText: 'A longer text than before', showTips: true } });
			form.change('ListView1', { textColor: '010203', settings: { view: 'list', sorted: false } });
			form.change('RefEdit1', { text: '$D$4', width: 90 });
			form.change('Slider1', { settings: { max: 20 } });
			form.move('ProgressBar1', 'Page1');
			form.move('RefEdit1', null);
			form.move('StatusBar1', 'Fr');
		});
		const found = controls(readVbaProject(writeVbaProject(next)));
		expect(found['ProgressBar1']).toMatchObject({ place: 'Page1', className: 'ProgressBar', width: 100.01, height: 11.99, enabled: false, settings: { min: 0, max: 7.25, orientation: 'horizontal', scrolling: 'smooth' } });
		expect(found['StatusBar1']).toMatchObject({ place: 'Fr', className: 'StatusBar', settings: { barStyle: 'simple', simpleText: 'A longer text than before', showTips: true } });
		expect(found['ListView1']).toMatchObject({ textColor: '010203', settings: { view: 'list', sorted: false, gridLines: true } });
		expect(found['RefEdit1']).toMatchObject({ place: '', className: 'RefEdit', text: '$D$4', width: 90, height: 20.01 });
		// The value follows the limits, like in the control.
		expect(found['Slider1']!.settings).toMatchObject({ max: 20, value: 20 });
		const kept = controls(project());
		for (const name of ['TreeView1', 'Toolbar1', 'TabStrip1', 'ImageCombo1', 'ImageList1', 'Mine', 'InFrame']) expect({ ...found[name], tabIndex: 0 }).toEqual({ ...kept[name], tabIndex: 0 });
	});

	it('adds RefEdit controls with the class and the reference that they need', () => {
		const next = createVbaProject({ host: 'excel' });
		createVbaForm(next, { name: 'F', controls: [
			{ type: 'refEdit', name: 'Area', left: 5, top: 5, text: '$A$1' },
			{ type: 'frame', name: 'Box', left: 5, top: 30, controls: [{ type: 'refEdit' }, { type: 'multiPage', controls: [{ type: 'page', controls: [{ type: 'refEdit', name: 'Deep' }] }] }] },
		] });
		const saved = readVbaProject(writeVbaProject(next));
		const found = controls(saved);
		for (const name of ['Area', 'RefEdit1', 'Deep']) expect(found[name]).toMatchObject({ type: 'other', className: 'RefEdit', classId: '{00024512-0000-0000-C000-000000000046}', width: 72 });
		expect(found['Area']!.text).toBe('$A$1');
		expect(saved.references.map(({ name }) => name)).toEqual(expect.arrayContaining(['MSForms', 'RefEdit']));
	});

	it('refuses settings that a control does not have, and leaves it as it was', () => {
		const wrong: [string, object][] = [
			['ProgressBar1', { settings: { view: 'list' } }], ['ProgressBar1', { settings: { min: 50 } }], ['ProgressBar1', { settings: { max: NaN } }], ['ProgressBar1', { settings: { orientation: 'auto' } }],
			['ProgressBar1', { text: 'x' }], ['ProgressBar1', { fillColor: 'FF0000' }], ['ProgressBar1', { settings: { enabled: true } }], ['ProgressBar1', { settings: null }], ['ProgressBar1', { font: { bold: true } }],
			['Slider1', { settings: { value: 1.5 } }], ['Slider1', { settings: { value: 78 } }], ['TreeView1', { settings: { sorted: 1 } }], ['TreeView1', { settings: { indentation: -1 } }],
			['StatusBar1', { settings: { simpleText: 'x'.repeat(256) } }], ['ImageList1', { enabled: true }], ['RefEdit1', { settings: { min: 1 } }],
		];
		const next = project();
		const before = JSON.stringify(controls(next));
		for (const [name, change] of wrong) expect(() => editVbaForm(next, 'F', (form) => form.change(name, change as never)), `${name} ${JSON.stringify(change)}`).toThrow(VbaError);
		expect(JSON.stringify(controls(next))).toBe(before);
	});

	it('reads damaged states without a crash', () => {
		const entries = project('library-contents.bin');
		const place = entries.preserved.findIndex(({ path }) => path.length === 2 && path[0] === 'F' && path[1] === 'o');
		let seed = 5;
		const random = (limit: number): number => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % limit;
		for (let round = 0; round < 200; round++) {
			const next = project('library-contents.bin');
			const data = next.preserved[place]!.data!.slice();
			for (let i = 0; i < 3; i++) data[random(data.length)] = random(256);
			next.preserved[place]!.data = data;
			try {
				controls(next);
			} catch (error) {
				expect(error).toBeInstanceOf(VbaError);
			}
		}
	});
});
