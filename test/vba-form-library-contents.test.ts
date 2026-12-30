import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVbaForm, readVbaForm, readVbaProject, VbaError, writeVbaProject, type VbaFormControl, type VbaFormControlChange, type VbaProject } from '../src/index.js';
import { libraryClass, readLibraryState } from '../src/vba-form-library.js';
import { readFormTree, type FormParent } from '../src/vba-form-tree.js';

/** Written by Excel 16. The values below are those that its designer reported for the controls. */
const project = (file = 'library-contents.bin'): VbaProject => readVbaProject(new Uint8Array(readFileSync(new URL(`./fixtures/vba/${file}`, import.meta.url))));
const flat = (list: readonly VbaFormControl[] = []): VbaFormControl[] => list.flatMap((control) => [control, ...flat(control.controls)]);
const controls = (from: VbaProject): Record<string, VbaFormControl> => Object.fromEntries(flat(readVbaForm(from, 'F')!.controls).map((control) => [control.name, control]));
const saved = (from: VbaProject): VbaProject => readVbaProject(writeVbaProject(from));
const change = (from: VbaProject, changes: Readonly<Record<string, VbaFormControlChange>>): void => editVbaForm(from, 'F', (form) => Object.entries(changes).forEach(([name, item]) => form.change(name, item)));

/** A bitmap of 24 bits in one colour. */
function bitmap(width: number, height: number, fill = 0x40): Uint8Array {
	const row = (width * 3 + 3) & ~3;
	const file = new Uint8Array(54 + row * height).fill(fill, 54);
	const view = new DataView(file.buffer);
	file.set([0x42, 0x4d]);
	for (const [at, value] of [[2, file.length], [10, 54], [14, 40], [18, width], [22, height], [34, row * height]] as const) view.setUint32(at, value, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	return file;
}
const icon = (type: number): Uint8Array => {
	const file = new Uint8Array(22 + 40 + 64 + 4);
	file.set([0, 0, type, 0, 1, 0, 1, 1]);
	return file;
};
const GIF = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 7, 0, 5, 0, 0, 0, 0, 0x3b]);

describe('what the common controls hold on a form', () => {
	it('reads tabs, panels, buttons, columns and images of Excel', () => {
		const found = controls(project());
		expect(found['TabStrip1']).toMatchObject({
			font: { name: 'Arial', size: 12, bold: true, italic: true, underline: false },
			settings: {
				imageList: 'ImageList1', placement: 'bottom', tabStyle: 'buttons', tabWidthStyle: 'fixed', tabFixedWidth: 50, tabFixedHeight: 20.01, separators: true, multiRow: false,
				tabs: [{ caption: 'First \u3042', key: '', tag: '', tip: '', image: 'red' }, { caption: 'Second', key: 'k2', tag: 't2', tip: 'Tip \u00e9', image: 2 }],
			},
		});
		const bar = found['StatusBar1']!;
		expect(bar.mousePointer).toBe('custom');
		expect(bar.mouseIcon).toHaveLength(766);
		expect(bar.settings).toMatchObject({ barStyle: 'simple', simpleText: 'Ready now' });
		expect(bar.settings!.panels!.map(({ picture, ...panel }) => ({ ...panel, picture: picture?.length }))).toEqual([
			{ text: 'Page 1', key: 'page', tag: '', tip: '', style: 'text', align: 'left', bevel: 'inset', enabled: true, autoSize: 'spring', visible: true, width: 72, minWidth: 72, picture: 90 },
			{ text: '', key: '', tag: '', tip: 'Caps', style: 'capsLock', align: 'center', bevel: 'raised', enabled: true, autoSize: 'fixed', visible: true, width: 72, minWidth: 72, picture: undefined },
			{ text: '', key: 'clock', tag: '', tip: '', style: 'time', align: 'left', bevel: 'inset', enabled: true, autoSize: 'fixed', visible: false, width: 60.01, minWidth: 40, picture: undefined },
		]);
		expect(found['Toolbar1']!.settings).toMatchObject({
			imageList: 'ImageList1', hotImageList: 'ImageList1', disabledImageList: '', helpFile: 'help.chm', helpContextId: 12, flat: true, buttonText: 'right',
			buttons: [
				{ caption: 'New', key: 'new', description: 'Makes one', tip: 'New', image: 1, style: 'default', menus: [] },
				{ caption: '', style: 'placeholder', width: 33 },
				{ caption: 'More', key: 'more', tag: 'x', image: 'red', style: 'dropDown', menus: [{ text: 'One', key: 'm1', enabled: true }, { text: 'Two', key: '', enabled: false, visible: true }] },
				{ caption: 'Bold', style: 'check', pressed: true, mixed: false },
			],
		});
		expect(found['ListView1']!.picture).toHaveLength(90);
		expect(found['ListView1']!.settings).toMatchObject({
			headerIconList: 'ImageList1', smallIconList: 'ImageList1', iconList: '', sortKey: 1, pictureAlign: 'tile', opaqueText: true,
			columns: [{ text: 'Name \u00e9', key: 'n', tag: '', width: 100.01, align: 'left' }, { text: 'Size', key: '', tag: 'bytes', width: 40.51, align: 'right', image: 'red' }],
		});
		expect(found['ImageList1']!.settings).toMatchObject({ imageWidth: 4, imageHeight: 3, maskColor: 'FF00FF', useMaskColor: true, images: [{ key: 'red', tag: '' }, { key: '', tag: 'second' }] });
		expect(found['ImageCombo1']).toMatchObject({ text: 'Pick', locked: true, settings: { itemIndent: 2, imageList: 'ImageList1' } });
		expect(found['TreeView1']!.settings).toMatchObject({ pathSeparator: '/', imageList: 'ImageList1' });
	});

	it('writes every state again as it was', () => {
		for (const file of ['library-contents.bin', 'library-controls.bin']) {
			const from = project(file);
			const states = (tree: FormParent): [string, Uint8Array][] => tree.sites.flatMap((site) => (site.parent ? states(site.parent) : libraryClass(tree, site) ? [[String(site.values.get('name')), site.state!] as [string, Uint8Array]] : []));
			const before = states(readFormTree(from.preserved, ['F']));
			const found = controls(from);
			// Setting what is there already goes through the whole codec.
			change(from, {
				TabStrip1: { settings: { imageList: found['TabStrip1']!.settings!.imageList! } }, StatusBar1: { settings: { simpleText: found['StatusBar1']!.settings!.simpleText! } },
				Toolbar1: { settings: { helpFile: found['Toolbar1']!.settings!.helpFile! } }, ListView1: { settings: { iconList: found['ListView1']!.settings!.iconList! } },
				TreeView1: { settings: { imageList: found['TreeView1']!.settings!.imageList! } }, ImageCombo1: { text: found['ImageCombo1']!.text! },
			});
			expect(states(readFormTree(from.preserved, ['F']))).toEqual(before);
		}
	});

	it('writes contents that it reads the same', () => {
		const next = project('library-controls.bin');
		const picture = bitmap(5, 4);
		const columns = [{ text: 'A', width: 36 }, { text: 'B \u20ac', key: 'Key', tag: '\u3042', align: 'center', image: 3 }] as const;
		const buttons = [{ caption: 'One', image: 'gif' }, { style: 'separator' }, { style: 'dropDown', tip: 'T', menus: [{ text: 'M', key: 'm' }, { visible: false }] }, { style: 'buttonGroup', pressed: true, mixed: true }] as const;
		const panels = [{ text: 'P', align: 'right', picture }, { style: 'date', width: 90, minWidth: 72 }, { style: 'numLock', visible: false }] as const;
		change(next, {
			ImageList1: { fillColor: '010203', settings: { images: [{ picture }, { key: 'gif', tag: 't', picture: GIF }, { picture: icon(1) }] } },
			TabStrip1: { font: { bold: true }, mouseIcon: icon(2), settings: { imageList: 'imagelist1', placement: 'left', tabs: [{ caption: 'x', image: 'gif' }, {}] } },
			StatusBar1: { settings: { panels } },
			Toolbar1: { settings: { imageList: 'ImageList1', helpFile: 'h', threeD: false, buttons } },
			ListView1: { picture, font: { name: 'Courier New', size: 9 }, settings: { headerIconList: 'ImageList1', columns, sortKey: 1, dragMode: 'automatic', dropMode: 'manual' } },
			ImageCombo1: { text: '', locked: true, settings: { itemIndent: 3 } },
			TreeView1: { settings: { pathSeparator: '::', imageList: 'ImageList1' } },
			Slider1: { settings: { selectionStart: 5, selectionLength: 6 } },
		});
		const found = controls(saved(next));
		expect(found['ImageList1']).toMatchObject({ fillColor: '010203', settings: { imageWidth: 5, imageHeight: 4, images: [{ picture }, { key: 'gif', tag: 't', picture: GIF }, { picture: icon(1) }] } });
		expect(found['TabStrip1']).toMatchObject({ font: { name: 'Tahoma', size: 8.25, bold: true }, mousePointer: 'custom', mouseIcon: icon(2), settings: { multiRow: true, hotTracking: true, tabs: [{ caption: 'x', image: 'gif' }, { caption: '' }] } });
		expect(found['StatusBar1']!.settings).toMatchObject({ barStyle: 'simple', simpleText: 'Ready now', panels: [...panels] });
		expect(found['Toolbar1']!.settings).toMatchObject({ helpFile: 'h', threeD: false, buttons: [...buttons] });
		expect(found['ListView1']).toMatchObject({ picture, font: { name: 'Courier New', size: 9 }, settings: { columns: [...columns], sortKey: 1, dragMode: 'automatic', dropMode: 'manual', gridLines: true } });
		expect(found['ImageCombo1']).toMatchObject({ text: '', locked: true, settings: { itemIndent: 3 } });
		expect(found['TreeView1']!.settings).toMatchObject({ pathSeparator: '::', imageList: 'ImageList1' });
		expect(found['Slider1']!.settings).toMatchObject({ selectionStart: 5, selectionLength: 6 });

		change(next, {
			TabStrip1: { font: null, mouseIcon: null, settings: { imageList: '', tabs: [] } }, StatusBar1: { settings: { panels: [] } }, ListView1: { picture: null, settings: { sortKey: 0, columns: [], headerIconList: '' } },
			TreeView1: { settings: { pathSeparator: '\\', imageList: '' } }, Toolbar1: { settings: { buttons: [], imageList: '', helpFile: '' } }, ImageList1: { settings: { images: [] } }, ImageCombo1: { text: 'ImageCombo1', locked: false },
		});
		const empty = controls(saved(next));
		expect(empty['TabStrip1']).not.toHaveProperty('font');
		expect(empty['TabStrip1']).toMatchObject({ mousePointer: 'default', settings: { tabs: [] } });
		expect(empty['TabStrip1']).not.toHaveProperty('mouseIcon');
		expect(empty['ListView1']).not.toHaveProperty('picture');
		expect(empty['ImageList1']!.settings).toMatchObject({ imageWidth: 0, imageHeight: 0, images: [] });
		const first = controls(project('library-controls.bin'));
		for (const name of ['TreeView1']) expect(empty[name]).toEqual(first[name]);
	});

	it('lets controls follow a new name of their image list', () => {
		const next = project();
		change(next, { ImageList1: { name: 'Pictures' } });
		const found = controls(saved(next));
		for (const name of ['TabStrip1', 'Toolbar1', 'ImageCombo1', 'TreeView1']) expect(found[name]!.settings!.imageList).toBe('Pictures');
		expect(found['Toolbar1']!.settings).toMatchObject({ hotImageList: 'Pictures', disabledImageList: '' });
		expect(found['ListView1']!.settings).toMatchObject({ headerIconList: 'Pictures', smallIconList: 'Pictures', iconList: '' });
	});

	it('refuses what the controls refuse', () => {
		const picture = bitmap(2, 2);
		const tabs = (...list: object[]): object => ({ settings: { tabs: list } });
		const wrong: [string, object][] = [
			...['5', ' 5', '-3', '1.5', '1e3', '&H1', '$5', '(5)', '5-', '1,5'].map((key): [string, object] => ['TabStrip1', tabs({ key })]),
			['TabStrip1', tabs({ key: 'a' }, { key: 'a' })], ['TabStrip1', tabs({ image: 3 })], ['TabStrip1', tabs({ image: 'blue' })], ['TabStrip1', tabs({ image: -1 })], ['TabStrip1', tabs({ visible: true })], ['TabStrip1', { settings: { tabs: {} } }],
			['TabStrip1', { settings: { imageList: 'TreeView1' } }], ['TabStrip1', { settings: { imageList: '' } }], ['TabStrip1', { settings: { tabFixedWidth: 1000 } }], ['TabStrip1', { settings: { threeD: true } }],
			['StatusBar1', { settings: { panels: Array(17).fill({}) } }], ['StatusBar1', { settings: { panels: [{ width: 0 }] } }], ['StatusBar1', { settings: { panels: [{ style: 'clock' }] } }], ['StatusBar1', { settings: { panels: [{ picture: picture.subarray(0, 20) }] } }],
			['Toolbar1', { settings: { buttons: Array(256).fill({}) } }], ['Toolbar1', { settings: { buttons: [{ style: 'separator', pressed: true }] } }], ['Toolbar1', { settings: { buttons: [{ menus: [{ key: '1' }] }] } }], ['Toolbar1', { font: { bold: true } }],
			['ListView1', { settings: { columns: [{ align: 'right' }], sortKey: 0 } }], ['ListView1', { settings: { sortKey: 2 } }], ['ListView1', { settings: { columns: [{ text: '\u3042' }], sortKey: 0 } }],
			['ImageList1', { settings: { images: [{ key: 'a' }] } }], ['ImageList1', { settings: { images: [{ picture: Uint8Array.of(1, 2, 3) }] } }], ['ImageList1', { picture }], ['TreeView1', { settings: { pathSeparator: '' } }], ['TreeView1', { mouseIcon: picture }],
		];
		const next = project();
		const before = controls(next);
		for (const [name, item] of wrong) expect(() => change(next, { [name]: item }), `${name} ${JSON.stringify(item).slice(0, 100)}`).toThrow(VbaError);
		expect(controls(next)).toEqual(before);
		// Upper and lower case differ, and a key can start with a number.
		change(next, { TabStrip1: tabs({ key: 'a' }, { key: 'A' }, { key: '5a' }) as VbaFormControlChange });
	});

	it('reads the 16 bits of a pressed button, not what the control leaves behind them', () => {
		const next = project();
		const { data } = next.preserved.find(({ path }) => path.length === 2 && path[0] === 'F' && path[1] === 'o')!;
		const text = Uint8Array.from([...'Bold'].flatMap((char) => [char.charCodeAt(0), 0]));
		const at = data!.findIndex((_, i) => text.every((byte, k) => data![i + k] === byte)) - 16;
		expect([...data!.subarray(at, at + 4)]).toEqual([1, 0, 0, 0x80]); // As Excel wrote it.
		const pressed = (): boolean => controls(next)['Toolbar1']!.settings!.buttons![3]!.pressed;
		data!.set([1, 0, 0x64, 0x47], at);
		expect(pressed()).toBe(true);
		data!.set([0, 0, 0x64, 0x47], at);
		expect(pressed()).toBe(false);
	});

	it('leaves contents of an unknown form alone', () => {
		const next = project();
		const place = next.preserved.findIndex(({ path }) => path.length === 2 && path[0] === 'F' && path[1] === 'o');
		const data = next.preserved[place]!.data!.slice();
		const text = Uint8Array.from([...'Second'].flatMap((char) => [char.charCodeAt(0), 0]));
		const at = data.findIndex((_, i) => text.every((byte, k) => data[i + k] === byte));
		data[at - 8] = 0x80 | data[at - 8]!; // A text of a kind that no control has.
		next.preserved[place]!.data = data;
		expect(controls(next)['TabStrip1']!.settings).not.toHaveProperty('tabs');
		change(next, { TabStrip1: { settings: { multiRow: true } } });
		expect(controls(next)['TabStrip1']!.settings).toMatchObject({ multiRow: true, placement: 'bottom' });
		expect(() => change(next, { TabStrip1: { settings: { tabs: [] } } })).toThrow(/not known/);
		expect(readLibraryState('TabStrip', new Uint8Array(8))).toEqual({});
	});
});
