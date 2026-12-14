import { readVbaProject, readVbaUserForm, writeVbaProject, isVbaProjectUnchanged } from '../src/vba.js';
import { it, expect } from 'vitest';
import { vbaFixture } from './helpers/vba-fixtures.js';
import {
	fixture,
	streams,
	frame,
	u32,
	record,
	count,
	chars,
	label,
	demo,
	font,
} from './helpers/vba-designer.js';

const load = readVbaProject;

it('reads the empty modal form saved by desktop Excel without changing the project', () => {
	const input = vbaFixture('excel-vbaProject.bin');
	const project = readVbaProject(input);
	const design = readVbaUserForm(project, 'UserForm1');
	expect(design).toMatchObject({ caption: 'UserForm1', showModal: true, controls: [] });
	expect(design?.width).toBeCloseTo(229, 1);
	expect(design?.height).toBeCloseTo(152, 1);
	expect(writeVbaProject(project)).toEqual(input);
});

it('reads built-in form sites in storage order with client geometry in points', () => {
	const bytes = fixture(),
		project = load(bytes);
	expect(readVbaUserForm(project, 'welcome')).toEqual({
		name: 'Welcome',
		caption: 'Café "Report"',
		showModal: false,
		width: 216,
		height: 180,
		controls: [
			{
				name: 'Prompt',
				kind: 'Label',
				caption: '名前',
				visible: true,
				enabled: false,
				tabIndex: 0,
				left: 18,
				top: 0,
				width: 72,
				height: 18,
			},
			{
				name: 'Entry',
				kind: 'TextBox',
				value: 'Renée',
				visible: true,
				enabled: true,
				tabIndex: 1,
				left: 18,
				top: 36,
				width: 72,
				height: 18,
			},
			{
				name: 'Confirmed',
				kind: 'CheckBox',
				caption: 'Ready',
				value: true,
				visible: false,
				enabled: true,
				tabIndex: 2,
				left: 18,
				top: 72,
				width: 72,
				height: 18,
			},
			{
				name: 'Submit',
				kind: 'CommandButton',
				caption: 'Go!',
				visible: true,
				enabled: true,
				tabIndex: 3,
				left: 18,
				top: 108,
				width: 72,
				height: 18,
			},
		],
	});
	expect(isVbaProjectUnchanged(project)).toBe(true);
	expect(writeVbaProject(project)).toEqual(bytes);
	expect(readVbaUserForm(project, 'ThisWorkbook')).toBeUndefined();
	expect(readVbaUserForm(project, 'Unknown')).toBeUndefined();
});

it('returns no data from locked projects', () => {
	const bytes = fixture(streams(), true);
	const project = load(bytes);
	expect(project.protection.locked).toBe(true);
	expect(readVbaUserForm(project, 'Welcome')).toBeUndefined();
	expect(writeVbaProject(project)).toEqual(bytes);
});

it('uses file format defaults and a single-site depth without a run count', () => {
	const input = streams([demo[3]!]);
	input.frame = frame.replace(/   ShowModal.*\r\n/, '');
	expect(readVbaUserForm(load(fixture(input)), 'Welcome')).toMatchObject({
		showModal: true,
		controls: [{ name: 'Submit', caption: 'Go!' }],
	});
});

it('reads an empty form with the no-class-table flag and an embedded caption', () => {
	const input = streams([]);
	input.frame = frame.replace(/   Caption.*\r\n/, '');
	input.f = Uint8Array.from([
		...record(4, [...u32(0x80040), ...u32(0x8004), ...count('Demo'), ...chars('Demo')]),
		...u32(0),
		...u32(0),
	]);
	expect(readVbaUserForm(load(fixture(input)), 'Welcome')).toMatchObject({
		caption: 'Demo',
		width: 180,
		controls: [],
	});
});

it.each([
	['custom control', { ...demo[0]!, cls: 0x8000 }],
	['container', { ...demo[0]!, cls: 14 }],
	['duplicate name', { ...demo[0]!, name: 'eNtrY' }],
	['reserved control', { ...demo[0]!, name: 'Hide' }],
	['invalid name', { ...demo[0]!, name: '1invalid' }],
	['oversize name', { ...demo[0]!, name: 'a'.repeat(41) }],
	['truncated object', { ...demo[0]!, data: label.slice(0, -1) }],
	['trailing bytes', { ...demo[0]!, data: [...label, 0] }],
] as const)('refuses the whole form for %s', (_, first) => {
	const bytes = fixture(streams([first, demo[1]!]));
	const project = load(bytes);
	expect(readVbaUserForm(project, 'Welcome')).toBeUndefined();
	expect(writeVbaProject(project)).toEqual(bytes);
});

it.each([
	'depth',
	'zero run',
	'count',
	'size',
	'site length',
	'control source',
	'password',
	'overflow',
	'unknown class',
	'malformed frame',
	'truncation',
	'oversize',
] as const)('refuses %s', (problem) => {
	const data = streams();
	const count = 24 + font.length + 2;
	const depth = count + 8;
	const site = depth + 4;
	switch (problem) {
		case 'depth':
			data.f[depth] = 1;
			break;
		case 'zero run':
			data.f[depth + 1] = 128;
			break;
		case 'count':
			data.f[count] = 129;
			break;
		case 'size':
			data.f[count + 4] = 0;
			break;
		case 'site length':
			data.f[site + 2] = 255;
			break;
		case 'control source':
			data.f[site + 5] = 0x21;
			break;
		case 'password':
			data.o[label.length + 5] = 3;
			break;
		case 'overflow':
			data.o.set(u32(0xffffffff), 12);
			break;
		case 'unknown class':
			data.frame = frame.replace('C62A', '0000');
			break;
		case 'malformed frame':
			data.frame = frame.replace('VERSION 5.00', 'VERSION 6.00');
			break;
		case 'truncation':
			data.f = data.f.slice(0, -2);
			break;
		case 'oversize':
			data.o = new Uint8Array(1024 * 1024);
			break;
	}
	expect(readVbaUserForm(load(fixture(data)), 'Welcome')).toBeUndefined();
});
