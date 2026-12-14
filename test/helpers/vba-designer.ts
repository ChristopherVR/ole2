import {
	createVbaProject,
	createVbaModule,
	writeVbaProject,
	encodeVbaText,
	encryptVbaData,
	readVbaProtection,
} from '../../src/vba.js';

export const frame =
	'VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Welcome\r\n' +
	'   Caption = "Café ""Report"""\r\n   ShowModal = 0   \u0027False\r\n   ClientWidth = 3600\r\nEnd\r\n';
export const u16 = (n: number) => [n & 255, (n >>> 8) & 255];
export const u32 = (n: number) => [...u16(n), ...u16(n >>> 16)];
const pad = (bytes: number[]) => [...bytes, ...Array<number>((4 - (bytes.length % 4)) % 4).fill(0)];
export const record = (major: number, bytes: number[]) => [
	0,
	major,
	...u16(bytes.length),
	...bytes,
];
export const count = (s: string) => u32(0x80000000 + s.length);
export const chars = (s: string) => pad(Array.from(s, (c) => c.charCodeAt(0)));
const size = [...u32(2540), ...u32(635)];
const textProps = record(2, [...u32(1), ...count('Arial'), ...chars('Arial')]);
export const label = [
	...record(2, [
		...u32(0x2c),
		...u32(0x800019),
		...u32(4),
		...u16(0x540d),
		...u16(0x524d),
		...size,
	]),
	...textProps,
];
const button = [
	...record(2, [...u32(0x28), ...count('Go!'), ...chars('Go!'), ...size]),
	...textProps,
];
const textbox = [
	...record(2, [...u32(0x80400100), ...u32(0), ...count('Renée'), ...size, ...chars('Renée')]),
	...textProps,
];
const check = [
	...record(2, [
		...u32(0x80c00140),
		...u32(0),
		4,
		0,
		0,
		0,
		...count('1'),
		...count('Ready'),
		...size,
		...chars('1'),
		...chars('Ready'),
	]),
	...textProps,
];
export const demo = [
	{ name: 'Prompt', cls: 21, data: label },
	{ name: 'Entry', cls: 23, data: textbox },
	{ name: 'Confirmed', cls: 26, data: check },
	{ name: 'Submit', cls: 17, data: button },
];
export const font = [
	0x03,
	0x52,
	0xe3,
	0x0b,
	0x91,
	0x8f,
	0xce,
	0x11,
	0x9d,
	0xe3,
	0,
	0xaa,
	0,
	0x4b,
	0xb8,
	0x51,
	1,
	...u16(0),
	0,
	...u16(400),
	...u32(120000),
	5,
	65,
	114,
	105,
	97,
	108,
];

export function streams(
	controls: readonly { name: string; cls: number; data: readonly number[] }[] = demo,
	hideCheckbox = true,
) {
	const sites = controls.flatMap(({ name, cls, data }, index) =>
		record(0, [
			...u32(0x1f5),
			...count(name),
			...u32(index + 1),
			...u32(hideCheckbox && index === 2 ? 0x31 : 0x33),
			...u32(data.length),
			...u16(index),
			...u16(cls),
			...chars(name),
			...u32(635),
			...u32(1270 * index),
		]),
	);
	const depth =
		controls.length === 1 ? [0, 1, 0, 0] : controls.length ? [0, 128 + controls.length, 1, 0] : [];
	const f = [
		...record(4, [
			...u32(0x100440),
			...u32(0x4004),
			...u16(0xffff),
			0,
			0,
			...u32(7620),
			...u32(6350),
		]),
		...font,
		...u16(0),
		...u32(controls.length),
		...u32(depth.length + sites.length),
		...depth,
		...sites,
		...record(2, u32(0)),
	];
	return { f: Uint8Array.from(f), o: Uint8Array.from(controls.flatMap((c) => c.data)), frame };
}

// Serialize a designer with the real codec. No Office process,
// control registry, installed fonts or external references are involved.
export function fixture(
	input = streams(),
	locked = false,
) {
	const name = 'Welcome';
	const project = createVbaProject({ host: 'excel' });
	project.modules.push({
		...createVbaModule({ kind: 'class', name, code: '' }),
		kind: 'designer',
	});
	project.preserved.push(
		{ path: [name] },
		{ path: [name, 'f'], data: input.f },
		{ path: [name, 'o'], data: input.o },
		{ path: [name, '\u0003VBFrame'], data: encodeVbaText(input.frame, 1252) },
	);
	if (locked) {
		const { cmg, dpb } = project.protection;
		const gc = encryptVbaData(Uint8Array.of(0), project.projectId, 0x30);
		project.protection = readVbaProtection(cmg, dpb, gc);
	}
	return writeVbaProject(project);
}
