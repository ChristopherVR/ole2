/**
 * A VBA project assembled by hand from [MS-OVBA] record layouts, independent
 * of the package's VBA writer: literal dir records, a module stream with a
 * non-empty performance cache before its source, and a Shift_JIS code page.
 */
import { compressVbaContainer } from '../../src/vba-compression.js';
import { buildCompoundFile, type CompoundFileNode } from '../../src/ole2-tree-write.js';

const u16 = (value: number) => [value & 0xff, (value >> 8) & 0xff];
const u32 = (value: number) => [value & 0xff, (value >> 8) & 0xff, (value >> 16) & 0xff, (value >>> 24) & 0xff];
const ascii = (text: string) => [...text].map(char => char.charCodeAt(0));
const wide = (text: string) => [...text].flatMap(char => u16(char.charCodeAt(0)));
const rec = (id: number, data: number[]) => [...u16(id), ...u32(data.length), ...data];

export interface SyntheticOptions {
	moduleCount?: number;
	references?: number;
	/** Bytes inserted into the dir stream before PROJECTMODULES. */
	beforeModules?: number[];
	/** Replace the PROJECTMODULES count. */
	declaredModules?: number;
	textOffset?: number;
	codePage?: number;
	/** Module source bytes (default SJIS_SOURCE). */
	source?: number[];
	/** Replace the PROJECTwm stream. */
	projectWm?: number[];
	dirOverride?: number[];
	projectText?: string;
}

/** Shift_JIS source: an apostrophe comment holding U+65E5 U+672C. */
export const SJIS_SOURCE = [...ascii('Attribute VB_Name = "Mod0"\r\n\' '), 0x93, 0xfa, 0x96, 0x7b, ...ascii('\r\nSub Run()\r\nEnd Sub\r\n')];
export const SJIS_TEXT = 'Attribute VB_Name = "Mod0"\r\n\' \u65e5\u672c\r\nSub Run()\r\nEnd Sub\r\n';
export const CACHE = [0xde, 0xad, 0xbe, 0xef, 0x00, 0x11, 0x22, 0x33];

export function syntheticDir(options: SyntheticOptions = {}): number[] {
	const moduleCount = options.moduleCount ?? 1;
	const references: number[] = [];
	for (let index = 0; index < (options.references ?? 1); index++) {
		const libid = ascii('*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation');
		references.push(...rec(0x0016, ascii('stdole')), ...rec(0x003e, wide('stdole')));
		references.push(...u16(0x000d), ...u32(4 + libid.length + 6), ...u32(libid.length), ...libid, ...u32(0), ...u16(0));
	}
	const modules: number[] = [];
	for (let index = 0; index < moduleCount; index++) {
		const name = `Mod${index}`;
		modules.push(...rec(0x0019, ascii(name)), ...rec(0x001a, ascii(name)), ...rec(0x0032, wide(name)));
		modules.push(...rec(0x001c, []), ...rec(0x0048, []), ...rec(0x0031, u32(options.textOffset ?? CACHE.length)));
		modules.push(...rec(0x001e, u32(0)), ...rec(0x002c, u16(0xffff)), ...u16(0x0021), ...u32(0), ...u16(0x002b), ...u32(0));
	}
	return [
		...rec(0x0001, u32(1)), ...rec(0x0002, u32(0x411)), ...rec(0x0014, u32(0x409)), ...rec(0x0003, u16(options.codePage ?? 932)),
		...rec(0x0004, ascii('Synth')), ...rec(0x0005, ascii('Doc')), ...rec(0x0040, wide('Doc')),
		...rec(0x0006, []), ...rec(0x003d, []), ...rec(0x0007, u32(5)), ...rec(0x0008, u32(0)),
		...u16(0x0009), ...u32(4), ...u32(0x1234), ...u16(7),
		...rec(0x000c, ascii('DEBUG = 1')), ...rec(0x003c, wide('DEBUG = 1')),
		...references,
		...(options.beforeModules ?? []),
		...rec(0x000f, u16(options.declaredModules ?? moduleCount)), ...rec(0x0013, u16(0xffff)),
		...modules,
		...u16(0x0010), ...u32(0),
	];
}

export function syntheticProject(options: SyntheticOptions = {}): Uint8Array {
	const moduleCount = options.moduleCount ?? 1;
	const items = Array.from({ length: moduleCount }, (_, index) => `Module=Mod${index}\r\n`).join('');
	const text = options.projectText ??
		`ID="{917DED54-440B-4FD1-A5C1-74ACF261E600}"\r\n${items}Name="Synth"\r\nHelpContextID="5"\r\nDescription="Doc"\r\n` +
		'CMG="0705D8E3D8EDDBF1DBF1DBF1DBF1"\r\nDPB="0E0CD1ECDFF4E7F5E7F5E7"\r\nGC="1517CAF1D6F9D7F9D706"\r\n\r\n' +
		'[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\nMod0=0, 0, 0, 0, C\r\n';
	const nodes: CompoundFileNode[] = [
		{ path: ['PROJECT'], data: Uint8Array.from(ascii(text)) },
		{ path: ['VBA', 'dir'], data: compressVbaContainer(Uint8Array.from(options.dirOverride ?? syntheticDir(options))) },
		{ path: ['VBA', '_VBA_PROJECT'], data: Uint8Array.of(0xcc, 0x61, 0xb5, 0x00, 0x00, 0x03, 0x00) },
		{ path: ['VBA', '__SRP_0'], data: Uint8Array.of(1, 2, 3) },
		{ path: ['VBA', 'Extra'], data: Uint8Array.of(9, 9) },
		...(options.projectWm ? [{ path: ['PROJECTwm'], data: Uint8Array.from(options.projectWm) }] : []),
	];
	for (let index = 0; index < moduleCount; index++) {
		nodes.push({ path: ['VBA', `Mod${index}`], data: Uint8Array.from([...CACHE, ...compressVbaContainer(Uint8Array.from(options.source ?? SJIS_SOURCE))]) });
	}
	return buildCompoundFile(nodes);
}
