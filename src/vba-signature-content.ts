/**
 * What the digital signature of a macro project signs: the "normalized data"
 * of [MS-OVBA] 2.4.2, made from the stored bytes of the project.
 *
 * @module vba-signature-content
 */

import { upperCfbName } from './utils/cfb-name.js';
import { compareDirEntryNames } from './ole2-parser-write-helpers.js';
import { concatArrays } from './utils/ooxml-crypto-primitives.js';
import { decodeVbaText } from './vba-codepage.js';
import { decompressVbaContainer } from './vba-compression.js';
import { VbaError, type VbaBudget } from './vba-limits.js';
import type { VbaPreservedEntry } from './vba-model.js';
import { vbaStreamIndex } from './vba-storage.js';

const latin1 = (bytes: Uint8Array): string => Array.from(bytes, (byte) => String.fromCharCode(byte)).join('');
const ascii = (text: string): Uint8Array => Uint8Array.from(text, (char) => char.charCodeAt(0));
const number = (bytes: Uint8Array, at: number, size: 2 | 4): number => {
	if (at + size > bytes.length) throw new VbaError('malformed-dir', 'The dir stream of the project ends too soon');
	let value = 0;
	for (let i = size - 1; i >= 0; i--) value = value * 256 + bytes[at + i]!;
	return value;
};

/** Record ids of the `dir` stream ([MS-OVBA] 2.3.4.2). */
const ID = {
	sysKind: 0x01, lcid: 0x02, codePage: 0x03, name: 0x04, docString: 0x05, helpFile: 0x06, helpContext: 0x07, libFlags: 0x08, version: 0x09, constants: 0x0c,
	registered: 0x0d, project: 0x0e, modules: 0x0f, end: 0x10, cookie: 0x13, lcidInvoke: 0x14, referenceName: 0x16, moduleName: 0x19, streamName: 0x1a, stream2: 0x32,
	procedural: 0x21, other: 0x22, readOnly: 0x25, private: 0x28, moduleEnd: 0x2b, control: 0x2f, extended: 0x30, offset: 0x31, original: 0x33,
	unicodeConstants: 0x3c, unicodeHelpFile: 0x3d, unicodeName: 0x3e, unicodeDocString: 0x40, unicodeModuleName: 0x47, compatVersion: 0x4a,
} as const;
/** Records with a reserved number in place of a size. */
const WITHOUT_DATA: ReadonlySet<number> = new Set([ID.end, ID.procedural, ID.other, ID.readOnly, ID.private, ID.moduleEnd]);

interface DirRecord {
	readonly id: number;
	/** The record as it is stored. */
	readonly all: Uint8Array;
	readonly data: Uint8Array;
}
function dirRecords(dir: Uint8Array): DirRecord[] {
	const records: DirRecord[] = [];
	for (let at = 0; at < dir.length; ) {
		const id = number(dir, at, 2);
		const stored = number(dir, at + 2, 4);
		const size = WITHOUT_DATA.has(id) ? 0 : id === ID.version ? 6 : stored;
		if (size > dir.length - at - 6) throw new VbaError('malformed-dir', 'A record of the dir stream is longer than the stream');
		records.push({ id, all: dir.subarray(at, at + 6 + size), data: dir.subarray(at + 6, at + 6 + size) });
		at += 6 + size;
		if (id === ID.end) break;
	}
	return records;
}

/** A project as the hashes see it. */
export interface VbaSignedStorage {
	readonly records: readonly DirRecord[];
	readonly entries: readonly VbaPreservedEntry[];
	stream(path: readonly string[]): Uint8Array;
	/** Source of the module with this stream, in the bytes of its code page. */
	source(name: Uint8Array, offset: number): Uint8Array;
}

/** Prepare the entries of a project storage. */
export function signedStorage(entries: readonly VbaPreservedEntry[], budget: VbaBudget): VbaSignedStorage {
	const find = vbaStreamIndex(entries);
	const stream = (path: readonly string[]): Uint8Array => {
		const data = find(path);
		if (!data) throw new VbaError('missing-stream', `VBA project has no ${path.join('/')} stream`);
		return data;
	};
	const inflate = (data: Uint8Array, what: string): Uint8Array => {
		const out = decompressVbaContainer(data, { maxBytes: Math.min(budget.limits.maxStreamBytes, budget.remaining) });
		budget.charge(out.length, what);
		return out;
	};
	const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true });
	return {
		records: dirRecords(inflate(stream(['VBA', 'dir']), 'VBA/dir')),
		entries,
		stream,
		source: (name, offset) => {
			const path = ['VBA', utf16.decode(name)];
			return inflate(stream(path).subarray(offset), path.join('/'));
		},
	};
}

interface ModuleRecords {
	readonly all: readonly DirRecord[];
	readonly source: Uint8Array;
}
function modulesOf(storage: VbaSignedStorage): ModuleRecords[] {
	const { records } = storage;
	const result: ModuleRecords[] = [];
	let from = records.findIndex(({ id }) => id === ID.moduleName);
	for (let at = from; at >= 0 && at < records.length; at++) {
		if (records[at]!.id !== ID.moduleEnd) continue;
		const all = records.slice(from, at + 1);
		const name = all.find(({ id }) => id === ID.stream2)?.data;
		const offset = all.find(({ id }) => id === ID.offset)?.data;
		if (!name || !offset) throw new VbaError('malformed-dir', 'A module of the dir stream has no stream');
		result.push({ all, source: storage.source(name, number(offset, 0, 4)) });
		from = at + 1;
	}
	return result;
}

/** Lines of a source, without their breaks. */
function linesOf(text: Uint8Array): Uint8Array[] {
	const lines: Uint8Array[] = [];
	let from = 0;
	for (let at = 0; at < text.length; at++) {
		if (text[at] !== 0x0d && text[at] !== 0x0a) continue;
		lines.push(text.subarray(from, at));
		if (text[at] === 0x0d && text[at + 1] === 0x0a) at++;
		from = at + 1;
	}
	lines.push(text.subarray(from));
	return lines;
}
const starts = (line: Uint8Array, text: string): boolean => latin1(line.subarray(0, text.length)).toLowerCase() === text;
const upToZero = (bytes: Uint8Array): Uint8Array => {
	const end = bytes.indexOf(0);
	return end < 0 ? bytes : bytes.subarray(0, end);
};

/** Content Normalized Data ([MS-OVBA] 2.4.2.1): names, constants, references and code. */
export function contentData(storage: VbaSignedStorage): Uint8Array {
	const { records } = storage;
	const parts: Uint8Array[] = [];
	for (const wanted of [ID.name, ID.constants]) parts.push(records.find(({ id }) => id === wanted)?.data ?? new Uint8Array(0));
	for (const { id, data } of records) {
		if (id === ID.registered) parts.push(Uint8Array.of(0x7b));
		else if (id === ID.project) parts.push(upToZero(data));
	}
	for (const { source } of modulesOf(storage)) for (const line of linesOf(source)) if (!starts(line, 'attribute')) parts.push(line);
	return concatArrays(...parts);
}

/** Blocks in which streams of forms are signed; the last one is filled up with zeros. */
const BLOCK = 1023;
/** The streams of a designer storage and of those inside it, in the order of the container. */
function designerData(storage: VbaSignedStorage, path: readonly string[], parts: Uint8Array[]): void {
	const key = path.map(upperCfbName).join('/');
	const inside = storage.entries.filter((item) => item.path.length === path.length + 1 && item.path.slice(0, -1).map(upperCfbName).join('/') === key);
	inside.sort((a, b) => compareDirEntryNames(a.path.at(-1)!, b.path.at(-1)!));
	for (const { path: child, data } of inside) {
		if (!data) designerData(storage, child, parts);
		else if (data.length) parts.push(data, new Uint8Array((BLOCK - (data.length % BLOCK)) % BLOCK));
	}
}

interface ProjectLine {
	readonly name: string;
	readonly value: Uint8Array;
	readonly line: Uint8Array;
}
/** Lines of the `PROJECT` stream: those of the project and those of host extenders. */
function projectLines(storage: VbaSignedStorage): { properties: ProjectLine[]; hosts?: Uint8Array[] } {
	const properties: ProjectLine[] = [];
	let hosts: Uint8Array[] | undefined;
	for (const line of linesOf(storage.stream(['PROJECT']))) {
		if (line[0] === 0x5b) {
			if (hosts || !starts(line, '[host extender info]')) break;
			hosts = [];
		} else if (hosts) hosts.push(line);
		else {
			const at = line.indexOf(0x3d);
			if (at > 0) properties.push({ name: latin1(line.subarray(0, at)), value: line.subarray(at + 1), line });
		}
	}
	return { properties, ...(hosts ? { hosts } : {}) };
}
function designerPath(storage: VbaSignedStorage, value: Uint8Array): string[] {
	const codePage = storage.records.find(({ id }) => id === ID.codePage)?.data;
	return [decodeVbaText(value, codePage ? number(codePage, 0, 2) : 1252)];
}

/** Forms Normalized Data ([MS-OVBA] 2.4.2.2): the storages of the forms. */
export function formsData(storage: VbaSignedStorage): Uint8Array {
	const parts: Uint8Array[] = [];
	for (const { name, value } of projectLines(storage).properties) if (name === 'BaseClass') designerData(storage, designerPath(storage, value), parts);
	return concatArrays(...parts);
}

/** Records of the `dir` stream that are signed with their data, and those of which only id and size are. */
const WHOLE: ReadonlySet<number> = new Set([ID.lcid, ID.lcidInvoke, ID.name, ID.libFlags, ID.version, ID.constants, ID.unicodeConstants, ID.referenceName, ID.unicodeName, ID.original]);
const HEADS: ReadonlySet<number> = new Set([ID.sysKind, ID.codePage, ID.docString, ID.unicodeDocString, ID.helpFile, ID.unicodeHelpFile, ID.helpContext, ID.modules, ID.cookie]);
/** Records whose own size is left out. */
const WITHOUT_SIZE: ReadonlySet<number> = new Set([ID.control, ID.extended, ID.project]);
/** Attributes that say nothing special, and are not signed. */
const DEFAULTS: ReadonlySet<string> = new Set([
	'Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"', 'Attribute VB_GlobalNameSpace = False', 'Attribute VB_Creatable = False',
	'Attribute VB_PredeclaredId = True', 'Attribute VB_Exposed = True', 'Attribute VB_TemplateDerived = False', 'Attribute VB_Customizable = True',
]);
const LF = Uint8Array.of(0x0a);

/** V3 Content Normalized Data ([MS-OVBA] 2.4.2.5): nearly everything in the `dir` stream, and the code.
 * The specification leaves out two things, which signatures of Office showed: how names of libraries
 * and quoted values of the `PROJECT` stream count. */
function contentDataV3(storage: VbaSignedStorage): Uint8Array {
	const parts: Uint8Array[] = [];
	for (const { id, all, data } of storage.records) {
		if (id === ID.moduleName) break;
		if (WHOLE.has(id)) parts.push(all);
		else if (HEADS.has(id)) parts.push(all.subarray(0, 6));
		else if (WITHOUT_SIZE.has(id)) parts.push(all.subarray(0, 2), all.subarray(6));
		else if (id === ID.registered) {
			// The name of the library counts with two bytes a letter, but its size does not say so.
			const size = number(data, 0, 4);
			const wide = new Uint8Array(2 * Math.min(size, data.length - 4));
			for (let i = 0; i * 2 < wide.length; i++) wide[i * 2] = data[4 + i]!;
			parts.push(all.subarray(0, 2), data.subarray(0, 4), wide, data.subarray(4 + size));
		}
	}
	for (const { all, source } of modulesOf(storage)) {
		for (const wanted of [ID.procedural, ID.readOnly, ID.private]) {
			const record = all.find(({ id }) => id === wanted);
			if (record) parts.push(record.all);
		}
		let named = false;
		const lines = linesOf(source);
		// Behind the last break there is no line, unless something stands there.
		if (!lines.at(-1)!.length) lines.pop();
		for (const line of lines) {
			if (starts(line, 'attribute') && (starts(line, 'attribute vb_name = ') || DEFAULTS.has(latin1(line)))) continue;
			named = true;
			parts.push(line, LF);
		}
		if (named) parts.push((all.find(({ id }) => id === ID.unicodeModuleName) ?? all.find(({ id }) => id === ID.moduleName)!).data, LF);
	}
	const end = storage.records.find(({ id }) => id === ID.end);
	if (end) parts.push(end.all);
	return concatArrays(...parts);
}

const UNSIGNED_PROPERTIES: ReadonlySet<string> = new Set(['ID', 'Document', 'CMG', 'DPB', 'GC']);
const unquoted = (value: Uint8Array): Uint8Array => (value.length > 1 && value[0] === 0x22 && value.at(-1) === 0x22 ? value.subarray(1, -1) : value);
/** Project Normalized Data ([MS-OVBA] 2.4.2.6): the forms and most of the `PROJECT` stream. */
function projectData(storage: VbaSignedStorage): Uint8Array {
	const parts: Uint8Array[] = [];
	const { properties, hosts } = projectLines(storage);
	for (const { name, value } of properties) {
		if (name === 'BaseClass') designerData(storage, designerPath(storage, value), parts);
		if (!UNSIGNED_PROPERTIES.has(name)) parts.push(ascii(name), unquoted(value));
	}
	if (hosts) parts.push(ascii('Host Extender Info'), ...hosts);
	return concatArrays(...parts);
}

/** What a signature of each kind is made of. */
export const SIGNED_CONTENT = {
	legacy: contentData,
	agile: (storage: VbaSignedStorage): Uint8Array => concatArrays(contentData(storage), formsData(storage)),
	v3: (storage: VbaSignedStorage): Uint8Array => concatArrays(contentDataV3(storage), projectData(storage)),
} as const;
