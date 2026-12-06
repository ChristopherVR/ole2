/**
 * Reader for the decompressed [MS-OVBA] 2.3.4.2 `dir` stream: project
 * information, references and module records. Records are read by id so
 * the optional ones (PROJECTCOMPATVERSION, MODULENAMEUNICODE, ...) may be
 * absent; every length is bounded by the record and module limits.
 *
 * @module vba-dir-read
 */

import { decodeVbaText } from './vba-codepage.js';
import { VbaError, type VbaLimits } from './vba-limits.js';
import type { VbaModule, VbaProjectInfo, VbaReference } from './vba-model.js';

/** A module record before its source is read. */
export interface VbaDirModule extends Omit<VbaModule, 'source' | 'kind' | 'documentTypeLibVersion'> {
	/** MODULETYPE 0x0021 (procedural) or 0x0022 (document, class or designer). */
	typeId: number;
	/** MODULEOFFSET: where the compressed source starts in the module stream. */
	textOffset: number;
}

export interface VbaDirResult {
	info: VbaProjectInfo;
	references: VbaReference[];
	modules: VbaDirModule[];
	diagnostics: string[];
}

/** Records whose second field is a reserved u32 rather than a size. */
const RESERVED_ONLY = new Set([0x0010, 0x0021, 0x0022, 0x0025, 0x0028, 0x002b]);
const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true });
const fail = (message: string): never => {
	throw new VbaError('malformed-dir', message);
};

class Cursor {
	at = 0;
	constructor(readonly bytes: Uint8Array, readonly limits: VbaLimits) {}
	get done(): boolean { return this.at >= this.bytes.length; }
	need(count: number): void { if (this.at + count > this.bytes.length) fail(`Truncated dir stream at offset ${this.at}`); }
	peek(): number | undefined { return this.at + 2 <= this.bytes.length ? this.bytes[this.at]! | (this.bytes[this.at + 1]! << 8) : undefined; }
	u16(): number { this.need(2); const value = this.bytes[this.at]! | (this.bytes[this.at + 1]! << 8); this.at += 2; return value; }
	u32(): number { this.need(4); const b = this.bytes, a = this.at; this.at += 4; return (b[a]! | (b[a + 1]! << 8) | (b[a + 2]! << 16) | (b[a + 3]! << 24)) >>> 0; }
	take(count: number): Uint8Array {
		if (count > this.limits.maxRecordBytes) throw new VbaError('limit-exceeded', `dir record of ${count} bytes exceeds maxRecordBytes`);
		this.need(count);
		const out = this.bytes.subarray(this.at, this.at + count);
		this.at += count;
		return out;
	}
	/** One `Id, Size, Data` record; reserved-only records return an empty payload. */
	record(): { id: number; data: Uint8Array } {
		const id = this.u16();
		if (RESERVED_ONLY.has(id)) { this.u32(); return { id, data: new Uint8Array() }; }
		if (id === 0x0009) {
			// PROJECTVERSION: its Reserved field reads 4 but six bytes follow.
			this.u32();
			return { id, data: this.take(6) };
		}
		return { id, data: this.take(this.u32()) };
	}
	expect(id: number): Uint8Array {
		const record = this.record();
		if (record.id !== id) fail(`Expected dir record 0x${id.toString(16)}, found 0x${record.id.toString(16)}`);
		return record.data;
	}
	sized(): Uint8Array { return this.take(this.u32()); }
}

const u16At = (data: Uint8Array, at = 0) => (data.length >= at + 2 ? data[at]! | (data[at + 1]! << 8) : fail('Short dir record'));
const u32At = (data: Uint8Array, at = 0) =>
	data.length >= at + 4 ? (data[at]! | (data[at + 1]! << 8) | (data[at + 2]! << 16) | (data[at + 3]! << 24)) >>> 0 : fail('Short dir record');

function guidText(bytes: Uint8Array): string {
	const h = (index: number) => bytes[index]!.toString(16).toUpperCase().padStart(2, '0');
	const run = (indices: number[]) => indices.map(h).join('');
	return `{${run([3, 2, 1, 0])}-${run([5, 4])}-${run([7, 6])}-${run([8, 9])}-${run([10, 11, 12, 13, 14, 15])}}`;
}

/** Parse a decompressed dir stream. */
export function readVbaDir(bytes: Uint8Array, limits: VbaLimits): VbaDirResult {
	const cursor = new Cursor(bytes, limits);
	const diagnostics: string[] = [];
	const raw: Partial<Record<number, Uint8Array>> = {};
	const numbers: Partial<Record<number, number>> = {};
	let version: Uint8Array | undefined;
	// PROJECTINFORMATION, up to the first reference or PROJECTMODULES record.
	const referenceStart = new Set([0x0016, 0x0033, 0x002f, 0x000d, 0x000e, 0x000f]);
	for (let guard = 0; ; guard++) {
		const id = cursor.peek();
		if (id === undefined) fail('dir stream ends before PROJECTMODULES');
		if (referenceStart.has(id!)) break;
		if (guard > 64) fail('Too many PROJECTINFORMATION records');
		const record = cursor.record();
		if ([0x0001, 0x004a, 0x0002, 0x0014, 0x0007, 0x0008].includes(record.id)) numbers[record.id] = u32At(record.data);
		else if (record.id === 0x0003) numbers[3] = u16At(record.data);
		else if (record.id === 0x0009) version = record.data;
		else if ([0x0004, 0x0005, 0x0040, 0x0006, 0x003d, 0x000c, 0x003c].includes(record.id)) raw[record.id] = record.data;
		else diagnostics.push(`Skipped unknown dir record 0x${record.id.toString(16)}`);
	}
	if (numbers[1] === undefined) fail('dir stream has no PROJECTSYSKIND record');
	const codePage = numbers[3] ?? 1252;
	if (numbers[3] === undefined) diagnostics.push('dir stream has no PROJECTCODEPAGE record; assumed 1252');
	const text = (data: Uint8Array | undefined) => (data ? decodeVbaText(data, codePage) : '');
	const unicodeOr = (unicode: Uint8Array | undefined, mbcs: Uint8Array | undefined) =>
		unicode && unicode.length ? utf16.decode(unicode) : text(mbcs);
	const info: VbaProjectInfo = {
		sysKind: numbers[1]!,
		lcid: numbers[2] ?? 0x409,
		lcidInvoke: numbers[0x14] ?? 0x409,
		codePage,
		name: text(raw[4]),
		docString: unicodeOr(raw[0x40], raw[5]),
		helpFile: text(raw[6]),
		helpContext: numbers[7] ?? 0,
		libFlags: numbers[8] ?? 0,
		versionMajor: version ? u32At(version) : 1,
		versionMinor: version ? u16At(version, 4) : 0,
		constants: unicodeOr(raw[0x3c], raw[0x0c]),
		...(numbers[0x4a] === undefined ? {} : { compatVersion: numbers[0x4a] }),
	};
	const references = readReferences(cursor, text, diagnostics);
	const modules = readModules(cursor, text, diagnostics);
	return { info, references, modules, diagnostics };
}

function readReferences(cursor: Cursor, text: (data: Uint8Array | undefined) => string, diagnostics: string[]): VbaReference[] {
	const references: VbaReference[] = [];
	let name: string | undefined;
	const readName = (): string => {
		const mbcs = cursor.expect(0x0016);
		let value = text(mbcs);
		if (cursor.peek() === 0x003e) {
			const unicode = cursor.expect(0x003e);
			if (unicode.length) value = utf16.decode(unicode);
		}
		return value;
	};
	const push = (reference: VbaReference) => {
		if (references.length >= cursor.limits.maxReferences) throw new VbaError('limit-exceeded', 'dir stream exceeds maxReferences');
		if (name !== undefined) reference.name = name;
		references.push(reference);
		name = undefined;
	};
	for (;;) {
		const id = cursor.peek();
		if (id === undefined) fail('dir stream ends inside PROJECTREFERENCES');
		if (id === 0x000f) break;
		if (id === 0x0016) { name = readName(); continue; }
		cursor.u16();
		if (id === 0x0033) {
			const libidOriginal = text(cursor.sized());
			if (cursor.peek() !== 0x002f) { push({ kind: 'original', libidOriginal }); continue; }
			cursor.u16();
			push(readControl(cursor, text, readName, libidOriginal));
		} else if (id === 0x002f) push(readControl(cursor, text, readName));
		else if (id === 0x000d) {
			const body = new Cursor(cursor.sized(), cursor.limits);
			const libid = text(body.sized());
			push({ kind: 'registered', libid });
		} else if (id === 0x000e) {
			const body = new Cursor(cursor.sized(), cursor.limits);
			const libidAbsolute = text(body.sized());
			const libidRelative = text(body.sized());
			push({ kind: 'project', libidAbsolute, libidRelative, majorVersion: body.u32(), minorVersion: body.u16() });
		} else fail(`Unknown reference record 0x${id!.toString(16)}`);
	}
	if (name !== undefined) diagnostics.push('REFERENCENAME without a reference record');
	return references;
}

function readControl(
	cursor: Cursor,
	text: (data: Uint8Array | undefined) => string,
	readName: () => string,
	libidOriginal?: string,
): VbaReference {
	const twiddled = new Cursor(cursor.sized(), cursor.limits);
	const libidTwiddled = text(twiddled.sized());
	const extendedName = cursor.peek() === 0x0016 ? readName() : undefined;
	if (cursor.u16() !== 0x0030) fail('REFERENCECONTROL is missing its 0x0030 extended record');
	const extended = new Cursor(cursor.sized(), cursor.limits);
	const libidExtended = text(extended.sized());
	extended.u32();
	extended.u16();
	const originalTypeLib = guidText(extended.take(16));
	const cookie = extended.u32();
	return {
		kind: 'control', libidTwiddled, libidExtended, originalTypeLib, cookie,
		...(libidOriginal === undefined ? {} : { libidOriginal }),
		...(extendedName === undefined ? {} : { extendedName }),
	};
}

function readModules(cursor: Cursor, text: (data: Uint8Array | undefined) => string, diagnostics: string[]): VbaDirModule[] {
	const count = u16At(cursor.expect(0x000f));
	if (count > cursor.limits.maxModules) throw new VbaError('limit-exceeded', `dir stream declares ${count} modules, over maxModules`);
	if (cursor.peek() === 0x0013) cursor.record();
	const modules: VbaDirModule[] = [];
	for (let index = 0; index < count; index++) {
		const raw: Partial<Record<number, Uint8Array>> = {};
		let typeId = 0x0021;
		let readOnly = false;
		let isPrivate = false;
		for (let guard = 0; ; guard++) {
			if (guard > 64) fail('MODULE record has no terminator');
			const record = cursor.record();
			if (record.id === 0x002b) break;
			if (record.id === 0x0021 || record.id === 0x0022) typeId = record.id;
			else if (record.id === 0x0025) readOnly = true;
			else if (record.id === 0x0028) isPrivate = true;
			else if ([0x0019, 0x0047, 0x001a, 0x0032, 0x001c, 0x0048, 0x0031, 0x001e, 0x002c].includes(record.id)) raw[record.id] = record.data;
			else diagnostics.push(`Skipped unknown module record 0x${record.id.toString(16)}`);
		}
		const unicodeOr = (unicode: Uint8Array | undefined, mbcs: Uint8Array | undefined) =>
			unicode && unicode.length ? utf16.decode(unicode) : text(mbcs);
		const name = unicodeOr(raw[0x47], raw[0x19]);
		if (!name) fail(`Module ${index} has no MODULENAME`);
		if (!raw[0x31]) fail(`Module ${name} has no MODULEOFFSET`);
		modules.push({
			name,
			streamName: unicodeOr(raw[0x32], raw[0x1a]) || name,
			docString: unicodeOr(raw[0x48], raw[0x1c]),
			helpContext: raw[0x1e] ? u32At(raw[0x1e]) : 0,
			readOnly,
			private: isPrivate,
			typeId,
			textOffset: u32At(raw[0x31]!),
		});
	}
	if (cursor.peek() === 0x0010) cursor.record();
	else diagnostics.push('dir stream has no terminator record');
	return modules;
}
