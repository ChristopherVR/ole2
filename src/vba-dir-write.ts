/**
 * Writer for the [MS-OVBA] 2.3.4.2 `dir` stream (before compression). Every
 * module gets MODULEOFFSET 0 because the writer stores module streams with
 * an empty performance cache.
 *
 * @module vba-dir-write
 */

import { encodeVbaText } from './vba-codepage.js';
import { VbaError } from './vba-limits.js';
import type { VbaModule, VbaProjectInfo, VbaReference } from './vba-model.js';

class Writer {
	#parts: number[] = [];
	u16(value: number): this { this.#parts.push(value & 0xff, (value >> 8) & 0xff); return this; }
	u32(value: number): this { const v = value >>> 0; this.#parts.push(v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff, v >>> 24); return this; }
	bytes(data: Uint8Array): this { for (const byte of data) this.#parts.push(byte); return this; }
	sized(data: Uint8Array): this { return this.u32(data.length).bytes(data); }
	record(id: number, data: Uint8Array): this { return this.u16(id).sized(data); }
	u32Record(id: number, value: number): this { return this.u16(id).u32(4).u32(value); }
	reserved(id: number): this { return this.u16(id).u32(0); }
	finish(): Uint8Array { return Uint8Array.from(this.#parts); }
}

const utf16 = (text: string): Uint8Array => {
	const out = new Uint8Array(text.length * 2);
	for (let index = 0; index < text.length; index++) {
		const code = text.charCodeAt(index);
		out[index * 2] = code & 0xff;
		out[index * 2 + 1] = code >> 8;
	}
	return out;
};

function guidBytes(text: string): Uint8Array {
	const match = /^\{?([0-9A-Fa-f]{8})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{12})\}?$/.exec(text);
	if (!match) throw new VbaError('invalid-model', `Invalid GUID ${JSON.stringify(text)}`);
	const hex = (value: string) => value.match(/../g)!.map(pair => Number.parseInt(pair, 16));
	return Uint8Array.from([
		...hex(match[1]!).reverse(), ...hex(match[2]!).reverse(), ...hex(match[3]!).reverse(), ...hex(match[4]!), ...hex(match[5]!),
	]);
}

const uint = (value: number, max: number, what: string) => {
	if (!Number.isInteger(value) || value < 0 || value > max) throw new VbaError('invalid-model', `${what} must be an integer from 0 to ${max}`);
	return value;
};

/** Serialise project information, references and modules as a dir stream. */
export function writeVbaDir(info: VbaProjectInfo, references: readonly VbaReference[], modules: readonly VbaModule[]): Uint8Array {
	const codePage = uint(info.codePage, 0xffff, 'codePage');
	const mbcs = (text: string) => encodeVbaText(text, codePage);
	const twin = (text: string) => encodeVbaText(text, codePage, true);
	const w = new Writer();
	w.u32Record(0x0001, uint(info.sysKind, 0xffffffff, 'sysKind'));
	if (info.compatVersion !== undefined) w.u32Record(0x004a, uint(info.compatVersion, 0xffffffff, 'compatVersion'));
	w.u32Record(0x0002, uint(info.lcid, 0xffffffff, 'lcid'));
	w.u32Record(0x0014, uint(info.lcidInvoke, 0xffffffff, 'lcidInvoke'));
	w.u16(0x0003).u32(2).u16(codePage);
	const name = mbcs(info.name);
	if (name.length < 1 || name.length > 128) throw new VbaError('invalid-model', 'Project name must be 1 to 128 bytes');
	w.record(0x0004, name);
	w.record(0x0005, twin(info.docString)).record(0x0040, utf16(info.docString));
	const helpFile = mbcs(info.helpFile);
	w.record(0x0006, helpFile).record(0x003d, helpFile);
	w.u32Record(0x0007, uint(info.helpContext, 0xffffffff, 'helpContext'));
	w.u32Record(0x0008, uint(info.libFlags, 0xffffffff, 'libFlags'));
	w.u16(0x0009).u32(4).u32(uint(info.versionMajor, 0xffffffff, 'versionMajor')).u16(uint(info.versionMinor, 0xffff, 'versionMinor'));
	w.record(0x000c, twin(info.constants)).record(0x003c, utf16(info.constants));
	for (const reference of references) writeReference(w, reference, mbcs, twin);
	w.u16(0x000f).u32(2).u16(uint(modules.length, 0xffff, 'module count'));
	w.u16(0x0013).u32(2).u16(0xffff);
	for (const module of modules) {
		w.record(0x0019, twin(module.name)).record(0x0047, utf16(module.name));
		// The stream name must be exact in both forms: it names the module stream.
		w.record(0x001a, mbcs(module.streamName)).record(0x0032, utf16(module.streamName));
		w.record(0x001c, twin(module.docString)).record(0x0048, utf16(module.docString));
		w.u32Record(0x0031, 0);
		w.u32Record(0x001e, uint(module.helpContext, 0xffffffff, 'module helpContext'));
		w.u16(0x002c).u32(2).u16(0xffff);
		w.reserved(module.kind === 'procedural' ? 0x0021 : 0x0022);
		if (module.readOnly) w.reserved(0x0025);
		if (module.private) w.reserved(0x0028);
		w.reserved(0x002b);
	}
	w.reserved(0x0010);
	return w.finish();
}

function writeReference(w: Writer, reference: VbaReference, mbcs: (text: string) => Uint8Array, twin: (text: string) => Uint8Array): void {
	const nameRecord = (name: string) => w.record(0x0016, twin(name)).record(0x003e, utf16(name));
	if (reference.name !== undefined) nameRecord(reference.name);
	switch (reference.kind) {
		case 'registered': {
			const libid = mbcs(reference.libid);
			w.u16(0x000d).u32(4 + libid.length + 6).sized(libid).u32(0).u16(0);
			return;
		}
		case 'project': {
			const absolute = mbcs(reference.libidAbsolute);
			const relative = mbcs(reference.libidRelative);
			w.u16(0x000e).u32(4 + absolute.length + 4 + relative.length + 6).sized(absolute).sized(relative);
			w.u32(uint(reference.majorVersion, 0xffffffff, 'majorVersion')).u16(uint(reference.minorVersion, 0xffff, 'minorVersion'));
			return;
		}
		case 'original':
			w.record(0x0033, mbcs(reference.libidOriginal));
			return;
		case 'control': {
			if (reference.libidOriginal !== undefined) w.record(0x0033, mbcs(reference.libidOriginal));
			const twiddled = mbcs(reference.libidTwiddled);
			w.u16(0x002f).u32(4 + twiddled.length + 6).sized(twiddled).u32(0).u16(0);
			if (reference.extendedName !== undefined) nameRecord(reference.extendedName);
			const extended = mbcs(reference.libidExtended);
			w.u16(0x0030).u32(4 + extended.length + 6 + 16 + 4).sized(extended).u32(0).u16(0);
			w.bytes(guidBytes(reference.originalTypeLib)).u32(uint(reference.cookie, 0xffffffff, 'cookie'));
			return;
		}
		default:
			throw new VbaError('invalid-model', `Unknown reference kind ${(reference as { kind: unknown }).kind as string}`);
	}
}
