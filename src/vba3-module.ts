/**
 * A module of an Excel 5.0/95 macro project. Its stream has the lines of the
 * source as code for a stack machine, and tables of the variables, procedures
 * and types that they declare.
 *
 * @module vba3-module
 */

import { VbaError, type VbaLimits } from './vba-limits.js';
import { malformedVba3, Vba3Reader, vba3String } from './vba3-project.js';

/** A line of the source, which may stand on several lines of the editor. */
export interface Vba3Line {
	readonly indent: number;
	/** Undefined for an empty line. */
	readonly code?: Uint8Array;
}

export interface Vba3Type {
	/** 0x1B for an array, 0x1D for a type with a name, 0x20 for a string of fixed length, otherwise a simple type. */
	readonly code: number;
	/** Name of a type with a name, as number in the directory. */
	readonly name?: number;
	/** Of an array: its elements, and whether it is declared without bounds. */
	readonly element?: Vba3Type;
	readonly dynamic?: boolean;
}

export interface Vba3Variable {
	readonly name: number;
	readonly type: Vba3Type;
	/** Whether the source says `As`. */
	readonly typed: boolean;
	readonly byValue: boolean;
}

export interface Vba3Procedure {
	readonly flags: number;
	readonly name: number;
	readonly parameters: readonly Vba3Variable[];
	/** How many of the last parameters are optional. */
	readonly optional: number;
	/** The word with the number of parameters and what kind of procedure it is. */
	readonly shape: number;
	readonly result?: Vba3Type;
	/** For a procedure of a DLL: the number of its file name, and its name there. */
	readonly library?: number;
	readonly entry?: Uint8Array;
}

export interface Vba3ModuleData {
	readonly lines: readonly Vba3Line[];
	variable(at: number): Vba3Variable;
	procedure(at: number): Vba3Procedure;
	type(at: number): Vba3Type;
	/** The number of the name of a user-defined type. */
	typeName(at: number): number;
}

const NONE = 0xffff;
const ARRAY = 0x1b;
export const VBA3_NAMED = 0x1d;
const LINES = 0xcafe;
/** Positions in the last part of the head. */
const AT_TYPE_NAMES = 0;
const AT_DECLARATIONS = 8;
const AT_LINES = 28;
const LINES_BASE = 0x3c;
const TYPE_NAME_HASH = 0x82;
/** Flags of a variable. */
const HAS_AS = 0x20;
const SIMPLE = 0x0200;
const BY_VALUE = 4;
const MAX_NESTING = 8;

export function readVba3Module(bytes: Uint8Array, limits: VbaLimits): Vba3ModuleData {
	const stream = new Vba3Reader(bytes, 0x0a);
	const imports = new Vba3Reader(stream.take(stream.u32()));
	stream.take(14);
	stream.take(stream.u32());
	const head = stream.at;

	stream.at = stream.peek32(head + AT_TYPE_NAMES) + 4;
	stream.take(stream.u32());
	stream.take(TYPE_NAME_HASH);
	const typeNames = new Vba3Reader(stream.take(stream.u32()));
	stream.at = stream.peek32(head + AT_DECLARATIONS) + 2;
	const data = new Vba3Reader(stream.block());

	stream.at = stream.peek32(head + AT_LINES) + LINES_BASE;
	if (stream.u16() !== LINES) malformedVba3('a module without lines');
	stream.u16();
	const count = stream.u16();
	const table = new Vba3Reader(stream.take(count * 12));
	const code = stream.block();
	if (code.length > limits.maxStreamBytes) throw new VbaError('limit-exceeded', 'A module exceeds maxStreamBytes');
	const lines = Array.from({ length: count }, (_, index): Vba3Line => {
		const at = index * 12;
		const indent = table.peek8(at + 5);
		const [size, start] = [table.peek16(at + 6), table.peek16(at + 10)];
		if (start === NONE || !size) return { indent };
		if (start + size > code.length) malformedVba3('a line outside its code');
		return { indent, code: code.subarray(start, start + size) };
	});

	const type = (at: number, depth = 0): Vba3Type => {
		if (depth > MAX_NESTING) malformedVba3('a type inside itself');
		const code = data.peek8(at) & 0x3f;
		if (code === ARRAY) return { code, element: type(at + 4, depth + 1), dynamic: (data.peek8(at + 1) & 1) !== 0 };
		if (code === VBA3_NAMED) return { code, name: typeNames.peek16(data.peek16(at + 2) * 2 + 6) };
		return { code };
	};
	const variable = (at: number): Vba3Variable => {
		const flags = data.peek16(at);
		const simple = (flags & SIMPLE) !== 0;
		return {
			name: data.peek16(at + 4),
			type: simple ? { code: data.peek8(at + 8) & 0x3f } : type(data.peek16(at + 8)),
			typed: (flags & HAS_AS) !== 0,
			byValue: false,
		};
	};
	const procedure = (at: number): Vba3Procedure => {
		const flags = data.peek16(at);
		const shape = data.peek16(at + 0x10);
		const parameters: Vba3Variable[] = [];
		for (let next = data.peek16(at + 0x0e); next !== NONE; next = data.peek16(next + 12)) {
			if (parameters.length >= 64) malformedVba3('a procedure with too many parameters');
			parameters.push({ ...variable(next), byValue: (data.peek16(next + 10) & BY_VALUE) !== 0 });
		}
		const from = data.peek16(at + 0x1a);
		const result = data.peek16(at + 0x12);
		return {
			flags, shape, parameters,
			name: data.peek16(at + 4),
			optional: (shape >> 9) & 0x3f,
			...(result === NONE ? {} : { result: { code: result & 0x3f } }),
			...(from === NONE ? {} : { library: imports.peek16(from + 2), entry: vba3String(imports.bytes, imports.peek16(from + 4)) }),
		};
	};
	return { lines, variable, procedure, type, typeName: (at) => data.peek16(at + 4) };
}
