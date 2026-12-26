/**
 * Puts the macro project of an Excel 5.0/95 workbook together from
 * instructions, for tests of forms that the sample file does not have.
 */
import { VBA3_OPCODES } from '../../src/vba3-opcodes.js';

export type Vba3Token = readonly [instruction: string, ...operands: (string | number | readonly number[])[]];
export interface Vba3TestLine {
	indent?: number;
	code?: readonly Vba3Token[];
}

const u16 = (...values: number[]): number[] => values.flatMap((value) => [value & 0xff, (value >> 8) & 0xff]);
const u32 = (value: number): number[] => u16(value & 0xffff, value >>> 16);
const text = (value: string): number[] => [...value].map((char) => char.charCodeAt(0));
const sized = (bytes: readonly number[]): number[] => [...u32(bytes.length), ...bytes];
const block = (bytes: readonly number[]): number[] => [...u16(0xffff, 0x0101), ...sized(bytes)];

/** Names with their numbers, which are places in a table. */
export class Vba3Names {
	readonly #names: string[] = [];
	id(name: string): number {
		const at = this.#names.indexOf(name);
		return (at < 0 ? this.#names.push(name) - 1 : at) * 10;
	}
	table(): number[] {
		const entries: number[] = [];
		const strings: number[] = [];
		for (const name of this.#names) {
			entries.push(...u16(0, 0, 0, strings.length, 0));
			strings.push(...text(name), 0);
		}
		return [...sized(entries), 0, 0, 0, 0, ...sized(strings)];
	}
}

const NUMBERS = new Map(VBA3_OPCODES.map((item, index) => {
	const match = /^(.+?)(?::([a-z]+))?$/.exec(item)!;
	return [match[1]!, { index, operands: match[2] ?? '' }] as const;
}));

/** `['Load/8', 'name']`: an instruction, its kind behind a slash, and its operands. */
export function assemble(tokens: readonly Vba3Token[], names: Vba3Names): number[] {
	return tokens.flatMap(([word, ...operands]) => {
		const match = /^(.+?)(?:\/(\d+))?$/.exec(word)!;
		const found = NUMBERS.get(NUMBERS.has(word) ? word : match[1]!);
		if (!found) throw new Error(`No instruction ${word}`);
		const kind = NUMBERS.has(word) ? 0 : Number(match[2] ?? 0);
		const out = u16(found.index | (kind << 10));
		const rest = [...operands];
		for (const operand of found.operands) {
			const value = rest.shift()!;
			if (operand === 'n') out.push(...u16(typeof value === 'string' ? names.id(value) : (value as number)));
			else if (operand === 'd') out.push(...u32(value as number));
			else if (operand === 'q') out.push(...(value as number[]));
			else if (operand === 's' || operand === 'c') {
				if (operand === 'c') out.push(...u16(value as number));
				const data = operand === 'c' ? rest.shift()! : value;
				const bytes = typeof data === 'string' ? text(data) : [...(data as number[])];
				out.push(...u16(bytes.length), ...bytes, ...(bytes.length % 2 ? [0] : []));
			} else out.push(...u16(value as number));
		}
		// Operands past those of the table follow a form with a word of its own, such as the place of `As`.
		for (const value of rest) out.push(...u16(value as number));
		return out;
	});
}

/** A module: `data` holds the variables, procedures and types. */
export function vba3Module(lines: readonly Vba3TestLine[], names: Vba3Names, data: readonly number[] = [], typeNames: readonly number[] = [], imports: readonly number[] = []): Uint8Array {
	const table: number[] = [];
	const code: number[] = [];
	for (const { indent = 0, code: tokens } of lines) {
		const bytes = tokens ? assemble(tokens, names) : [];
		table.push(...u16(0, 0), 1, indent, ...u16(bytes.length, 0, bytes.length ? code.length : 0xffff));
		code.push(...bytes);
	}
	const start = [...new Array<number>(10).fill(0), ...sized(imports), ...new Array<number>(14).fill(0), ...sized([])];
	const head = 32;
	const types = [0, 0, 0, 0, ...sized([]), ...new Array<number>(0x82).fill(0), ...sized(typeNames.flatMap((name) => u16(0, 0, 0, name)))];
	const typesAt = start.length + head;
	const dataAt = typesAt + types.length;
	const linesAt = dataAt + 2 + 8 + data.length;
	return Uint8Array.from([
		...start,
		...u32(typesAt), ...u32(0), ...u32(dataAt), ...new Array<number>(16).fill(0), ...u32(linesAt - 0x3c),
		...types,
		0, 0, ...block(data),
		...u16(0xcafe, 0, lines.length), ...table, ...block(code),
	]);
}

/** The directory of a project. */
export function vba3Directory(modules: readonly { stream: string; name: string }[], names: Vba3Names, { references = [] as readonly string[], codePage = 1252, description = '' } = {}): Uint8Array {
	const list = modules.map(({ stream, name }) => [...u16(stream.length), ...text(stream), ...u16(0), 0, 0, 0, 0, 0, ...u16(names.id(name)), ...new Array<number>(10).fill(0)]);
	return Uint8Array.from([
		...u16(0x61cc, 4, 0, 0, 0), ...u16(references.length, 2),
		...references.flatMap((reference) => [...u16(reference.length), ...text(reference), ...(reference.startsWith('*\\G') ? [] : [...u16(reference.length), ...text(reference)]), 0, 0, 0, 0, 0, 0]),
		...u16(0),
		...u16(0x51cc, 0, 0), ...u16(0xffff), ...u16(description.length), ...text(description), ...u16(0xffff), ...new Array<number>(6).fill(0), ...u32(0x409), 0, 0, 0, 0, ...u16(codePage),
		...new Array<number>(6 + 64).fill(0),
		...u16(modules.length), ...list.flat(),
		...block([]), 0, 0, 0, 0, 0, 0, ...names.table(),
	]);
}
