/** ShapeSheet formulas as text: `Width*0.5`, `IF(Height>1 in,"tall","flat")`.
 *
 * A file stores a formula in postfix order. Both directions go through a small tree, which the
 * evaluator also uses. The text is written the way Visio writes it, in US English. */
import { dataView } from './vsd-chunks.js';
import { VSD_OBJECT_SECTION, type VsdCellAddress } from './vsd-formula.js';
import {
	VSD_ROW_SECTIONS,
	VSD_AREA_UNITS,
	VSD_UNIT_PAIRS,
	VSD_UNITS,
	splitVsdPair,
	vsdFunctionByName,
	vsdFunctionByNumber,
	vsdObjectCell,
	vsdObjectCellByCode,
	vsdObjectCellByName,
	type VsdRowSection,
} from './vsd-formula-names.js';
import { VsdError } from './vsd-reader.js';
import { f64, joinBytes, u32, vsdFormulaCode } from './vsd-records.js';

/** Sheet of a reference: a shape's id (0 is the page), a style, or the document. */
export type VsdSheetReference =
	| { readonly kind: 'shape'; readonly id: number }
	| { readonly kind: 'style'; readonly id: number }
	| { readonly kind: 'document' };

export type VsdFormulaNode =
	| {
			readonly kind: 'number';
			readonly value: number;
			readonly unit: number;
			/** Power of the unit, as in `2 sq in`; 1 when it is left out. */
			readonly power?: number;
	  }
	| { readonly kind: 'boolean'; readonly value: boolean }
	| { readonly kind: 'text'; readonly value: string }
	| { readonly kind: 'missing' }
	/** `Sheet.5!SheetRef()`: a shape as a whole. */
	| { readonly kind: 'sheet'; readonly sheet: number }
	| {
			readonly kind: 'cell';
			readonly address: Omit<VsdCellAddress, 'sheet'>;
			/** Absent for the formula's own sheet. */
			readonly sheet?: VsdSheetReference;
			/** `GetRef(cell)`: the cell itself rather than its value. */
			readonly byName?: true;
	  }
	| { readonly kind: 'negate' | 'group'; readonly operand: VsdFormulaNode }
	| {
			readonly kind: 'binary';
			readonly operator: string;
			readonly left: VsdFormulaNode;
			readonly right: VsdFormulaNode;
	  }
	| { readonly kind: 'call'; readonly name: string; readonly arguments: readonly VsdFormulaNode[] }
	/** Point list of a curve, as one token: its header values, then the coordinates. */
	| { readonly kind: 'points'; readonly name: 'NURBS' | 'POLYLINE'; readonly values: readonly number[] };

/** What the names in a formula stand for. */
export interface VsdFormulaNames {
	/** Id of the sheet that holds the formula; 0 for the page. */
	readonly sheet: number;
	/** Name and id of the shapes on the same page. */
	shapeName(id: number): string | undefined;
	shapeId(name: string): number | undefined;
	styleName(id: number): string | undefined;
	styleId(name: string): number | undefined;
	/** Name of a row, for sections whose rows have one. */
	rowName(sheet: VsdSheetReference | undefined, section: number, row: number): string | undefined;
	/** Row number in formulas of a row, by its name. */
	rowNumber(sheet: VsdSheetReference | undefined, section: number, name: string): number | undefined;
	/** Row number in formulas of the row at a position. */
	rowAt(sheet: VsdSheetReference | undefined, section: number, index: number): number | undefined;
}

const OPERATORS: readonly (readonly [code: number, text: string, precedence: number])[] = [
	[0x03, '+', 3],
	[0x04, '-', 3],
	[0x05, '*', 4],
	[0x06, '/', 4],
	[0x07, '^', 5],
	[0x08, '&', 2],
	[0x09, '<', 1],
	[0x0a, '<=', 1],
	[0x0b, '=', 1],
	[0x0c, '>=', 1],
	[0x0d, '>', 1],
	[0x0e, '<>', 1],
];
const NEGATE = 0x13;
const WHOLE_SHEET = 4;
const END = 0xfe;
const MAX_NODES = 10_000;
const MAX_DEPTH = 100;
const MAX_FORMULA_TEXT = 32_768;
const FIRST_GEOMETRY = 0x0a;
const LAST_GEOMETRY = 0xee;
const GEOMETRY_CELLS = ['X', 'Y', 'A', 'B', 'C', 'D', 'E'];
const GEOMETRY_FLAGS = ['NoFill', 'NoLine', 'NoShow', 'NoSnap', 'Path'];
const UNIT_FEET_INCHES = 0x43;
const UNIT_DEGREES_MINUTES = 0x52;

/** Read a stored formula into its tree. */
export function parseVsdFormula(formula: Uint8Array): VsdFormulaNode {
	const view = dataView(formula);
	const stack: VsdFormulaNode[] = [];
	let cursor = 0;
	let nodes = 0;
	const take = (length: number): number => {
		const at = cursor;
		if (length > formula.length - cursor) throw new VsdError('formula-bounds');
		cursor += length;
		return at;
	};
	const pop = (count = 1): VsdFormulaNode[] => {
		if (count > stack.length) throw new VsdError('formula-stack');
		return stack.splice(stack.length - count, count);
	};
	const push = (node: VsdFormulaNode): void => {
		if (++nodes > MAX_NODES) throw new VsdError('formula-budget');
		stack.push(node);
	};
	for (;;) {
		const code = formula[take(1)]!;
		if (code === END) break;
		const operator = OPERATORS.find(([number]) => number === code);
		if (operator) {
			const [left, right] = pop(2) as [VsdFormulaNode, VsdFormulaNode];
			push({ kind: 'binary', operator: operator[1], left, right });
		} else if (code === NEGATE) push({ kind: 'negate', operand: pop()[0]! });
		else if (code === 0xe4) push({ kind: 'group', operand: pop()[0]! });
		else if (code === 0xe5) push({ kind: 'missing' });
		else if (VSD_UNITS.has(code) && !VSD_AREA_UNITS.has(code)) {
			push({ kind: 'number', value: view.getFloat64(take(8), true), unit: code });
		} else if (code === 0x29) {
			const at = take(10);
			const unit = formula[at + 8]!;
			if (!VSD_UNITS.has(unit)) throw new VsdError('unsupported-formula-token');
			push({ kind: 'number', value: view.getFloat64(at, true), unit, power: formula[at + 9]! });
		} else if (code === 0x60 || code === 0x69) {
			const length = code === 0x60 ? formula[take(1)]! : view.getUint32(take(4), true);
			const at = take(length * 2 + 2);
			let value = '';
			for (let i = 0; i < length; i++) value += String.fromCharCode(view.getUint16(at + i * 2, true));
			// Quotes are doubled in the file as they are in the text of a formula.
			push({ kind: 'text', value: value.replaceAll('""', '"') });
		} else if (code === 0x61) push({ kind: 'boolean', value: formula[take(1)] !== 0 });
		else if (code === 0x62) {
			push({ kind: 'number', value: view.getUint16(take(2), true), unit: 0x20 });
		} else if (code === 0x75 || code === 0x74) {
			const at = take(code === 0x75 ? 4 : 8);
			const cell = vsdObjectCellByCode(view.getUint16(at, true));
			if (!cell) throw new VsdError('unsupported-formula-reference');
			const address = { section: VSD_OBJECT_SECTION, row: cell.row, cell: cell.cell };
			if (code === 0x75) push({ kind: 'cell', address });
			else {
				const id = view.getUint32(at + 4, true);
				push({ kind: 'cell', address, sheet: { kind: 'shape', id } });
			}
		} else if (code === 0x72 || code === 0x70 || code === 0x76) {
			const start = take(code === 0x72 ? 7 : code === 0x70 ? 11 : 17);
			const at = start + (code === 0x72 ? 0 : code === 0x70 ? 4 : 10);
			const address = {
				row: view.getUint32(at, true),
				section: formula[at + 4]!,
				cell: formula[at + 5]!,
			};
			if (code === 0x72) push({ kind: 'cell', address });
			else if (code === 0x70) {
				push({ kind: 'cell', address, sheet: { kind: 'shape', id: view.getUint32(start, true) } });
			} else {
				const container = formula[start]!;
				const byName = formula[start + 1] === 1;
				const id = view.getUint32(start + 6, true);
				if (!container && formula[start + 1] === WHOLE_SHEET) {
					push({ kind: 'sheet', sheet: id });
					continue;
				}
				if (container !== 3 && container !== 4 && (container || !byName)) {
					throw new VsdError('unsupported-formula-reference');
				}
				const sheet: VsdSheetReference =
					container === 4 ? { kind: 'document' } : { kind: container ? 'style' : 'shape', id };
				push({ kind: 'cell', address, sheet, ...(byName ? { byName } : {}) });
			}
		} else if (code === 0x80 || code === 0x7a || code === 0x81 || code === 0x7b) {
			const counted = code === 0x81 || code === 0x7b;
			const count = counted ? view.getUint32(take(4), true) : undefined;
			const info = vsdFunctionByNumber(view.getUint16(take(4), true));
			if (!info || info.token !== code) throw new VsdError('unsupported-formula-function');
			push({ kind: 'call', name: info.name, arguments: pop(count ?? info.least) });
		} else if (code >= 0xa0 && code <= 0xa3) take(4);
		// The second one fills the place of a reference to a deleted cell, which became `REF()`.
		else if (code === 0x93 || code === 0xf0) continue;
		else if (code === 0x90) push({ kind: 'call', name: 'IF', arguments: pop(3) });
		else if (code === 0x91 || code === 0x92) {
			// The operands and the jumps between them are counted together.
			const count = (view.getUint32(take(4), true) + 1) / 2;
			if (!Number.isInteger(count) || count < 1) throw new VsdError('formula-stack');
			push({ kind: 'call', name: code === 0x91 ? 'AND' : 'OR', arguments: pop(count) });
		} else if (code === 0x8a || code === 0x8b) {
			const curve = code === 0x8a;
			const values = curve ? [view.getFloat64(take(8), true), view.getUint16(take(2), true)] : [];
			const at = take(6);
			values.push(formula[at]!, formula[at + 1]!);
			const count = view.getUint32(at + 2, true) * (curve ? 4 : 2);
			if (count > (formula.length - cursor) / 8) throw new VsdError('formula-bounds');
			for (let i = 0; i < count; i++) values.push(view.getFloat64(take(8), true));
			push({ kind: 'points', name: curve ? 'NURBS' : 'POLYLINE', values });
		} else throw new VsdError('unsupported-formula-token');
	}
	if (cursor !== formula.length || stack.length !== 1) throw new VsdError('formula-stack');
	return stack[0]!;
}

/** A number with the 14 digits that ShapeSheet formulas show. */
export function formatVsdNumber(value: number, exponent = 'e'): string {
	if (!Number.isFinite(value)) throw new VsdError('formula-result');
	if (value === 0) return '0';
	const [digits = '', power = '0'] = value.toExponential(13).split('e');
	const place = Number(power);
	if (place >= -4 && place < 14) return `${Number(value.toPrecision(14))}`;
	return `${digits.replace(/\.?0+$/, '')}${exponent}${place}`;
}

const PLAIN_POWER = new Set([0x32, 0x33, 0x35, 0x36]);

function numberText(value: number, code: number, power = 1): string {
	const unit = VSD_UNITS.get(code);
	if (!unit || (VSD_AREA_UNITS.has(code) && power !== 2)) {
		throw new VsdError('unsupported-formula-token');
	}
	const area = VSD_AREA_UNITS.get(code);
	if (area) return `${formatVsdNumber(value / area)} ${unit.name}`;
	if (power !== 1) {
		const amount = formatVsdNumber(value / unit.size ** power);
		const square = power === 2 && unit.kind === 'length' && !PLAIN_POWER.has(code);
		return square ? `${amount} sq ${unit.name}` : `${amount} ${unit.name}^${power}`;
	}
	if (code === 0x20) return formatVsdNumber(value);
	if (code === 0x21) return `${formatVsdNumber(value * 100)}%`;
	if (unit.kind === 'date') return `DATETIME(${formatVsdNumber(value)})`;
	if (VSD_UNIT_PAIRS.has(code)) {
		const { sign, whole, part } = splitVsdPair(value, code);
		// Picas and ciceros show no name for the smaller unit, but always its number.
		if (code !== UNIT_FEET_INCHES) return `${sign}${whole} ${unit.name} ${formatVsdNumber(part)}`;
		return `${sign}${whole} ft${part ? ` ${formatVsdNumber(part)} in` : ''}`;
	}
	if (code === UNIT_DEGREES_MINUTES) {
		const seconds = Math.round((Math.abs(value) / unit.size) * 3600 * 1e9) / 1e9;
		const whole = Math.trunc(seconds / 60);
		return `${value < 0 ? '-' : ''}${Math.trunc(whole / 60)} ° ${whole % 60} ' ${formatVsdNumber(seconds - whole * 60)} "`;
	}
	return `${formatVsdNumber(value / unit.size)} ${unit.name}`;
}

const PLAIN_NAME = /^[\p{L}_][\p{L}\p{N}_.]*$/u;

function sheetText(sheet: VsdSheetReference | undefined, names: VsdFormulaNames): string {
	if (!sheet || (sheet.kind === 'shape' && sheet.id === names.sheet)) return '';
	if (sheet.kind === 'document') return 'TheDoc!';
	if (sheet.kind === 'style') {
		const name = names.styleName(sheet.id);
		if (name === undefined) throw new VsdError('unknown-formula-sheet');
		return `Styles!${PLAIN_NAME.test(name) ? name : `'${name.replaceAll("'", "''")}'`}!`;
	}
	if (!sheet.id) return 'ThePage!';
	const name = names.shapeName(sheet.id);
	return `${name !== undefined && PLAIN_NAME.test(name) ? name : `Sheet.${sheet.id}`}!`;
}

const isGeometry = (section: number): boolean =>
	section >= FIRST_GEOMETRY && section <= LAST_GEOMETRY;

/** Name of a cell on its own sheet, such as `Geometry1.X2`. */
export function vsdCellName(
	{ section, row, cell }: Omit<VsdCellAddress, 'sheet'>,
	names: VsdFormulaNames,
	sheet?: VsdSheetReference,
): string {
	const unknown = (): never => {
		throw new VsdError('unsupported-formula-reference');
	};
	if (section === VSD_OBJECT_SECTION) return vsdObjectCell(row, cell)?.name ?? unknown();
	if (isGeometry(section)) {
		const name = (row ? GEOMETRY_CELLS : GEOMETRY_FLAGS)[cell] ?? unknown();
		return `Geometry${section - FIRST_GEOMETRY + 1}.${name}${row || ''}`;
	}
	const place = VSD_ROW_SECTIONS.find((item) => item.section === section) ?? unknown();
	const name = place.cells[cell];
	if (!name || name === '-') return unknown();
	if (place.named) {
		const own = names.rowName(sheet, section, row);
		if (own !== undefined) {
			return `${place.name}.${own}${cell === place.first ? '' : `.${name}`}`;
		}
		if (place.name === 'Connections') return `${place.name}.${name}${row + 1}`;
		return unknown();
	}
	if (place.name === 'Scratch') return `${place.name}.${name}${row + 1}`;
	return `${place.name}.${name}${row ? `[${row + 1}]` : ''}`;
}

/** Text of a formula tree. */
export function writeVsdFormula(node: VsdFormulaNode, names: VsdFormulaNames): string {
	const write = (item: VsdFormulaNode, depth: number): string => {
		if (depth > MAX_NODES) throw new VsdError('formula-budget');
		switch (item.kind) {
			case 'number':
				return numberText(item.value, item.unit, item.power);
			case 'boolean':
				return item.value ? 'TRUE' : 'FALSE';
			case 'text':
				return `"${item.value.replaceAll('"', '""')}"`;
			case 'missing':
				return '';
			case 'sheet':
				return `${sheetText({ kind: 'shape', id: item.sheet }, { ...names, sheet: -1 })}SheetRef()`;
			case 'cell':
				return cellText(item, names);
			case 'negate':
				return `-${write(item.operand, depth + 1)}`;
			case 'group':
				return `(${write(item.operand, depth + 1)})`;
			case 'binary':
				return `${write(item.left, depth + 1)}${item.operator}${write(item.right, depth + 1)}`;
			case 'call':
				return `${item.name}(${item.arguments.map((child) => write(child, depth + 1)).join(',')})`;
			case 'points':
				return `${item.name}(${item.values.map((value) => formatVsdNumber(value)).join(', ')})`;
		}
	};
	return write(node, 0);
}

function cellText(node: Extract<VsdFormulaNode, { kind: 'cell' }>, names: VsdFormulaNames): string {
	// `GetRef` always stores a sheet, which is left out for the formula's own.
	const own = node.sheet?.kind === 'shape' && node.sheet.id === names.sheet;
	const sheet = own ? undefined : node.sheet;
	const text = `${sheetText(sheet, names)}${vsdCellName(node.address, names, sheet)}`;
	return node.byName ? `GetRef(${text})` : text;
}

/** Text of a stored formula, without a leading equals sign. */
export function decompileVsdFormula(formula: Uint8Array, names: VsdFormulaNames): string {
	return writeVsdFormula(parseVsdFormula(formula), names);
}

const UNIT_NAMES = new Map<string, number>([
	['acre', 0x24],
	['ha', 0x25],
	['ew', 0x2b],
	['ed', 0x2c],
	['eh', 0x2d],
	['em', 0x2e],
	['es', 0x2f],
	['dt', 0x30],
	['pt', 0x32],
	['p', 0x33],
	['d', 0x35],
	['c', 0x36],
	['dp', 0x3f],
	['dl', 0x40],
	['in', 0x41],
	['ft', 0x42],
	['mi', 0x44],
	['cm', 0x45],
	['mm', 0x46],
	['m', 0x47],
	['km', 0x48],
	['yd', 0x4b],
	['nm', 0x4c],
	['da', 0x50],
	['deg', 0x51],
	['rad', 0x53],
]);

const UNSCALED = new Set([0x30, 0x3f, 0x40, 0x50]);

const NUMBER = /(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/iy;
const UNIT = /\s*([a-z]+)(?![\p{L}\p{N}_.!([])/iuy;
/** `1 p 6` and `1c6`: picas and points, ciceros and didots. */
const PAIR = /\s*([pc])\s*((?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)(?:\s*(pt|d)(?![\p{L}\p{N}_.!([]))?/iuy;
const SPACE = /\s+/y;
const NAME = /[\p{L}_][\p{L}\p{N}_.]*/uy;

/** Find a cell by the name that formulas use, on a sheet that `names` describes. */
export function resolveVsdCell(
	text: string,
	names: VsdFormulaNames,
	sheet?: VsdSheetReference,
): Omit<VsdCellAddress, 'sheet'> {
	const cell = vsdObjectCellByName(text);
	if (cell) return { section: VSD_OBJECT_SECTION, row: cell.row, cell: cell.cell };
	const unknown = (): never => {
		throw new VsdError('unknown-formula-cell');
	};
	const [head = '', ...rest] = text.split('.');
	const geometry = /^geometry(\d+)$/i.exec(head);
	const lower = rest.join('.').toLowerCase();
	if (geometry) {
		const section = FIRST_GEOMETRY - 1 + Number(geometry[1]);
		if (!isGeometry(section)) return unknown();
		const flag = GEOMETRY_FLAGS.findIndex((name) => name.toLowerCase() === lower);
		if (flag >= 0) return { section, row: 0, cell: flag };
		const place = /^([xya-e])(\d+)$/.exec(lower);
		const number = place ? GEOMETRY_CELLS.indexOf(place[1]!.toUpperCase()) : -1;
		if (number < 0) return unknown();
		return { section, row: Number(place![2]), cell: number };
	}
	const place = VSD_ROW_SECTIONS.find((item) => item.name.toLowerCase() === head.toLowerCase());
	if (!place || !lower) return unknown();
	const at = (name: string): number =>
		place.cells.findIndex((item) => item !== '-' && item.toLowerCase() === name);
	if (place.named) {
		const positioned = place.name === 'Connections' || place.name === 'Controls';
		const numbered = positioned && /^([xy]|dir[xy]|[a-d])([1-9]\d*)$/.exec(lower);
		if (numbered) {
			const cells = ['a', 'b', 'c', 'd'].indexOf(numbered[1]!);
			const row = names.rowAt(sheet, place.section, Number(numbered[2]) - 1);
			if (row === undefined) return unknown();
			return { section: place.section, row, cell: cells < 0 ? at(numbered[1]!) : cells + 2 };
		}
		// A row's name may itself contain points.
		for (const length of [rest.length, rest.length - 1]) {
			const name = rest.slice(0, length).join('.');
			const row = name ? names.rowNumber(sheet, place.section, name) : undefined;
			const number = length === rest.length ? (place.first ?? 0) : at(rest.at(-1)!.toLowerCase());
			if (row !== undefined && number >= 0) return { section: place.section, row, cell: number };
		}
		return unknown();
	}
	const scratch = place.name === 'Scratch' ? /^([xyabcd])([1-9]\d*)$/.exec(lower) : undefined;
	if (scratch) {
		return { section: place.section, row: Number(scratch[2]) - 1, cell: at(scratch[1]!) };
	}
	const indexed = /^([a-z]+)(?:\[([1-9]\d*)\])?$/.exec(lower);
	const number = indexed && place.name !== 'Scratch' ? at(indexed[1]!) : -1;
	if (number < 0) return unknown();
	return { section: place.section, row: Number(indexed![2] ?? 1) - 1, cell: number };
}

class Parser {
	#at = 0;
	#depth = 0;

	constructor(
		readonly text: string,
		readonly names: VsdFormulaNames,
	) {}

	#match(pattern: RegExp): RegExpExecArray | undefined {
		pattern.lastIndex = this.#at;
		const match = pattern.exec(this.text);
		if (match) this.#at = pattern.lastIndex;
		return match ?? undefined;
	}

	#skip(): void {
		this.#match(SPACE);
	}

	#take(text: string): boolean {
		this.#skip();
		if (!this.text.startsWith(text, this.#at)) return false;
		this.#at += text.length;
		return true;
	}

	#fail(reason = 'invalid-formula'): never {
		throw new VsdError(reason);
	}

	parse(): VsdFormulaNode {
		this.#take('=');
		const node = this.#binary(1);
		this.#skip();
		if (this.#at !== this.text.length) this.#fail();
		return node;
	}

	#binary(least: number): VsdFormulaNode {
		if (++this.#depth > MAX_DEPTH) this.#fail('formula-budget');
		let left = this.#unary();
		for (;;) {
			this.#skip();
			// Two-character operators come first.
			const found = [...OPERATORS]
				.sort((a, b) => b[1].length - a[1].length)
				.find(([, text]) => this.text.startsWith(text, this.#at));
			if (!found || found[2] < least) break;
			this.#at += found[1].length;
			const right = this.#binary(found[2] + 1);
			left = { kind: 'binary', operator: found[1], left, right };
		}
		this.#depth--;
		return left;
	}

	#unary(): VsdFormulaNode {
		let negative = false;
		for (;;) {
			if (this.#take('-')) negative = !negative;
			else if (!this.#take('+')) break;
		}
		const node = this.#primary();
		if (!negative) return node;
		// A sign belongs to the number itself.
		if (node.kind === 'number') return { ...node, value: -node.value };
		return { kind: 'negate', operand: node };
	}

	#primary(): VsdFormulaNode {
		if (this.#take('(')) {
			const operand = this.#binary(1);
			if (!this.#take(')')) this.#fail();
			return { kind: 'group', operand };
		}
		this.#skip();
		const char = this.text[this.#at] ?? '';
		if (char === '"') return { kind: 'text', value: this.#quoted('"') };
		if (/[\d.]/.test(char)) return this.#number();
		return this.#named();
	}

	#quoted(quote: string): string {
		let value = '';
		this.#at++;
		for (;;) {
			const end = this.text.indexOf(quote, this.#at);
			if (end < 0) this.#fail();
			value += this.text.slice(this.#at, end);
			this.#at = end + 1;
			if (this.text[this.#at] !== quote) break;
			value += quote;
			this.#at++;
		}
		if (/\0/.test(value)) this.#fail();
		return value;
	}

	#plain(): number {
		const match = this.#match(NUMBER);
		if (!match) this.#fail();
		return Number(match[0]);
	}

	#unit(): number | undefined {
		const start = this.#at;
		if (this.#take('%')) return 0x21;
		const match = this.#match(UNIT);
		const unit = match && UNIT_NAMES.get(match[1]!.toLowerCase());
		if (unit === undefined) this.#at = start;
		return unit;
	}

	#number(): VsdFormulaNode {
		let value = this.#plain();
		let start = this.#at;
		// `1 1/2 in`
		const fraction = this.#match(/\s+(\d+)\/(\d+)(?![\d.])/y);
		if (fraction) {
			value += Number(fraction[1]) / Number(fraction[2]);
			if (this.#unit() !== 0x41) this.#fail('unsupported-formula-number');
			return { kind: 'number', value, unit: 0x49 };
		}
		const angle = this.#angle(value);
		if (angle !== undefined) return { kind: 'number', value: angle, unit: UNIT_DEGREES_MINUTES };
		const pair = this.#match(PAIR);
		if (pair) {
			const [code, part] = pair[1]!.toLowerCase() === 'p' ? [0x31, 0x32] : [0x34, 0x35];
			if (pair[3] && UNIT_NAMES.get(pair[3].toLowerCase()) !== part) this.#fail();
			const whole = VSD_UNITS.get(code!)!.size;
			return { kind: 'number', value: value * whole + Number(pair[2]) * VSD_UNITS.get(part!)!.size, unit: code! };
		}
		const square = !!this.#match(/\s*sq(?=\s)/iy);
		const unit = this.#unit();
		if (unit === undefined) {
			this.#at = start;
			return { kind: 'number', value, unit: 0x20 };
		}
		start = this.#at;
		if (unit === 0x42) {
			// `5 ft 3 in`, where the last unit may be left out.
			this.#skip();
			if (/[\d.]/.test(this.text[this.#at] ?? '')) {
				const inches = this.#plain();
				const last = this.#unit();
				if (last !== undefined && last !== 0x41) this.#fail();
				return { kind: 'number', value: value * 12 + inches, unit: UNIT_FEET_INCHES };
			}
			this.#at = start;
		}
		// The units of the drawing are stored as the internal ones.
		const size = UNSCALED.has(unit) ? 1 : VSD_UNITS.get(unit)!.size;
		const area = VSD_AREA_UNITS.get(unit);
		// Visio does not know `sq pt` either; it writes `pt^2`.
		if (square && (area || PLAIN_POWER.has(unit))) this.#fail();
		if (area) {
			return { kind: 'number', value: value * area, unit, power: 2 };
		}
		const power = square ? 2 : unit === 0x21 ? 1 : Number(this.#match(/\s*\^\s*([2-9])(?![\d.])/y)?.[1] ?? 1);
		if (power !== 1) return { kind: 'number', value: value * size ** power, unit, power };
		return { kind: 'number', value: value * size, unit };
	}

	/** `10 ° 30 ' 15 "`, or its last part or two. */
	#angle(first: number): number | undefined {
		const { size } = VSD_UNITS.get(UNIT_DEGREES_MINUTES)!;
		const parts = /\s*(?:(?:°|deg\.?(?=\s*\d+\.?\d*\s*['"]))\s*(?:(\d+)\s*'\s*)?(?:(\d+\.?\d*)\s*")?|'\s*(?:(\d+\.?\d*)\s*")?|")/iy;
		const start = this.#at;
		const match = this.#match(parts);
		if (!match) return undefined;
		const mark = this.text.slice(start).trimStart()[0];
		const [minutes = 0, seconds = 0, last = 0] = match.slice(1).map((part) => Number(part ?? 0));
		// Added up part by part, which tells in the last digits.
		const angle = (degrees: number, min: number, sec: number): number =>
			degrees * size + min * (size / 60) + sec * (size / 3600);
		if (mark === "'") return angle(0, first, last);
		return mark === '"' ? angle(0, 0, first) : angle(first, minutes, seconds);
	}

	#sheet(): { sheet: VsdSheetReference | undefined } | undefined {
		const start = this.#at;
		let name: string | undefined;
		if (this.text[this.#at] === "'") name = this.#quoted("'");
		else name = this.#match(NAME)?.[0];
		if (name === undefined || this.text[this.#at] !== '!') {
			this.#at = start;
			return undefined;
		}
		this.#at++;
		const lower = name.toLowerCase();
		if (lower === 'pages' || lower === 'masters') this.#fail('unsupported-formula-reference');
		if (lower === 'thepage') return { sheet: { kind: 'shape', id: 0 } };
		if (lower === 'thedoc') return { sheet: { kind: 'document' } };
		if (lower === 'styles') {
			const style = this.text[this.#at] === "'" ? this.#quoted("'") : this.#match(/[^!]+/y)?.[0];
			if (!style || this.text[this.#at] !== '!') this.#fail();
			this.#at++;
			const id = this.names.styleId(style);
			if (id === undefined) this.#fail('unknown-formula-sheet');
			return { sheet: { kind: 'style', id } };
		}
		const numbered = /^sheet\.(\d+)$/i.exec(name);
		const id = numbered ? Number(numbered[1]) : this.names.shapeId(name);
		// The names of other shapes and pages are checked by the caller's `shapeName`.
		if (id === undefined || !id) this.#fail('unknown-formula-sheet');
		return { sheet: { kind: 'shape', id } };
	}

	#named(): VsdFormulaNode {
		const found = this.#sheet();
		const name = this.#match(NAME)?.[0];
		if (!name) this.#fail();
		if (!found) {
			if (this.#take('(')) return this.#call(name);
			if (/^(true|false)$/i.test(name)) return { kind: 'boolean', value: /^t/i.test(name) };
		}
		if (found?.sheet?.kind === 'shape' && /^sheetref$/i.test(name) && this.#take('(')) {
			if (!this.#take(')')) this.#fail();
			return { kind: 'sheet', sheet: found.sheet.id };
		}
		const index = this.#match(/\[\d+\]/y)?.[0] ?? '';
		const address = resolveVsdCell(name + index, this.names, found?.sheet);
		return { kind: 'cell', address, ...(found?.sheet ? { sheet: found.sheet } : {}) };
	}

	#call(name: string): VsdFormulaNode {
		const items: VsdFormulaNode[] = [];
		if (!this.#take(')')) {
			for (;;) {
				this.#skip();
				if (this.text[this.#at] === ',' || this.text[this.#at] === ')') items.push({ kind: 'missing' });
				else items.push(this.#binary(1));
				if (this.#take(')')) break;
				if (!this.#take(',')) this.#fail();
			}
		}
		const upper = name.toUpperCase();
		if (upper === 'IF') {
			if (items.length !== 3 || items[0]!.kind === 'missing') this.#fail('formula-arguments');
			// Visio stores what a left out branch means.
			const [test, yes, no] = items as [VsdFormulaNode, VsdFormulaNode, VsdFormulaNode];
			const branch = (node: VsdFormulaNode, value: boolean): VsdFormulaNode =>
				node.kind === 'missing' ? { kind: 'boolean', value } : node;
			return { kind: 'call', name: upper, arguments: [test, branch(yes, true), branch(no, false)] };
		}
		if (upper === 'AND' || upper === 'OR') {
			if (!items.length || items.some(({ kind }) => kind === 'missing')) this.#fail('formula-arguments');
			return { kind: 'call', name: upper, arguments: items };
		}
		if (upper === 'GETREF') {
			const [cell] = items;
			if (items.length !== 1 || cell?.kind !== 'cell' || cell.byName) this.#fail('formula-arguments');
			return { ...cell, byName: true };
		}
		const info = vsdFunctionByName(name);
		if (!info) this.#fail('unknown-formula-function');
		if (items.length < info.least || (!info.variadic && items.length > info.least)) {
			this.#fail('formula-arguments');
		}
		return { kind: 'call', name: info.name, arguments: items };
	}
}

/** Read the text of a formula into its tree. */
export function readVsdFormulaText(text: unknown, names: VsdFormulaNames): VsdFormulaNode {
	if (typeof text !== 'string' || text.length > MAX_FORMULA_TEXT) throw new VsdError('invalid-formula');
	return new Parser(text, names).parse();
}

function number(value: number, unit: number, power = 1): Uint8Array {
	if (power !== 1) return joinBytes([Uint8Array.of(0x29), f64(value), Uint8Array.of(unit, power)]);
	const whole = unit === 0x20 && Number.isInteger(value) && value >= 0 && value <= 0xffff;
	if (whole && !Object.is(value, -0)) return Uint8Array.of(0x62, value & 0xff, value >>> 8);
	return joinBytes([Uint8Array.of(unit), f64(value)]);
}

function reference(
	node: Extract<VsdFormulaNode, { kind: 'cell' }>,
	names: VsdFormulaNames,
): Uint8Array {
	const { address, sheet, byName } = node;
	const { section, row, cell } = address;
	const tail = joinBytes([u32(row), Uint8Array.of(section, cell, 0xc0)]);
	if (byName && sheet?.kind !== 'style' && sheet?.kind !== 'document') {
		const id = sheet ? sheet.id : names.sheet;
		return joinBytes([Uint8Array.of(0x76, 0, 1), u32(0xffffffff, id), tail]);
	}
	if (sheet && sheet.kind !== 'shape') {
		const kind = sheet.kind === 'style' ? 3 : 4;
		const id = sheet.kind === 'style' ? sheet.id : 0;
		return joinBytes([Uint8Array.of(0x76, kind, byName ? 1 : 0), u32(0xffffffff, id), tail]);
	}
	if (section === VSD_OBJECT_SECTION) {
		const code = vsdObjectCell(row, cell)?.code;
		if (code === undefined) throw new VsdError('unsupported-formula-reference');
		const head = Uint8Array.of(sheet && sheet.id !== names.sheet ? 0x74 : 0x75, code & 0xff, code >>> 8, 0, 0x60);
		return head[0] === 0x75 ? head : joinBytes([head, u32(sheet!.id)]);
	}
	return sheet
		? joinBytes([Uint8Array.of(0x70), u32(sheet.id), tail])
		: joinBytes([Uint8Array.of(0x72), tail]);
}

const jump = (code: number, distance: number): Uint8Array =>
	joinBytes([Uint8Array.of(code), u32(distance)]);
const JUMP = 5;

/** Bytes of a formula tree without the end token. */
function encode(node: VsdFormulaNode, names: VsdFormulaNames): Uint8Array {
	const each = (items: readonly VsdFormulaNode[]): Uint8Array[] =>
		items.map((item) => encode(item, names));
	switch (node.kind) {
		case 'number':
			return number(node.value, node.unit, node.power);
		case 'boolean':
			return Uint8Array.of(0x61, +node.value);
		case 'text':
			return vsdFormulaCode.text(node.value);
		case 'sheet':
			return joinBytes([
				Uint8Array.of(0x76, 0, WHOLE_SHEET),
				u32(0, node.sheet, 0xffffffff),
				Uint8Array.of(0xff, 0xff, 0),
			]);
		case 'missing':
			return Uint8Array.of(0xe5);
		case 'cell':
			return reference(node, names);
		case 'negate':
			return joinBytes([encode(node.operand, names), Uint8Array.of(NEGATE)]);
		case 'group':
			return joinBytes([encode(node.operand, names), Uint8Array.of(0xe4)]);
		case 'binary': {
			const code = OPERATORS.find(([, text]) => text === node.operator)![0];
			return joinBytes([...each([node.left, node.right]), Uint8Array.of(code)]);
		}
		case 'points':
			throw new VsdError('unsupported-formula-token');
		case 'call':
			break;
	}
	const items = each(node.arguments);
	if (node.name === 'IF') {
		const [test, yes, no] = items as [Uint8Array, Uint8Array, Uint8Array];
		const last = JUMP + 1 + no.length + 1;
		return joinBytes([
			test,
			jump(0xa2, JUMP * 2 + yes.length + last),
			jump(0xa0, JUMP + yes.length + JUMP),
			yes,
			jump(0xa3, last),
			Uint8Array.of(0x93),
			no,
			Uint8Array.of(0x90),
		]);
	}
	if (node.name === 'AND' || node.name === 'OR') {
		const code = node.name === 'AND' ? 0xa0 : 0xa1;
		let rest = JUMP;
		const parts: Uint8Array[] = [];
		for (let i = items.length - 1; i >= 0; i--) {
			parts.unshift(items[i]!);
			rest += items[i]!.length;
			if (i) {
				rest += JUMP;
				parts.unshift(jump(code, rest));
			}
		}
		return joinBytes([...parts, jump(node.name === 'AND' ? 0x91 : 0x92, items.length * 2 - 1)]);
	}
	const info = vsdFunctionByName(node.name)!;
	const head = info.variadic ? jump(info.token, items.length) : Uint8Array.of(info.token);
	return joinBytes([...items, head, Uint8Array.of(info.number & 0xff, info.number >>> 8, 0, 0x40)]);
}

/** Bytes of a formula as Visio stores them. */
export function encodeVsdFormula(node: VsdFormulaNode, names: VsdFormulaNames): Uint8Array {
	return joinBytes([encode(node, names), Uint8Array.of(END)]);
}

export function compileVsdFormula(text: string, names: VsdFormulaNames): Uint8Array {
	return encodeVsdFormula(readVsdFormulaText(text, names), names);
}

/** Cells that a formula reads; `GetRef` does not read the cell that it names. */
export function vsdFormulaReferences(
	node: VsdFormulaNode,
): Extract<VsdFormulaNode, { kind: 'cell' }>[] {
	const found: Extract<VsdFormulaNode, { kind: 'cell' }>[] = [];
	const visit = (item: VsdFormulaNode): void => {
		if (item.kind === 'cell') {
			if (!item.byName) found.push(item);
		}
		else if (item.kind === 'negate' || item.kind === 'group') visit(item.operand);
		else if (item.kind === 'binary') {
			visit(item.left);
			visit(item.right);
		} else if (item.kind === 'call') item.arguments.forEach(visit);
	};
	visit(node);
	return found;
}

/** Names of the functions that a formula calls. */
export function vsdFormulaCalls(node: VsdFormulaNode): string[] {
	if (node.kind === 'negate' || node.kind === 'group') return vsdFormulaCalls(node.operand);
	if (node.kind === 'binary') return [...vsdFormulaCalls(node.left), ...vsdFormulaCalls(node.right)];
	return node.kind === 'call' ? [node.name, ...node.arguments.flatMap(vsdFormulaCalls)] : [];
}

/** Whether a stored formula asks for the box around its shape. */
export function vsdFormulaAsksBounds(formula: Uint8Array): boolean {
	try {
		return vsdFormulaCalls(parseVsdFormula(formula)).some((name) => name.startsWith('BOUNDINGBOX'));
	} catch (error) {
		if (error instanceof VsdError) return false;
		throw error;
	}
}

/** Ids of the shapes that a formula names as a whole. */
export function vsdFormulaSheets(node: VsdFormulaNode): number[] {
	if (node.kind === 'sheet') return [node.sheet];
	if (node.kind === 'negate' || node.kind === 'group') return vsdFormulaSheets(node.operand);
	if (node.kind === 'binary') return [...vsdFormulaSheets(node.left), ...vsdFormulaSheets(node.right)];
	return node.kind === 'call' ? node.arguments.flatMap(vsdFormulaSheets) : [];
}
