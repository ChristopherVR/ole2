/**
 * Write table styles, and give a table the look of its style. Word takes text
 * formatting from the style of a table, but for shading and the borders of
 * parts it reads only what each cell says, so the look is worked out here and
 * written into the cells as Word does ([MS-DOC] "Applying Properties").
 *
 * @module doc-edit-table-styles
 */
import { refuse } from './doc-edit-error.js';
import { borderOperand, characterEdits, colorRef, integer, paragraphEdits } from './doc-edit-format.js';
import type { CharacterFormatContext, ParagraphFormatContext } from './doc-edit-format.js';
import type { DocBorderInput, DocCharacterFormatChange, DocParagraphFormatChange, DocShadingInput } from './doc-edit-format-types.js';
import { concatBytes, editGrpprl, joinPrls, prl, prl16, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';
import type { DocStyle } from './doc-styles.js';
import type { Tap } from './doc-edit-tap.js';
import {
	BASE_BORDERS, COLUMN_BANDS, CONDITIONS, EDGES, PART_BORDERS, PART_SHADING, ROW_BANDS, TABLE_PARTS, tableLookBits, VERTICAL_ALIGN,
} from './doc-table-styles.js';
import type { DocTableEdge, DocTablePart, DocTableStyleOptions } from './doc-table-styles.js';

/** Look of a whole table or of one of its parts. `null` takes a property away; left out it stays. */
export interface DocTableLookChange {
	borders?: { [K in DocTableEdge]?: DocBorderInput | null | undefined } | null | undefined;
	shading?: DocShadingInput | null | undefined;
	verticalAlign?: 'top' | 'center' | 'bottom' | null | undefined;
}

export interface DocTablePartChange extends DocTableLookChange {
	character?: DocCharacterFormatChange | undefined;
	paragraph?: Omit<DocParagraphFormatChange, 'styleId'> | undefined;
}

export interface DocTableStyleChange extends DocTableLookChange {
	/** 1 to 3. */
	rowsPerBand?: number | undefined;
	columnsPerBand?: number | undefined;
	/** `null` removes the formatting of a part. */
	parts?: { [K in DocTablePart]?: DocTablePartChange | null | undefined } | undefined;
}

export interface DocApplyTableStyleOptions extends Partial<DocTableStyleOptions> {
	/** Table style (istd); the one the table has when left out. */
	styleId?: number | undefined;
	/** Take away direct text formatting of the kinds the style sets, so that the style shows. */
	replaceText?: boolean | undefined;
}

const NO_LINE = [0, 0, 0, 0xff, 0, 0, 0, 0];
const CLEARED = Array.from({ length: 8 }, () => 0xff);
const NONE = new Uint8Array(0);
const ORDER = Object.values(TABLE_PARTS) as number[];
const cnfcOf = (p: RawPrl) => p.bytes[3]! | (p.bytes[4]! << 8);

function keys(value: unknown, allowed: readonly string[]): void {
	if (value === null || typeof value !== 'object' || Object.keys(value).some((key) => !allowed.includes(key))) refuse('invalid-formatting');
}

const shadingOperand = (s: DocShadingInput): number[] => {
	const pattern = integer(s.pattern, 0, 62);
	return [...colorRef(s.foreground), ...colorRef(s.background), pattern, 0];
};

const LOOK = ['borders', 'shading', 'verticalAlign'];

/** Shading and alignment records, which the whole table and its parts share. */
function lookEdits(change: DocTableLookChange): { remove: number[]; add?: Uint8Array }[] {
	const out: { remove: number[]; add?: Uint8Array }[] = [];
	if (change.shading !== undefined) out.push({ remove: [PART_SHADING], ...(change.shading && { add: prl(PART_SHADING, 10, ...shadingOperand(change.shading)) }) });
	if (change.verticalAlign !== undefined) {
		const at = change.verticalAlign === null ? -1 : ['top', 'center', 'bottom'].indexOf(change.verticalAlign);
		if (change.verticalAlign !== null && at < 0) refuse('invalid-formatting');
		out.push({ remove: [VERTICAL_ALIGN], ...(at >= 0 && { add: prl(VERTICAL_ALIGN, at) }) });
	}
	return out;
}

function partBorders(change: DocTableLookChange) {
	if (change.borders === undefined) return [];
	if (change.borders === null) return [{ remove: [...PART_BORDERS] }];
	keys(change.borders, EDGES);
	return EDGES.flatMap((edge, i) => {
		const line = change.borders![edge];
		return line === undefined ? [] : [{ remove: [PART_BORDERS[i]!], add: prl(PART_BORDERS[i]!, 8, ...(line === null ? CLEARED : borderOperand(line))) }];
	});
}

/** Change the records of one part inside a property list; the parts are kept in the order they apply in. */
function editPart(grpprl: Uint8Array, opcode: number, cnfc: number, edit: ((inner: Uint8Array) => Uint8Array) | null): Uint8Array {
	const prls = splitPrls(grpprl);
	const mine = prls.filter((p) => p.opcode === opcode && cnfcOf(p) === cnfc);
	const inner = edit ? edit(joinPrls(mine.flatMap((p) => splitPrls(p.bytes.subarray(5))))) : NONE;
	if (inner.length + 2 > 255) refuse('formatting-too-large');
	const others = prls.filter((p) => !mine.includes(p));
	const made = inner.length ? concatBytes([prl(opcode, inner.length + 2, cnfc, cnfc >> 8), inner]) : undefined;
	const after = others.findIndex((p) => p.opcode === opcode && ORDER.indexOf(cnfcOf(p)) > ORDER.indexOf(cnfc));
	const last = others.map((p) => p.opcode === opcode).lastIndexOf(true);
	const at = after >= 0 ? after : last >= 0 ? last + 1 : others.length;
	return concatBytes([...others.slice(0, at).map((p) => p.bytes), ...(made ? [made] : []), ...others.slice(at).map((p) => p.bytes)]);
}

/** Apply a change to the table, paragraph or character list of a table style. */
export function editTableStyle(kind: keyof typeof CONDITIONS, grpprl: Uint8Array, change: DocTableStyleChange, character: CharacterFormatContext, paragraph: ParagraphFormatContext): Uint8Array {
	keys(change, [...LOOK, 'rowsPerBand', 'columnsPerBand', 'parts']);
	let out = grpprl;
	if (kind === 'table') {
		const edits = lookEdits(change);
		for (const [key, opcode] of [['rowsPerBand', ROW_BANDS], ['columnsPerBand', COLUMN_BANDS]] as const) {
			if (change[key] !== undefined) edits.push({ remove: [opcode], add: prl(opcode, integer(change[key], 1, 3)) });
		}
		if (change.borders === null) edits.push({ remove: [BASE_BORDERS, 0xd605] });
		else if (change.borders !== undefined) {
			keys(change.borders, EDGES);
			const old = splitPrls(grpprl).filter((p) => p.opcode === BASE_BORDERS).at(-1)?.bytes;
			const lines = EDGES.flatMap((edge, i) => {
				const line = change.borders![edge];
				return line === undefined ? (old && old.length >= 51 ? [...old.subarray(3 + i * 8, 11 + i * 8)] : NO_LINE) : line === null ? NO_LINE : borderOperand(line);
			});
			edits.push({ remove: [BASE_BORDERS, 0xd605], add: prl(BASE_BORDERS, 48, ...lines) });
		}
		out = editGrpprl(out, edits);
	}
	if (change.parts === undefined) return out;
	keys(change.parts, Object.keys(TABLE_PARTS));
	for (const [name, part] of Object.entries(change.parts) as [DocTablePart, DocTablePartChange | null | undefined][]) {
		if (part === undefined) continue;
		if (part) keys(part, [...LOOK, 'character', 'paragraph']);
		const edits = part === null ? null
			: kind === 'table' ? [...partBorders(part), ...lookEdits(part)]
				: kind === 'character' ? characterEdits(part.character ?? {}, character) : paragraphEdits(part.paragraph ?? {}, paragraph);
		if (!edits || edits.length) out = editPart(out, CONDITIONS[kind], TABLE_PARTS[name], edits && ((inner) => editGrpprl(inner, edits)));
	}
	return out;
}

interface RawLook {
	readonly borders: (Uint8Array | undefined)[];
	shading: Uint8Array | undefined;
	align: number | undefined;
}

/** The records of a style and those it is based on, sorted by part (0 for the whole table). */
export interface StyleLook {
	readonly parts: Map<number, RawLook>;
	rows: number;
	columns: number;
	/** Text properties the style sets anywhere. */
	readonly text: Set<number>;
}

export function styleLook(src: EditSource, istd: number): StyleLook {
	const { styles } = src.formatting;
	const chain: DocStyle[] = [];
	for (let at: number | undefined = istd; at !== undefined && chain.length < 64; at = styles[at]?.basedOn) {
		const style = styles[at];
		if (style?.type !== 'table' || chain.includes(style)) break;
		chain.unshift(style);
	}
	if (!chain.length) return refuse('unknown-style');
	const out: StyleLook = { parts: new Map(), rows: 1, columns: 1, text: new Set() };
	const part = (id: number): RawLook => {
		const known = out.parts.get(id) ?? { borders: [], shading: undefined, align: undefined };
		out.parts.set(id, known);
		return known;
	};
	const common = (to: RawLook, opcode: number, value: Uint8Array) => {
		if (opcode === PART_SHADING) {
			// ShdNil says nothing; ShdAuto takes the shading away.
			if (value.length >= 10 && value.subarray(0, 8).some((v) => v !== 0xff)) to.shading = value;
		} else if (opcode === VERTICAL_ALIGN) to.align = value[0];
	};
	for (const style of chain) {
		for (const s of style.tableSprms ?? []) {
			if (s.opcode === ROW_BANDS) out.rows = Math.max(1, s.operand[0] ?? 1);
			else if (s.opcode === COLUMN_BANDS) out.columns = Math.max(1, s.operand[0] ?? 1);
			else if (s.opcode === BASE_BORDERS && s.operand.length >= 48) EDGES.forEach((_, i) => { part(0).borders[i] = s.operand.slice(i * 8, i * 8 + 8); });
			else if (s.opcode === CONDITIONS.table && s.operand.length > 2) {
				const to = part(s.operand[0]! | (s.operand[1]! << 8));
				for (const p of splitPrls(s.operand.subarray(2))) {
					const edge = (PART_BORDERS as readonly number[]).indexOf(p.opcode);
					const value = p.bytes.slice(p.opcode === VERTICAL_ALIGN ? 2 : 3);
					if (edge >= 0) to.borders[edge] = value;
					else common(to, p.opcode, value);
				}
			} else if (s.operand.length) common(part(0), s.opcode, s.operand);
		}
		for (const [sprms, opcode] of [[style.paragraphSprms, CONDITIONS.paragraph], [style.characterSprms, CONDITIONS.character]] as const) {
			for (const s of sprms) {
				if (s.opcode !== opcode) out.text.add(s.opcode);
				else for (const p of splitPrls(s.operand.subarray(2))) out.text.add(p.opcode);
			}
		}
	}
	return out;
}

/** Where a cell stands in its table. */
export interface CellPlace {
	readonly row: number;
	readonly rows: number;
	/** Rows marked as headers count as the first row. */
	readonly header: boolean;
	readonly headers: number;
	readonly cell: number;
	readonly cells: number;
	readonly column: number;
}

/** The number of the band, or `undefined` for a row or column that has formatting of its own. */
const band = (at: number, first: number, size: number, own: boolean) => (own ? undefined : Math.floor((at - first) / size));

interface Region {
	readonly cnfc: number;
	/** Whether the neighbour on each side belongs to the same part. */
	readonly up: boolean;
	readonly down: boolean;
	readonly left: boolean;
	readonly right: boolean;
}

/** Parts a cell belongs to, in the order they apply. */
function regions(place: CellPlace, look: DocTableStyleOptions, style: StyleLook): Region[] {
	const { row, rows, cell, cells, column, headers } = place;
	const top = look.firstRow && place.header;
	const isLast = (r: number) => look.lastRow && r === rows - 1 && !(look.firstRow && r < headers);
	const left = look.firstColumn && cell === 0;
	const right = look.lastColumn && cell === cells - 1 && !left;
	const out: Region[] = [];
	const wide = { left: cell > 0, right: cell < cells - 1 };
	const tall = { up: row > 0, down: row < rows - 1 };
	const firstBand = look.firstRow ? headers : 0;
	const rowBand = band(row, firstBand, style.rows, top || isLast(row));
	if (look.rowBands && rowBand !== undefined) {
		const same = (r: number) => r >= firstBand && r < rows && band(r, firstBand, style.rows, isLast(r)) === rowBand;
		out.push({ cnfc: rowBand % 2 ? 0x80 : 0x40, ...wide, up: same(row - 1), down: same(row + 1) });
	}
	const firstColumn = look.firstColumn ? 1 : 0;
	const columnBand = band(column, firstColumn, style.columns, left || right);
	if (look.columnBands && columnBand !== undefined) {
		const same = (c: number, i: number) => i >= firstColumn && i < cells && band(c, firstColumn, style.columns, look.lastColumn && i === cells - 1) === columnBand;
		out.push({ cnfc: columnBand % 2 ? 0x20 : 0x10, ...tall, left: same(column - 1, cell - 1), right: same(column + 1, cell + 1) });
	}
	if (left || right) out.push({ cnfc: left ? 4 : 8, ...tall, left: false, right: false });
	if (top) out.push({ cnfc: 1, ...wide, up: row > 0, down: row + 1 < headers });
	else if (isLast(row)) out.push({ cnfc: 2, ...wide, up: false, down: false });
	const corner = (top || isLast(row)) && (left || right);
	if (corner) out.push({ cnfc: top ? (left ? 0x200 : 0x100) : left ? 0x800 : 0x400, up: false, down: false, left: false, right: false });
	return out;
}

const DROPPED_ROW = new Set([0xd605, BASE_BORDERS, 0x740a, 0x563a]);
const DROPPED_CELL = new Set([0xd620, 0xd62f, 0xd62d, 0xd62e, 0x7627]);
const DROPPED_LISTS = [0xd609, 0xd612, 0xd670, 0xd61a, 0xd61b, 0xd61c, 0xd61d, 0xd662];
/** Edges of a cell with the bits sprmTSetBrc names them by. */
const SIDES = [[0, 1, 'up', 4], [1, 2, 'left', 5], [2, 4, 'down', 4], [3, 8, 'right', 5]] as const;

/** Write the look of a style into the properties of one row. */
export function applyLook(tap: Tap, places: readonly CellPlace[], istd: number, look: DocTableStyleOptions, style: StyleLook): void {
	const styled = [...tap.row].find(([, bytes]) => opcodeOf(bytes) === 0x563a)?.[0] ?? tap.places.get(-1)! + 0.5;
	for (const [seq, bytes] of tap.row) if (DROPPED_ROW.has(opcodeOf(bytes))) tap.row.delete(seq);
	tap.row.set(styled, prl16(0x563a, istd));
	let next = Math.max(styled, ...tap.places.keys(), ...tap.row.keys()) + 1;
	const bits = tableLookBits(look);
	tap.row.set(next++, prl(0x740a, 0, 0, bits, bits >> 8));
	const base = style.parts.get(0);
	if (base?.borders.length) tap.row.set(next++, prl(BASE_BORDERS, 48, ...EDGES.flatMap((_, i) => [...(base.borders[i] ?? NO_LINE)])));
	/** Place of each different record; cells next to each other that share it are written as one range. */
	const records = new Map<string, number>();
	const add = (cell: Tap['cells'][number], opcode: number, ...rest: number[]) => {
		const bytes = prl(opcode, ...rest);
		const key = bytes.join();
		let seq = records.get(key);
		if (seq === undefined) {
			seq = next++;
			records.set(key, seq);
			tap.places.set(seq, opcode);
		}
		cell.records.set(seq, bytes);
	};
	for (const opcode of [0xd612, 0xd670]) if (!tap.places.has(-opcode)) tap.places.set(-opcode, next++);
	tap.cells.forEach((cell, i) => {
		for (const [seq, bytes] of cell.records) {
			const opcode = opcodeOf(bytes);
			if (DROPPED_CELL.has(opcode)) cell.records.delete(seq);
		}
		for (const opcode of DROPPED_LISTS) cell.arrays.delete(opcode);
		cell.tc.fill(0, 4, 20);
		const lines: (Uint8Array | undefined)[] = [];
		let shading = base?.shading;
		let align = base?.align;
		for (const region of regions(places[i]!, look, style)) {
			const part = style.parts.get(region.cnfc);
			if (!part) continue;
			shading = part.shading ?? shading;
			align = part.align ?? align;
			for (const [side, , inside, other] of SIDES) lines[side] = part.borders[region[inside] ? other : side] ?? lines[side];
		}
		for (const [side, bit] of SIDES) if (lines[side]) add(cell, 0xd62f, 11, 0, 0, bit, ...lines[side]!);
		if (align !== undefined) {
			for (const [seq, bytes] of cell.records) if (opcodeOf(bytes) === 0xd62c) cell.records.delete(seq);
			add(cell, 0xd62c, 3, 0, 0, align);
		}
		if (shading) for (const opcode of [0xd612, 0xd670]) cell.arrays.set(opcode, shading.slice(0, 10));
	});
}

const opcodeOf = (bytes: Uint8Array) => bytes[0]! | (bytes[1]! << 8);
