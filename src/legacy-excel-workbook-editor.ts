/**
 * General BIFF8 workbook editor: one place that changes cells, formulas and
 * formatting of an `XlsStreamModel` and serializes the result. The narrower
 * record-splice editors remain for the edits they can make byte-minimally.
 *
 * An editor works on its own copy of the stream. Methods throw `XlsRefusal`,
 * `XlsFormulaError` or `EditError`; the caller then discards the editor, so a
 * refused edit never reaches the document.
 *
 * @module legacy-excel-workbook-editor
 */
import { checkPhoneticRuns, encodePhonetic, keptPhonetic, readPhonetic, type XlsPhoneticInput } from './legacy-excel-phonetic.js';
import { encodeRkExact } from './legacy-excel-biff8-edit.js';
import { normalizeXlsErrorValue } from './legacy-excel-bool-error-edit.js';
import {
	FORMULA,
	inRange,
	refU,
	XlsCellTable,
	type CellItem,
} from './legacy-excel-cell-table.js';
import { compileFormula, type CompiledFormula } from './legacy-excel-formula-compile.js';
import { unshareTokens } from './legacy-excel-ptg-rewrite.js';
import { XlsReferenceTables } from './legacy-excel-reference-tables.js';
import { XlsSstEditor, type RawRun } from './legacy-excel-sst-editor.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	needsWide,
	parseXlsStream,
	rec,
	refuse,
	serializeXlsStream,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { XlsStyleEditor, type XlsFontPatch, type XlsStylePatch } from './legacy-excel-style-editor.js';
import { XlsStorages } from './legacy-excel-storages.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue, XlsRange } from './legacy-excel-workbook-types.js';

const SHRFMLA = 0x04bc;
const ARRAY = 0x0221;
const TABLE = 0x0236;
const STRING = 0x0207;
const MAX_ARRAY_CELLS = 65536;

/** One run of a rich string. Without `font` the text uses the cell's font. */
export interface XlsRichTextRun {
	text: string;
	font?: XlsFontPatch;
}

/** What to store in a cell. `formula` text may start with `=`. */
export type XlsCellContent =
	| { value: XlsCellValue }
	| { formula: string; value?: XlsCellValue }
	| { richText: readonly XlsRichTextRun[] };

interface Definition {
	record: XlsRec;
	owner: CellItem;
	range: XlsRange;
}

export function checkCell(row: number, col: number): void {
	if (!Number.isInteger(row) || row < 0 || row > 65535) refuse('invalid-cell-coordinate');
	if (!Number.isInteger(col) || col < 0 || col > 255) refuse('invalid-cell-coordinate');
}

export function checkRange(range: XlsRange): XlsRange {
	const { firstRow, lastRow, firstCol, lastCol } = range;
	checkCell(firstRow, firstCol);
	checkCell(lastRow, lastCol);
	if (lastRow < firstRow || lastCol < firstCol) refuse('invalid-range');
	return { firstRow, lastRow, firstCol, lastCol };
}

export class XlsWorkbookEditor {
	readonly stream: XlsStreamModel;
	readonly references: XlsReferenceTables;
	/** Files of embedded objects, ActiveX data and the macro project. */
	readonly storages: XlsStorages;
	#styles: XlsStyleEditor | undefined;
	#sst: XlsSstEditor | undefined;
	readonly #tables = new Map<XlsSubstream, XlsCellTable>();
	readonly #definitions = new Map<XlsSubstream, Definition[]>();
	readonly #changed = new Set<XlsSubstream>();
	#recalculate = false;

	/** `container` is the file the stream belongs to; without it, embedded objects cannot be changed. `dpi` is the resolution sizes in points are meant for. */
	constructor(workbook: Uint8Array, container?: Uint8Array, readonly dpi = 96) {
		this.storages = new XlsStorages(container ?? new Uint8Array());
		this.stream = parseXlsStream(workbook);
		this.references = new XlsReferenceTables(this.stream);
	}

	get styles(): XlsStyleEditor {
		return (this.#styles ??= new XlsStyleEditor(this.stream));
	}

	get sst(): XlsSstEditor {
		return (this.#sst ??= new XlsSstEditor(this.stream));
	}

	bounds(): XlsRec[] {
		return this.stream.globals.filter((record) => record.op === 0x0085);
	}

	/** Every cell asks for its tab, so this does not go through all records again. */
	#bound(tab: number): XlsRec | undefined {
		const { globals } = this.stream;
		const isBound = (at: number): boolean => globals[at]?.op === 0x0085;
		if (!isBound(this.#firstBound) || isBound(this.#firstBound - 1)) this.#firstBound = globals.findIndex(({ op }) => op === 0x0085);
		for (let i = 0; i <= tab; i++) if (!isBound(this.#firstBound + i)) return this.bounds()[tab];
		return globals[this.#firstBound + tab];
	}
	#firstBound = 0;

	/** Substream of a tab. Cell and layout edits need a worksheet. */
	sheet(tab: number): XlsSubstream {
		const bound = this.#bound(tab);
		const sheet = bound && this.stream.bounds.get(bound);
		if (!sheet) refuse('sheet-not-found');
		if (sheet.kind !== 0x10) refuse('sheet-not-supported');
		return sheet;
	}

	/** The cell table of a tab, for reading. */
	cells(tab: number): XlsCellTable {
		const sheet = this.sheet(tab);
		let table = this.#tables.get(sheet);
		if (!table) this.#tables.set(sheet, (table = new XlsCellTable(sheet)));
		return table;
	}

	/** The cell table of a tab, marked for rewriting. */
	table(tab: number): XlsCellTable {
		const table = this.cells(tab);
		this.#changed.add(this.sheet(tab));
		return table;
	}

	/** Replace the stored result of a formula cell. Its tokens stay as they are. */
	setResult(tab: number, item: CellItem, value: XlsCellValue): void {
		const [main, ...attached] = item.records;
		if (main?.op !== FORMULA || main.data.length < 22) refuse('malformed-records');
		const text = typeof value === 'string' && value ? stringRecords(value) : [];
		const at = attached.findIndex((record) => record.op === STRING);
		const kept = at < 0 ? attached : attached.slice(0, at);
		const data = new Uint8Array(main.data);
		data.set(cachedResult(value), 6);
		item.records = [{ op: FORMULA, data }, ...kept, ...text];
		this.table(tab);
	}

	/** Ask Excel to recalculate every formula when the file is opened. */
	recalculate(): void {
		this.#recalculate = true;
	}

	/** Records of a sheet outside embedded chart substreams, by opcode. */
	records(tab: number, op: number): XlsRec[] {
		let depth = 0;
		return this.sheet(tab).records.filter((record) => {
			if (record.op === 0x0809) depth++;
			if (record.op === 0x000a) depth--;
			return depth === 1 && record.op === op;
		});
	}

	#formulaDefinitions(tab: number): Definition[] {
		const sheet = this.sheet(tab);
		let list = this.#definitions.get(sheet);
		if (!list) {
			list = [];
			for (const owner of this.table(tab).items())
				for (const record of owner.records)
					if ([SHRFMLA, ARRAY, TABLE].includes(record.op))
						list.push({ record, owner, range: refU(record.data) });
			this.#definitions.set(sheet, list);
		}
		return list;
	}

	/** Store records at a coordinate, first releasing the cell from shared and array formulas. */
	#put(tab: number, row: number, col: number, records: XlsRec[] | undefined): void {
		const table = this.table(tab);
		const existing = table.find(row, col);
		for (const definition of [...this.#formulaDefinitions(tab)]) {
			const { record, owner, range } = definition;
			const owned = owner === existing;
			if (!owned && !inRange(range, row, col)) continue;
			if (record.op === SHRFMLA) {
				if (owned) this.#unshare(tab, definition);
				continue;
			}
			// Part of an array or data table cannot change on its own.
			if (range.firstRow !== range.lastRow || range.firstCol !== range.lastCol || !owned)
				refuse(record.op === ARRAY ? 'array-formula-range' : 'data-table-range');
			this.#forget(tab, definition);
		}
		table.put(row, col, records);
		this.recalculate();
	}

	#forget(tab: number, definition: Definition): void {
		const list = this.#formulaDefinitions(tab);
		list.splice(list.indexOf(definition), 1);
	}

	/** Give every cell of a shared formula its own tokens and drop the definition. */
	#unshare(tab: number, definition: Definition): void {
		const { record, owner, range } = definition;
		const cce = viewOf(record.data).getUint16(8, true);
		if (record.data.length < 10 + cce) refuse('malformed-records');
		const rgce = record.data.subarray(10, 10 + cce);
		const extra = record.data.subarray(10 + cce);
		for (const item of this.table(tab).items()) {
			const main = item.records[0]!;
			if (main.op !== FORMULA || main.data.length < 27) continue;
			const view = viewOf(main.data);
			if (view.getUint16(20, true) !== 5 || main.data[22] !== 0x01) continue;
			const row = view.getUint16(23, true);
			const col = view.getUint16(25, true);
			const linked =
				(row === owner.row && col === owner.first) ||
				(row === range.firstRow && col === range.firstCol);
			if (!linked || !inRange(range, item.row, item.first)) continue;
			const head = main.data.slice(0, 20);
			viewOf(head).setUint16(14, view.getUint16(14, true) & ~0x08, true);
			const tokens = unshareTokens(rgce, item.row, item.first);
			main.data = new ByteWriter().bytes(head).u16(cce).bytes(tokens).bytes(extra).done();
		}
		owner.records.splice(owner.records.indexOf(record), 1);
		this.#forget(tab, definition);
	}

	/** Give the cells of every shared formula of a sheet tokens of their own. */
	unshareAll(tab: number): void {
		for (const definition of [...this.#formulaDefinitions(tab)]) if (definition.record.op === SHRFMLA) this.#unshare(tab, definition);
	}

	/** Ranges of the array formulas and data tables of a sheet. */
	arrays(tab: number): { range: XlsRange; table: boolean }[] {
		return this.#formulaDefinitions(tab).flatMap(({ record, range }) => (record.op === SHRFMLA ? [] : [{ range, table: record.op === TABLE }]));
	}

	merges(tab: number): XlsRange[] {
		return this.records(tab, 0x00e5).flatMap(({ data }) => {
			const view = viewOf(data);
			const count = data.length < 2 ? 0 : view.getUint16(0, true);
			if (data.length !== 2 + count * 8) refuse('malformed-records');
			return Array.from({ length: count }, (_, i) => ({
				firstRow: view.getUint16(2 + i * 8, true),
				lastRow: view.getUint16(4 + i * 8, true),
				firstCol: view.getUint16(6 + i * 8, true),
				lastCol: view.getUint16(8 + i * 8, true),
			}));
		});
	}

	#merges = new Map<XlsSubstream, XlsRange[]>();

	/** Forget cached merges after changing them. */
	mergesChanged(tab: number): void {
		this.#merges.delete(this.sheet(tab));
	}

	/** Whether a coordinate is hidden behind another cell of a merged range. */
	isMergeFollower(tab: number, row: number, col: number): boolean {
		const sheet = this.sheet(tab);
		let list = this.#merges.get(sheet);
		if (!list) this.#merges.set(sheet, (list = this.merges(tab)));
		return list.some(
			(range) => inRange(range, row, col) && (row !== range.firstRow || col !== range.firstCol),
		);
	}

	/** Format of a cell, or the one a new cell gets: its row's, its column's or the default. */
	cellFormat(tab: number, row: number, col: number): number {
		const table = this.table(tab);
		const own = table.xf(row, col);
		if (own !== undefined) return own;
		const rowRecord = table.rows.get(row)?.record;
		if (rowRecord) {
			const view = viewOf(rowRecord.data);
			const xf = view.getUint16(14, true) & 0x0fff;
			if (view.getUint16(12, true) & 0x80 && this.styles.isCellFormat(xf)) return xf;
		}
		for (const { data } of this.records(tab, 0x007d)) {
			const view = viewOf(data);
			if (data.length < 10 || col < view.getUint16(0, true) || col > view.getUint16(2, true))
				continue;
			const xf = view.getUint16(6, true);
			if (this.styles.isCellFormat(xf)) return xf;
		}
		return this.styles.defaultFormat();
	}

	/** Set, create or blank one cell. Formatting is kept unless `xf` is given. */
	setCell(tab: number, row: number, col: number, content: XlsCellContent, xf?: number): void {
		checkCell(row, col);
		this.sheet(tab);
		if (xf !== undefined && (!Number.isInteger(xf) || !this.styles.isCellFormat(xf)))
			refuse('cell-format-not-found');
		const blank = 'value' in content && !('formula' in content) && content.value === null;
		if (!blank && this.isMergeFollower(tab, row, col)) refuse('merged-cell');
		const format = xf ?? this.cellFormat(tab, row, col);
		this.#put(tab, row, col, this.#records(tab, row, col, format, content));
	}

	/** Remove a cell record entirely, including its formatting. */
	removeCell(tab: number, row: number, col: number): void {
		checkCell(row, col);
		if (!this.table(tab).find(row, col)) refuse('cell-not-found');
		this.#put(tab, row, col, undefined);
	}

	#records(
		tab: number,
		row: number,
		col: number,
		xf: number,
		content: XlsCellContent,
	): XlsRec[] {
		const head = (): ByteWriter => new ByteWriter().u16(row).u16(col).u16(xf);
		if ('formula' in content) {
			if (typeof content.formula !== 'string') refuse('invalid-edit');
			this.references.scopeSheet = tab;
			const compiled = compileFormula(content.formula, this.references, { kind: 'cell', row, col });
			return formulaRecords(row, col, xf, compiled, checkValue(content.value ?? 0));
		}
		if ('richText' in content) {
			const { text, runs } = this.#richText(xf, content.richText);
			return [rec(0x00fd, head().u32(this.sst.add(text, runs, this.#phonetic(tab, row, col, text))).done())];
		}
		const value = checkValue(content.value);
		if (value === null) return [rec(0x0201, head().done())];
		if (typeof value === 'string') return [rec(0x00fd, head().u32(this.sst.add(value, [], this.#phonetic(tab, row, col, value))).done())];
		if (typeof value === 'number') {
			const rk = encodeRkExact(value);
			if (rk !== undefined) return [rec(0x027e, head().u32(rk).done())];
			return [rec(0x0203, head().f64(value).done())];
		}
		if (typeof value === 'boolean') return [rec(0x0205, head().u8(value ? 1 : 0).u8(0).done())];
		return [rec(0x0205, head().u8(errorCode(value.error)).u8(1).done())];
	}

	/** Index of the shared string in a cell. */
	#stringAt(tab: number, row: number, col: number): number | undefined {
		const record = this.table(tab).find(row, col)?.records[0];
		return record?.op === 0x00fd && record.data.length >= 10 ? viewOf(record.data).getUint32(6, true) : undefined;
	}

	/** Guides that still fit when a cell gets another text. */
	#phonetic(tab: number, row: number, col: number, text: string): Uint8Array | undefined {
		const index = this.#stringAt(tab, row, col);
		const old = index === undefined ? undefined : this.sst.extended(index);
		return old && keptPhonetic(old.data, old.text, text);
	}

	/** Set the phonetic guides of a cell with text; `null` removes them. */
	setPhonetic(tab: number, row: number, col: number, input: XlsPhoneticInput | null, text: string): void {
		const index = this.#stringAt(tab, row, col);
		if (index === undefined) refuse('phonetic-needs-text');
		const known = this.sst.extended(index);
		const old = known && readPhonetic(known.data, known.text.length);
		let data: Uint8Array | undefined;
		if (input) {
			const runs = checkPhoneticRuns(input.runs, text);
			let font = known && old ? viewOf(known.data).getUint16(4, true) : undefined;
			if (font === undefined || input.font) {
				const base = this.styles.baseFont(this.cellFormat(tab, row, col));
				font = font === undefined
					? this.styles.font(base, { size: Math.max(1, Math.round(this.styles.fontSize(base) / 2)), ...input.font }).index
					: this.styles.font(font, input.font!).index;
			}
			data = encodePhonetic(runs, text.length, input.type ?? old?.type ?? 'fullwidthKatakana', input.alignment ?? old?.alignment ?? 'left', font);
		}
		const record = this.table(tab).find(row, col)!.records[0]!;
		const next = record.data.slice();
		viewOf(next).setUint32(6, this.sst.add(text, this.sst.runs(index), data), true);
		this.#put(tab, row, col, [rec(0x00fd, next)]);
	}

	/** Formatting runs of a rich string; the first run without a font needs no entry. */
	#richText(xf: number, parts: readonly XlsRichTextRun[]): { text: string; runs: RawRun[] } {
		if (!Array.isArray(parts) || parts.length === 0) refuse('invalid-rich-text');
		const format = this.stream.globals.filter((record) => record.op === 0x00e0)[xf]!;
		const base = viewOf(format.data).getUint16(0, true);
		let text = '';
		let current = base;
		const runs: RawRun[] = [];
		for (const part of parts) {
			if (typeof part?.text !== 'string') refuse('invalid-rich-text');
			if (!part.text) continue;
			const font = part.font ? this.styles.font(base, part.font).index : base;
			if (font !== current) runs.push({ start: text.length, font });
			current = font;
			text += part.text;
			if (text.length > 32767) refuse('string-too-long');
		}
		if (runs.length > 0xffff) refuse('invalid-rich-text');
		return { text, runs };
	}

	/** Enter one formula over a range as an array formula. */
	setArrayFormula(
		tab: number,
		range: XlsRange,
		formula: string,
		values?: readonly (readonly XlsCellValue[])[],
	): void {
		const { firstRow, lastRow, firstCol, lastCol } = checkRange(range);
		if ((lastRow - firstRow + 1) * (lastCol - firstCol + 1) > MAX_ARRAY_CELLS)
			refuse('invalid-range');
		if (typeof formula !== 'string') refuse('invalid-edit');
		if (this.merges(tab).some((merge) => overlaps(merge, range))) refuse('merged-cell');
		this.clear(tab, range);
		this.references.scopeSheet = tab;
		const compiled = compileFormula(formula, this.references, { kind: 'array', row: firstRow, col: firstCol });
		const link: CompiledFormula = {
			rgce: new ByteWriter().u8(0x01).u16(firstRow).u16(firstCol).done(),
			extra: new Uint8Array(),
			volatile: false,
		};
		const definition = rec(
			ARRAY,
			new ByteWriter()
				.u16(firstRow)
				.u16(lastRow)
				.u8(firstCol)
				.u8(lastCol)
				.u16(0x0001)
				.u32(0)
				.u16(compiled.rgce.length)
				.bytes(compiled.rgce)
				.bytes(compiled.extra)
				.done(),
		);
		if (definition.data.length > MAX_RECORD_DATA) refuse('formula-too-long');
		for (let row = firstRow; row <= lastRow; row++) {
			for (let col = firstCol; col <= lastCol; col++) {
				const value = checkValue(values?.[row - firstRow]?.[col - firstCol] ?? 0);
				const xf = this.cellFormat(tab, row, col);
				const records = formulaRecords(row, col, xf, link, value);
				if (row === firstRow && col === firstCol) records.splice(1, 0, definition);
				this.table(tab).put(row, col, records);
			}
		}
		this.#definitions.delete(this.sheet(tab));
		this.recalculate();
	}

	/**
	 * Blank the cells of a range, keeping their formats. Array formulas and data
	 * tables must lie completely inside it.
	 */
	clear(tab: number, range: XlsRange): void {
		const area = checkRange(range);
		const table = this.table(tab);
		for (const definition of [...this.#formulaDefinitions(tab)]) {
			if (!overlaps(definition.range, area)) continue;
			if (definition.record.op === SHRFMLA) {
				if (inRange(area, definition.owner.row, definition.owner.first))
					this.#unshare(tab, definition);
				continue;
			}
			const inner = definition.range;
			if (!inRange(area, inner.firstRow, inner.firstCol) || !inRange(area, inner.lastRow, inner.lastCol))
				refuse(definition.record.op === ARRAY ? 'array-formula-range' : 'data-table-range');
			this.#forget(tab, definition);
		}
		for (const [index, row] of [...table.rows]) {
			if (index < area.firstRow || index > area.lastRow) continue;
			for (const item of [...row.items]) {
				for (let col = Math.max(item.first, area.firstCol); col <= Math.min(item.last, area.lastCol); col++) {
					const xf = table.xf(index, col)!;
					table.put(index, col, [rec(0x0201, new ByteWriter().u16(index).u16(col).u16(xf).done())]);
				}
			}
		}
		this.recalculate();
	}

	/** Apply formatting changes to a cell, creating a blank one when it is missing. */
	setStyle(tab: number, row: number, col: number, patch: XlsStylePatch): void {
		checkCell(row, col);
		this.setFormat(tab, row, col, this.styles.format(this.cellFormat(tab, row, col), patch));
	}

	/** Point a cell at an existing cell format, leaving its content untouched. */
	setFormat(tab: number, row: number, col: number, xf: number): void {
		checkCell(row, col);
		if (!Number.isInteger(xf) || !this.styles.isCellFormat(xf)) refuse('cell-format-not-found');
		const table = this.table(tab);
		const item = table.find(row, col);
		if (!item) {
			table.put(row, col, [rec(0x0201, new ByteWriter().u16(row).u16(col).u16(xf).done())]);
			return;
		}
		const main = item.records[0]!;
		const stride = main.op === 0x00bd ? 6 : main.op === 0x00be ? 2 : 0;
		main.data = main.data.slice();
		viewOf(main.data).setUint16(4 + (col - item.first) * stride, xf, true);
	}

	/** Serialize every change into a new workbook stream. */
	finish(): Uint8Array {
		for (const sheet of this.#changed) this.#tables.get(sheet)?.write();
		this.#sst?.finish();
		if (this.#recalculate) {
			// An engine version of 0 is older than any Excel, which then recalculates on load.
			for (const record of this.stream.globals) {
				if (record.op !== 0x01c1 || record.data.length !== 8) continue;
				record.data = record.data.slice();
				viewOf(record.data).setUint32(4, 0, true);
			}
		}
		return serializeXlsStream(this.stream);
	}
}

export function overlaps(a: XlsRange, b: XlsRange): boolean {
	return (
		a.firstRow <= b.lastRow &&
		b.firstRow <= a.lastRow &&
		a.firstCol <= b.lastCol &&
		b.firstCol <= a.lastCol
	);
}

function errorCode(text: string): number {
	const code = Object.entries(BIFF_ERRORS).find(([, value]) => value === text)?.[0];
	return code === undefined ? refuse('invalid-edit') : Number(code);
}

/** A detached, valid copy of a caller's cell value. */
function checkValue(value: XlsCellValue): XlsCellValue {
	if (value === null || typeof value === 'boolean') return value;
	if (typeof value === 'number') return Number.isFinite(value) ? value : refuse('invalid-edit');
	if (typeof value === 'string') return value;
	if (typeof value !== 'object') return refuse('invalid-edit');
	return normalizeXlsErrorValue(value) ?? refuse('invalid-edit');
}

/** `FormulaValue` of a cached result (MS-XLS 2.5.133). */
function cachedResult(value: XlsCellValue): Uint8Array {
	const out = new ByteWriter();
	if (typeof value === 'number') return out.f64(value).done();
	const [type, result] =
		typeof value === 'string'
			? [value ? 0 : 3, 0]
			: typeof value === 'boolean'
				? [1, value ? 1 : 0]
				: value === null
					? [3, 0]
					: [2, errorCode(value.error)];
	return out.u8(type).u8(0).u8(result).u8(0).u16(0).u16(0xffff).done();
}

/** `FORMULA` with its cached result, and the `STRING` record a text result needs. */
function formulaRecords(
	row: number,
	col: number,
	xf: number,
	{ rgce, extra }: CompiledFormula,
	value: XlsCellValue,
): XlsRec[] {
	const out = new ByteWriter().u16(row).u16(col).u16(xf).bytes(cachedResult(value));
	// fAlwaysCalc: evaluate at the next recalculation.
	out.u16(0x0001).u32(0).u16(rgce.length).bytes(rgce).bytes(extra);
	const formula = rec(FORMULA, out.done());
	if (formula.data.length > MAX_RECORD_DATA) refuse('formula-too-long');
	if (typeof value !== 'string' || !value) return [formula];
	if (value.length > 32767) refuse('string-too-long');
	return [formula, ...stringRecords(value)];
}

/** `STRING` with `CONTINUE` records; each continuation restarts with a width flag. */
function stringRecords(text: string): XlsRec[] {
	const wide = needsWide(text);
	const unit = wide ? 2 : 1;
	const out: XlsRec[] = [];
	for (let at = 0; at < text.length; ) {
		const data = new ByteWriter();
		if (at === 0) data.u16(text.length);
		data.u8(wide ? 1 : 0);
		const count = Math.floor((MAX_RECORD_DATA - data.length) / unit);
		data.chars(text.slice(at, at + count), wide);
		out.push(rec(at === 0 ? STRING : 0x003c, data.done()));
		at += count;
	}
	return out;
}
