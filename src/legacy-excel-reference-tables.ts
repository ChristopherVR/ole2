/**
 * The workbook tables BIFF8 formulas index: `SUPBOOK`/`EXTERNSHEET` for sheet
 * references, `EXTERNNAME` for add-in functions and `NAME` for defined names.
 * Entries are only appended, so the indices of existing formulas stay valid;
 * removing a name renumbers the formulas after it.
 *
 * @module legacy-excel-reference-tables
 */
import { compileFormula, type FormulaScope } from './legacy-excel-formula-compile.js';
import { parseFormula, type FormulaNode, type SheetSpan } from './legacy-excel-formula-parse.js';
import { listsOf, resolveListReference, type ListOnSheet } from './legacy-excel-structured-refs.js';
import { externalName, externalSheet } from './legacy-excel-external-books.js';
import { isPivotSource } from './legacy-excel-pivot-names.js';
import { visitFormulas } from './legacy-excel-ptg-rewrite.js';
import {
	ByteWriter,
	joinRecord,
	needsWide,
	rec,
	recordSpan,
	refuse,
	splitRecord,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
} from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';
import { XLS_BUILTIN_NAMES } from './legacy-excel-workbook-globals.js';

const SUPBOOK = 0x01ae;
const EXTERNNAME = 0x0023;
const EXTERNSHEET = 0x0017;
const NAME = 0x0018;
const BOUNDSHEET = 0x0085;
/** `iSupBook` followed by the first and last sheet, as raw 16-bit fields. */
interface Xti {
	book: number;
	first: number;
	last: number;
}
/** `itab` values for workbook-level and deleted-sheet references. */
const WORKBOOK_LEVEL = 0xfffe;
const DELETED = 0xffff;

export interface NameEntry {
	/** One-based index used by formulas. */
	index: number;
	/** Position of the `NAME` record in the globals. */
	at: number;
	name: string;
	builtin: boolean;
	macro: boolean;
	hidden: boolean;
	/** Zero-based owner sheet of a sheet-level name. */
	sheet?: number;
}

/** Sheet name text of a `BOUNDSHEET`. */
export function boundSheetName(record: XlsRec): string {
	const { data } = record;
	const wide = (data[7]! & 1) !== 0;
	let name = '';
	for (let i = 0; i < data[6]!; i++)
		name += String.fromCharCode(wide ? data[8 + i * 2]! | (data[9 + i * 2]! << 8) : data[8 + i]!);
	return name;
}

const fold = (text: string): string => text.toLowerCase();

export class XlsReferenceTables implements FormulaScope {
	constructor(private readonly stream: XlsStreamModel) {}

	get #globals(): XlsRec[] {
		return this.stream.globals;
	}

	sheetNames(): string[] {
		return this.#globals.filter((record) => record.op === BOUNDSHEET).map(boundSheetName);
	}

	#lastOf(ops: readonly number[]): number {
		for (let at = this.#globals.length - 1; at >= 0; at--)
			if (ops.includes(this.#globals[at]!.op)) return at + recordSpan(this.#globals, at);
		return refuse('malformed-records');
	}

	/** Index of the supporting book for this workbook (`self`) or for add-in functions. */
	#book(kind: 'self' | 'addin'): number {
		const marker = kind === 'self' ? 0x0401 : 0x3a01;
		const books = this.#globals.filter((record) => record.op === SUPBOOK);
		const found = books.findIndex(
			({ data }) => data.length === 4 && viewOf(data).getUint16(2, true) === marker,
		);
		if (found >= 0) return found;
		const externAt = this.#globals.findIndex((record) => record.op === EXTERNSHEET);
		const at = externAt >= 0 ? externAt : this.#lastOf([BOUNDSHEET, 0x008c, SUPBOOK, EXTERNNAME]);
		const count = kind === 'self' ? this.sheetNames().length : 1;
		this.#globals.splice(at, 0, rec(SUPBOOK, new ByteWriter().u16(count).u16(marker).done()));
		return books.length;
	}

	/** Add a supporting book with the records that belong to it; returns its position among the books. */
	addBook(records: readonly XlsRec[]): number {
		const count = this.#globals.filter((record) => record.op === SUPBOOK).length;
		const externAt = this.#globals.findIndex((record) => record.op === EXTERNSHEET);
		const at = externAt >= 0 ? externAt : this.#lastOf([BOUNDSHEET, 0x008c, SUPBOOK, EXTERNNAME, 0x0059, 0x005a]);
		this.#globals.splice(at, 0, ...records);
		return count;
	}
	xtis(): Xti[] {
		const at = this.#globals.findIndex((record) => record.op === EXTERNSHEET);
		if (at < 0) return [];
		const data = joinRecord(this.#globals, at);
		const view = viewOf(data);
		if (data.length < 2 || data.length < 2 + view.getUint16(0, true) * 6) refuse('malformed-records');
		return Array.from({ length: view.getUint16(0, true) }, (_, i) => ({
			book: view.getUint16(2 + i * 6, true),
			first: view.getUint16(4 + i * 6, true),
			last: view.getUint16(6 + i * 6, true),
		}));
	}

	setXtis(list: readonly Xti[]): void {
		if (list.length > 0xffff) refuse('external-sheet-limit');
		const out = new ByteWriter().u16(list.length);
		for (const { book, first, last } of list) out.u16(book).u16(first).u16(last);
		const at = this.#globals.findIndex((record) => record.op === EXTERNSHEET);
		const records = splitRecord(EXTERNSHEET, out.done());
		if (at >= 0) this.#globals.splice(at, recordSpan(this.#globals, at), ...records);
		else this.#globals.splice(this.#lastOf([SUPBOOK, EXTERNNAME]), 0, ...records);
	}

	#xti(book: number, first: number, last: number): number {
		const list = this.xtis();
		const found = list.findIndex((x) => x.book === book && x.first === first && x.last === last);
		if (found >= 0) return found;
		this.setXtis([...list, { book, first, last }]);
		return list.length;
	}

	/** Zero-based tab index of a sheet name. */
	tab(name: string): number {
		return this.sheetNames().findIndex((item) => fold(item) === fold(name));
	}

	sheets(span: SheetSpan): number | undefined {
		if (span.book !== undefined) return this.#external(span.book, span.first, span.last);
		if (span.deleted) return this.#xti(this.#book('self'), DELETED, DELETED);
		const first = this.tab(span.first);
		const last = this.tab(span.last);
		if (first < 0 || last < 0) return undefined;
		return this.#xti(this.#book('self'), Math.min(first, last), Math.max(first, last));
	}

	#external(path: string, from: string, to: string): number {
		const first = externalSheet(this.#globals, path, from);
		const last = externalSheet(this.#globals, path, to);
		const ends = [first.sheet, last.sheet];
		return this.#xti(first.book, Math.min(...ends), Math.max(...ends));
	}

	addin(name: string): { ixti: number; index: number } {
		const book = this.#book('addin');
		let books = -1;
		let index = 0;
		let end = -1;
		for (let at = 0; at < this.#globals.length; at++) {
			const { op, data } = this.#globals[at]!;
			if (op === SUPBOOK) {
				books++;
				if (books === book) end = at + 1;
			} else if (op === EXTERNNAME && books === book) {
				index++;
				end = at + recordSpan(this.#globals, at);
				if (boundText(data, 6).toUpperCase() === name)
					return { ixti: this.#xti(book, WORKBOOK_LEVEL, WORKBOOK_LEVEL), index };
			}
		}
		// An add-in function is a name whose formula is the #REF! error.
		const data = new ByteWriter().u16(0).u32(0).u8(name.length).u8(0).chars(name, false);
		this.#globals.splice(end, 0, rec(EXTERNNAME, data.u16(2).u8(0x1c).u8(0x17).done()));
		return { ixti: this.#xti(book, WORKBOOK_LEVEL, WORKBOOK_LEVEL), index: index + 1 };
	}

	/** A name of another workbook, or of a sheet of it from 1, which is added without what it stands for. */
	bookName(book: number, name: string, sheet = 0): { ixti: number; index: number } {
		const ixti = this.workbookXti(book);
		let books = -1;
		let index = 0;
		let end = -1;
		for (let at = 0; at < this.#globals.length && books <= book; at++) {
			const { op, data } = this.#globals[at]!;
			if (op === SUPBOOK && ++books === book) end = at + recordSpan(this.#globals, at);
			else if (op === EXTERNNAME && books === book) {
				index++;
				end = at + recordSpan(this.#globals, at);
				if (viewOf(data).getUint16(2, true) === sheet && fold(boundText(data, 6)) === fold(name)) return { ixti, index };
			}
		}
		const wide = needsWide(name);
		this.#globals.splice(end, 0, rec(EXTERNNAME, new ByteWriter().u16(0).u16(sheet).u16(0).u8(name.length).u8(wide ? 1 : 0).chars(name, wide).u16(0).done()));
		return { ixti, index: index + 1 };
	}

	names(): NameEntry[] {
		const out: NameEntry[] = [];
		this.#globals.forEach(({ op, data }, at) => {
			if (op !== NAME) return;
			if (data.length < 15) refuse('malformed-records');
			const view = viewOf(data);
			const flags = view.getUint16(0, true);
			const builtin = (flags & 0x20) !== 0;
			const wide = (data[14]! & 1) !== 0;
			let name = '';
			for (let i = 0; i < data[3]!; i++)
				name += String.fromCharCode(wide ? view.getUint16(15 + i * 2, true) : data[15 + i]!);
			if (builtin && name.length === 1) name = XLS_BUILTIN_NAMES[name.charCodeAt(0)] ?? name;
			const itab = view.getUint16(8, true);
			out.push({
				index: out.length + 1,
				at,
				name,
				builtin,
				macro: (flags & 0x02) !== 0,
				hidden: (flags & 0x01) !== 0,
				...(itab ? { sheet: itab - 1 } : {}),
			});
		});
		return out;
	}

	/** `XTI` index for a book as a whole; names of this workbook use its own where a formula needs one. */
	workbookXti(book = this.#book('self')): number {
		return this.#xti(book, WORKBOOK_LEVEL, WORKBOOK_LEVEL);
	}

	/** Sheet whose formulas are being compiled: its own names win over workbook names. */
	scopeSheet: number | undefined;

	#lists: ListOnSheet[] | undefined;
	/** Every list of the workbook. */
	lists(): readonly ListOnSheet[] {
		return (this.#lists ??= listsOf(this.stream));
	}
	/** Read the lists again after a change. */
	listsChanged(): void {
		this.#lists = undefined;
	}

	list(node: FormulaNode & { type: 'list' }, row: number | undefined, col: number | undefined): FormulaNode & { type: 'ref' | 'refError' } {
		const at = row === undefined || col === undefined || this.scopeSheet === undefined ? undefined : { tab: this.scopeSheet, row, col };
		return resolveListReference(node, this.lists(), at, this.sheetNames());
	}

	#externalName(path: string, name: string, sheet?: string): { index: number; ixti: number } | undefined {
		const found = externalName(this.#globals, path, name, sheet);
		return found && { index: found.index, ixti: this.#xti(found.book, WORKBOOK_LEVEL, WORKBOOK_LEVEL) };
	}

	name(name: string, sheet?: string, book?: string): { index: number; ixti?: number } | undefined {
		if (book !== undefined) return this.#externalName(book, name, sheet);
		const matches = this.names().filter((item) => !item.macro && fold(item.name) === fold(name));
		if (sheet !== undefined) {
			const tab = this.tab(sheet);
			// `Book.xls!Name` has the form of a sheet and a name.
			if (tab < 0) return this.#externalName(sheet, name);
			const own = matches.find((item) => item.sheet === tab);
			const entry = own ?? matches.find((item) => item.sheet === undefined);
			if (!entry) return undefined;
			if (tab === this.scopeSheet) return { index: entry.index };
			return {
				index: entry.index,
				ixti: this.#xti(this.#book('self'), WORKBOOK_LEVEL, WORKBOOK_LEVEL),
			};
		}
		const entry =
			matches.find((item) => item.sheet !== undefined && item.sheet === this.scopeSheet) ??
			matches.find((item) => item.sheet === undefined);
		return entry && { index: entry.index };
	}

	macro(name: string): number | undefined {
		return this.names().find(
			(item) => item.macro && fold(item.name) === fold(name) && !/^_xlfn\./i.test(item.name),
		)?.index;
	}

	future(name: string): number {
		const prefixed = `_xlfn.${/^(FILTER|SORT)$/.test(name) ? '_xlws.' : ''}${name}`;
		const existing = this.names().find((item) => fold(item.name) === fold(prefixed));
		if (existing) return existing.index;
		// Hidden macro-function name defined as #NAME?, as Excel 2007 and later write it.
		return this.#append(nameRecord(0x0b, prefixed, 0, Uint8Array.of(0x1c, 0x1d)));
	}

	/** Index of the name of a VBA macro, which is added when an object uses the macro for the first time. */
	macroName(name: string): number {
		const existing = this.names().find((item) => item.sheet === undefined && fold(item.name) === fold(name));
		if (!existing) return this.#append(nameRecord(0, name, 0, new Uint8Array()));
		// Only the name of a macro has no formula.
		if (viewOf(this.#globals[existing.at]!.data).getUint16(4, true)) refuse('macro-name-is-a-defined-name');
		return existing.index;
	}

	#append(records: XlsRec[]): number {
		const count = this.#globals.filter((record) => record.op === NAME).length;
		const at = count
			? this.#lastOf([NAME])
			: this.#lastOf([BOUNDSHEET, 0x008c, SUPBOOK, EXTERNNAME, EXTERNSHEET]);
		this.#globals.splice(at, 0, ...records);
		return count + 1;
	}

	/** Create or redefine a name. Existing flags of a redefined name are kept. */
	define(name: string, formula: string, options: { sheet?: number; hidden?: boolean }): void {
		const { sheet } = options;
		const code = XLS_BUILTIN_NAMES.findIndex((item) => fold(item) === fold(name));
		if (code < 0) checkName(name);
		else if (sheet === undefined) refuse('built-in-name-needs-sheet');
		if (sheet !== undefined && (!Number.isInteger(sheet) || !this.sheetNames()[sheet]))
			refuse('sheet-not-found');
		this.scopeSheet = sheet;
		const { rgce, extra } = compileFormula(formula, this, { kind: 'name' });
		const existing = this.names().find(
			(item) => fold(item.name) === fold(name) && item.sheet === sheet,
		);
		if (existing?.macro) refuse('macro-name');
		const old = existing && this.#globals[existing.at]!.data;
		let flags = old ? viewOf(old).getUint16(0, true) & ~0x10 : 0;
		if (options.hidden !== undefined) flags = (flags & ~1) | (options.hidden ? 1 : 0);
		const text = code < 0 ? (existing?.name ?? name) : String.fromCharCode(code);
		const body = new ByteWriter().bytes(rgce).bytes(extra).done();
		const records = nameRecord(
			flags | (code < 0 ? 0 : 0x20),
			text,
			sheet === undefined ? 0 : sheet + 1,
			body,
			rgce.length,
		);
		if (existing)
			this.#globals.splice(existing.at, recordSpan(this.#globals, existing.at), ...records);
		else this.#append(records);
	}

	/** Remove a name no formula uses and renumber the names after it. */
	remove(name: string, sheet: number | undefined): void {
		const entry = this.names().find(
			(item) => fold(item.name) === fold(name) && item.sheet === sheet,
		);
		if (!entry) refuse('name-not-found');
		// A pivot table names its source as text.
		if (isPivotSource(this.#globals, entry.name, sheet === undefined ? undefined : this.sheetNames()[sheet])) refuse('name-in-use');
		this.removeEntries([entry]);
	}

	removeEntries(entries: readonly NameEntry[]): void {
		if (!entries.length) return;
		const removed = new Set(entries.map((entry) => entry.index));
		const starts = new Set(entries.map((entry) => entry.at));
		const kept: XlsRec[] = [];
		for (let at = 0; at < this.#globals.length; at++) {
			if (starts.has(at)) at += recordSpan(this.#globals, at) - 1;
			else kept.push(this.#globals[at]!);
		}
		this.#globals.splice(0, this.#globals.length, ...kept);
		const self = this.selfXtis();
		const next = (index: number): number => {
			if (removed.has(index)) refuse('name-in-use');
			let shift = 0;
			for (const item of removed) if (item < index) shift++;
			return index - shift;
		};
		this.visit((token, view) => {
			if (token.base === 0x23)
				view.setUint32(token.at + 1, next(view.getUint32(token.at + 1, true)), true);
			else if (token.base === 0x39 && self.has(view.getUint16(token.at + 1, true)))
				view.setUint16(token.at + 3, next(view.getUint16(token.at + 3, true)), true);
		});
	}

	#selfBook(): number {
		return this.#globals
			.filter((record) => record.op === SUPBOOK)
			.findIndex(({ data }) => data.length === 4 && viewOf(data).getUint16(2, true) === 0x0401);
	}

	/** Self-referencing `XTI` entries, by index. */
	selfXtis(): Set<number> {
		const book = this.#selfBook();
		return new Set(this.xtis().flatMap((xti, i) => (xti.book === book ? [i] : [])));
	}

	/** Visit every formula token of the workbook; refuses when some cannot be reached. */
	visit(change: Parameters<typeof visitFormulas>[1]): void {
		let complete = visitFormulas(this.#globals, change);
		for (const sheet of this.stream.substreams)
			complete = visitFormulas(sheet.records, change) && complete;
		if (!complete) refuse('object-formulas-not-supported');
	}
}

function boundText(data: Uint8Array, at: number): string {
	const wide = (data[at + 1]! & 1) !== 0;
	let text = '';
	for (let i = 0; i < data[at]!; i++)
		text += String.fromCharCode(
			wide ? data[at + 2 + i * 2]! | (data[at + 3 + i * 2]! << 8) : data[at + 2 + i]!,
		);
	return text;
}

/** Range of a name in another workbook, from text such as `Sheet1!$A$1:$B$9`. */
export function externalRange(name: string, refersTo: string): { sheet: string; range: XlsRange } {
	checkName(name);
	const node = typeof refersTo === 'string' ? parseFormula(refersTo) : refuse('invalid-external-name');
	if (node.type !== 'ref' || !node.sheets || node.sheets.book !== undefined || node.sheets.first !== node.sheets.last)
		return refuse('invalid-external-name');
	const { first, last = first, sheets } = node;
	return {
		sheet: sheets.first,
		range: { firstRow: first.row, lastRow: last.row, firstCol: first.col, lastCol: last.col },
	};
}

/** `NAME` (`Lbl`, MS-XLS 2.4.150). */
function nameRecord(
	flags: number,
	name: string,
	itab: number,
	body: Uint8Array,
	cce = body.length,
): XlsRec[] {
	const wide = needsWide(name);
	const out = new ByteWriter()
		.u16(flags)
		.u8(0)
		.u8(name.length)
		.u16(cce)
		.u16(0)
		.u16(itab)
		.u32(0)
		.u8(wide ? 1 : 0)
		.chars(name, wide)
		.bytes(body);
	return splitRecord(NAME, out.done());
}

/** Excel's rules for a defined name: no spaces, not a cell reference or `R`/`C`. */
export function checkName(name: string): void {
	const valid =
		typeof name === 'string' &&
		name.length <= 255 &&
		/^[\p{L}_\\][\p{L}\p{N}\p{M}_.\\?]*$/u.test(name) &&
		!/^(R|C|TRUE|FALSE)$/i.test(name) &&
		!/^R\d*C\d*$/i.test(name) &&
		!/^[A-Z]{1,3}\d+$/i.test(name) &&
		!/^_xlfn\./i.test(name);
	if (!valid) refuse('invalid-name');
}
