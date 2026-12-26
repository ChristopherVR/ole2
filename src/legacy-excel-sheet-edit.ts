/**
 * Tab-level edits over an `XlsWorkbookEditor`: adding, removing, moving, renaming
 * and hiding sheets. Tab positions are stored in `EXTERNSHEET`, `NAME`, `TABID`
 * and `WINDOW1`; all of them follow the tabs.
 *
 * @module legacy-excel-sheet-edit
 */
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { followQueryTables } from './legacy-excel-query-table.js';
import { XlsDrawingGroup } from './legacy-excel-drawing.js';
import { drawingsOf, picturesOf, release, releaseObjectData, releaseStorages } from './legacy-excel-object-edit.js';
import { usedStorages } from './legacy-excel-ole-read.js';
import { renameInPivots, unlinkPivotCharts } from './legacy-excel-pivot-names.js';
import {
	ByteWriter,
	needsWide,
	rec,
	refuse,
	refuseUnknownRecords,
	viewOf,
	XlsRefusal,
	type XlsRec,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { removeSheetModule } from './legacy-excel-vba-modules.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsSheetState } from './legacy-excel-workbook-types.js';

const BOUNDSHEET = 0x0085;
const TABID = 0x013d;
const SUPBOOK = 0x01ae;
const NAME = 0x0018;
export const MAX_SHEETS = 4000;
const DELETED = 0xffff;
const WINDOW1 = 0x003d;
const WINDOW2 = 0x023e;
const STATES: readonly XlsSheetState[] = ['visible', 'hidden', 'veryHidden'];

/** Excel's sheet name rules. */
export function checkSheetName(name: string, others: readonly string[]): void {
	const valid =
		typeof name === 'string' &&
		name.length >= 1 &&
		name.length <= 31 &&
		!/[\u0000-\u001f[\]:*?/\\]/.test(name) &&
		!/^'|'$/.test(name) &&
		name.toLowerCase() !== 'history';
	if (!valid) refuse('invalid-sheet-name');
	if (others.some((other) => other.toLowerCase() === name.toLowerCase()))
		refuse('duplicate-sheet-name');
}

export function sheetNameBytes(name: string): Uint8Array {
	const wide = needsWide(name);
	return new ByteWriter()
		.u8(name.length)
		.u8(wide ? 1 : 0)
		.chars(name, wide)
		.done();
}

/**
 * Rename a tab. Formulas store sheet indices, so they follow the new name.
 * Pivot table sources and the links of pivot charts store the name itself and are updated; text
 * such as `INDIRECT("Old!A1")` or a hyperlink location is left alone, as in Excel.
 */
export function renameSheet(editor: XlsWorkbookEditor, tab: number, name: string): void {
	const bounds = editor.bounds();
	const bound = bounds[tab];
	if (!bound) refuse('sheet-not-found');
	const names = bounds.map(boundSheetName);
	checkSheetName(name, names.filter((_, index) => index !== tab));
	const old = names[tab]!;
	bound.data = new ByteWriter().bytes(bound.data.subarray(0, 6)).bytes(sheetNameBytes(name)).done();
	const { stream } = editor;
	followQueryTables(stream.globals, stream.bounds.get(bound)?.records ?? [], old, name);
	for (const records of [stream.globals, ...stream.substreams.map((sheet) => sheet.records)])
		renameInPivots(records, old, name);
}

/** Show or hide a tab. At least one stays visible; a hidden active tab hands over to another. */
export function setSheetState(editor: XlsWorkbookEditor, tab: number, state: XlsSheetState): void {
	const bounds = editor.bounds();
	const bound = bounds[tab];
	if (!bound) refuse('sheet-not-found');
	const value = STATES.indexOf(state);
	if (value < 0) refuse('invalid-sheet-state');
	bound.data = bound.data.slice();
	bound.data[4] = (bound.data[4]! & ~0x03) | value;
	if (!bounds.some((item) => (item.data[4]! & 3) === 0)) refuse('last-visible-sheet');
	if (value !== 0) activateVisible(editor);
}

/** Point the workbook window at a visible tab and keep hidden tabs unselected. */
export function activateVisible(editor: XlsWorkbookEditor): void {
	const bounds = editor.bounds();
	const visible = bounds.map((item) => (item.data[4]! & 3) === 0);
	const window = editor.stream.globals.find((record) => record.op === WINDOW1);
	if (!window || window.data.length < 18) return;
	const data = window.data.slice();
	const view = viewOf(data);
	let active = view.getUint16(10, true);
	if (!visible[active]) {
		active = visible.findIndex((item, index) => item && index > active);
		if (active < 0) active = visible.lastIndexOf(true);
	}
	view.setUint16(10, active, true);
	const firstTab = view.getUint16(12, true);
	view.setUint16(12, Math.min(firstTab, active), true);
	let selected = 0;
	bounds.forEach((bound, index) => {
		const sheet = editor.stream.bounds.get(bound);
		let depth = 0;
		for (const record of sheet?.records ?? []) {
			if (record.op === 0x0809) depth++;
			if (record.op === 0x000a) depth--;
			if (depth !== 1 || record.op !== WINDOW2 || record.data.length < 2) continue;
			const own = record.data.slice();
			const flags = viewOf(own).getUint16(0, true);
			const isSelected = index === active || (visible[index]! && (flags & 0x0200) !== 0);
			viewOf(own).setUint16(
				0,
				(flags & ~0x0600) | (isSelected ? 0x0200 : 0) | (index === active ? 0x0400 : 0),
				true,
			);
			record.data = own;
			if (isSelected) selected++;
			break;
		}
	});
	view.setUint16(14, Math.max(selected, 1), true);
	window.data = data;
}

/**
 * Renumber every stored tab position. `next` gives the new position of an old
 * one, or undefined for a removed sheet.
 */
export function renumberTabs(
	editor: XlsWorkbookEditor,
	order: readonly XlsRec[],
	next: (tab: number) => number | undefined,
): void {
	const { stream, references } = editor;
	refuseUnknownRecords(stream);
	const { globals } = stream;
	const count = editor.bounds().length;
	const self = references.selfXtis();
	const xtis = references.xtis();
	if (self.size) {
		references.setXtis(
			xtis.map((xti, index) => {
				if (!self.has(index) || xti.first >= count || xti.last >= count) return xti;
				// A span keeps the sheets that remain at its ends.
				let { first, last } = xti;
				while (first <= last && next(first) === undefined) first++;
				while (last > first && next(last) === undefined) last--;
				const a = first <= last ? next(first) : undefined;
				const b = first <= last ? next(last) : undefined;
				if (a === undefined || b === undefined) return { ...xti, first: DELETED, last: DELETED };
				return { ...xti, first: Math.min(a, b), last: Math.max(a, b) };
			}),
		);
	}
	for (const record of globals) {
		const view = viewOf(record.data);
		if (record.op === SUPBOOK && record.data.length === 4 && view.getUint16(2, true) === 0x0401) {
			record.data = new ByteWriter().u16(order.length).u16(0x0401).done();
		} else if (record.op === NAME) {
			const owner = view.getUint16(8, true);
			if (!owner) continue;
			const moved = next(owner - 1);
			if (moved === undefined) refuse('name-in-use');
			record.data = record.data.slice();
			viewOf(record.data).setUint16(8, moved + 1, true);
		} else if (record.op === TABID && record.data.length === count * 2) {
			const ids = new Map<number, number>();
			let highest = 0;
			for (let tab = 0; tab < count; tab++) {
				const id = view.getUint16(tab * 2, true);
				highest = Math.max(highest, id);
				const moved = next(tab);
				if (moved !== undefined) ids.set(moved, id);
			}
			const out = new ByteWriter();
			for (let tab = 0; tab < order.length; tab++) out.u16(ids.get(tab) ?? ++highest);
			record.data = out.done();
		}
	}
	const window = globals.find((record) => record.op === WINDOW1);
	if (window && window.data.length >= 18) {
		window.data = window.data.slice();
		const view = viewOf(window.data);
		const active = view.getUint16(10, true);
		// The tab after a removed active one takes its place.
		let moved = next(active);
		for (let tab = active; moved === undefined && tab < count; tab++) moved = next(tab);
		view.setUint16(10, Math.min(moved ?? order.length - 1, order.length - 1), true);
		view.setUint16(12, 0, true);
	}
	const at = globals.findIndex((record) => record.op === BOUNDSHEET);
	const rest = globals.filter((record) => record.op !== BOUNDSHEET);
	rest.splice(at, 0, ...order);
	globals.splice(0, globals.length, ...rest);
	// Sheets are stored in tab order.
	const listed = order.map((bound) => stream.bounds.get(bound)!);
	const known = new Set(listed);
	const others = stream.substreams.filter((sheet) => !known.has(sheet));
	stream.substreams.splice(0, stream.substreams.length, ...listed, ...others);
	activateVisible(editor);
}

/** Move a tab to another position. */
export function moveSheet(editor: XlsWorkbookEditor, from: number, to: number): void {
	const order = editor.bounds();
	if (!order[from]) refuse('sheet-not-found');
	if (!Number.isInteger(to) || to < 0 || to >= order.length) refuse('invalid-sheet-position');
	const old = [...order];
	order.splice(to, 0, ...order.splice(from, 1));
	renumberTabs(editor, order, (tab) => order.indexOf(old[tab]!));
}

/**
 * Remove a tab. References to it read as `#REF!A1`, as in Excel; its own names go with it and
 * must not be used elsewhere.
 */
export function removeSheet(editor: XlsWorkbookEditor, tab: number): void {
	const { stream, references } = editor;
	const old = editor.bounds();
	const bound = old[tab];
	if (!bound) refuse('sheet-not-found');
	if (!old.some((item, index) => index !== tab && (item.data[4]! & 3) === 0))
		refuse('last-visible-sheet');
	const sheet = stream.bounds.get(bound);
	stream.bounds.delete(bound);
	if (sheet) stream.substreams.splice(stream.substreams.indexOf(sheet), 1);
	if (sheet) {
		releaseStorages(editor, usedStorages([sheet]));
		releaseObjectData(editor, sheet.records);
		removeSheetModule(editor.storages, sheet.records);
		followQueryTables(stream.globals, sheet.records, boundSheetName(bound), undefined);
		unlinkPivotCharts(editor, boundSheetName(bound));
		releasePictures(editor, sheet);
	}
	references.removeEntries(references.names().filter((name) => name.sheet === tab));
	const order = old.filter((item) => item !== bound);
	renumberTabs(editor, order, (index) =>
		index === tab ? undefined : index > tab ? index - 1 : index,
	);
	editor.recalculate();
}

/** Drop the pictures that only the shapes and comments of a removed sheet show. */
function releasePictures(editor: XlsWorkbookEditor, sheet: XlsSubstream): void {
	let used: number[];
	try {
		used = drawingsOf([sheet]).flatMap(picturesOf);
	} catch (error) {
		// Without a readable drawing the pictures stay.
		if (error instanceof XlsRefusal) return;
		throw error;
	}
	if (!used.length) return;
	const group = new XlsDrawingGroup(editor.stream.globals);
	for (const index of used) release(editor, group, index);
	group.write();
}

/** Insert an empty worksheet. */
export function addSheet(editor: XlsWorkbookEditor, name: string, at: number): void {
	const { globals, substreams } = editor.stream;
	const model = substreams.find((sheet) => sheet.kind === 0x10);
	insertTab(editor, name, at, 0, emptyWorksheet(globals[0]!, model));
}

/** Insert a sheet of a `BOUNDSHEET` type: 0 worksheet, 2 chart. */
export function insertTab(
	editor: XlsWorkbookEditor,
	name: string,
	at: number,
	type: number,
	sheet: XlsSubstream,
): void {
	const { stream } = editor;
	const old = editor.bounds();
	checkSheetName(name, old.map(boundSheetName));
	if (!Number.isInteger(at) || at < 0 || at > old.length) refuse('invalid-sheet-position');
	if (old.length >= MAX_SHEETS) refuse('sheet-limit');
	const bound = rec(
		BOUNDSHEET,
		new ByteWriter().u32(0).u8(0).u8(type).bytes(sheetNameBytes(name)).done(),
	);
	stream.bounds.set(bound, sheet);
	const order = [...old];
	order.splice(at, 0, bound);
	renumberTabs(editor, order, (tab) => (tab >= at ? tab + 1 : tab));
}

/** The records Excel writes for an empty worksheet, with the calculation settings of `model`. */
export function emptyWorksheet(globalBof: XlsRec, model: XlsSubstream | undefined): XlsSubstream {
	const bof = globalBof.data.slice();
	viewOf(bof).setUint16(2, 0x0010, true);
	const words = (...values: number[]): Uint8Array => {
		const out = new ByteWriter();
		for (const value of values) out.u16(value);
		return out.done();
	};
	const inches = (value: number): Uint8Array => new ByteWriter().f64(value).done();
	const own = (op: number, fallback: Uint8Array): XlsRec =>
		rec(op, model?.records.find((record) => record.op === op)?.data.slice() ?? fallback);
	const records = [
		rec(0x0809, bof),
		own(0x000d, words(1)),
		own(0x000c, words(100)),
		own(0x000f, words(1)),
		own(0x0011, words(0)),
		own(0x0010, inches(0.001)),
		own(0x005f, words(1)),
		rec(0x002a, words(0)),
		rec(0x002b, words(0)),
		rec(0x0082, words(1)),
		rec(0x0080, words(0, 0, 0, 0)),
		own(0x0225, words(0, 255)),
		rec(0x0081, words(0x04c1)),
		rec(0x0014, new Uint8Array()),
		rec(0x0015, new Uint8Array()),
		rec(0x0083, words(0)),
		rec(0x0084, words(0)),
		rec(0x0026, inches(0.7)),
		rec(0x0027, inches(0.7)),
		rec(0x0028, inches(0.75)),
		rec(0x0029, inches(0.75)),
		// Printer settings not initialised; header and footer margins of 0.3 inches.
		rec(
			0x00a1,
			new ByteWriter()
				.bytes(words(0, 100, 1, 1, 1, 0x0004, 0, 0))
				.f64(0.3)
				.f64(0.3)
				.u16(0)
				.done(),
		),
		own(0x0055, words(8)),
		rec(0x0200, new Uint8Array(14)),
		rec(0x023e, words(0x00b6, 0, 0, 0x0040, 0, 0, 0, 0, 0)),
		rec(0x001d, new ByteWriter().u8(3).bytes(words(0, 0, 0, 1, 0, 0)).u16(0).done()),
		rec(0x000a, new Uint8Array()),
	];
	return { kind: 0x10, records };
}
