/**
 * Tab-level edits over an `XlsWorkbookEditor`: sheet names and visibility.
 *
 * @module legacy-excel-sheet-edit
 */
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { ByteWriter, needsWide, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsSheetState } from './legacy-excel-workbook-types.js';

const DCONREF = 0x0051;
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

function sheetNameBytes(name: string): Uint8Array {
	const wide = needsWide(name);
	return new ByteWriter()
		.u8(name.length)
		.u8(wide ? 1 : 0)
		.chars(name, wide)
		.done();
}

/**
 * Rename a tab. Formulas store sheet indices, so they follow the new name.
 * Pivot table sources (`DCONREF`) store the name itself and are updated; text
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
	for (const records of [stream.globals, ...stream.substreams.map((sheet) => sheet.records)]) {
		for (const record of records) {
			if (record.op !== DCONREF || record.data.length < 9) continue;
			const { data } = record;
			const count = viewOf(data).getUint16(6, true);
			const wide = (data[8]! & 1) !== 0;
			const size = count * (wide ? 2 : 1);
			if (9 + size > data.length) refuse('malformed-records');
			let path = '';
			for (let i = 0; i < count; i++)
				path += String.fromCharCode(wide ? viewOf(data).getUint16(9 + i * 2, true) : data[9 + i]!);
			// \u0002 marks a sheet of this workbook.
			if (path[0] !== '\u0002' || path.slice(1).toLowerCase() !== old.toLowerCase()) continue;
			const next = `\u0002${name}`;
			const nextWide = needsWide(next);
			record.data = new ByteWriter()
				.bytes(data.subarray(0, 6))
				.u16(next.length)
				.u8(nextWide ? 1 : 0)
				.chars(next, nextWide)
				.bytes(data.subarray(9 + size))
				.done();
		}
	}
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
