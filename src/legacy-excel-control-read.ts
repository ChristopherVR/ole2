/**
 * Reads the form controls of a worksheet: buttons, check boxes, option buttons,
 * lists, scroll bars and the like, with the cells and macros they work with.
 *
 * @module legacy-excel-control-read
 */
import type { XlsAnchor, XlsBounds } from './legacy-excel-anchor.js';
import { objectId, objectType, type DrawingShape } from './legacy-excel-drawing.js';
import { FT, objectParts, type ObjectPart } from './legacy-excel-object-record.js';
import {
	describeObject,
	objectFormulaText,
	readShapeText,
	type ShapeContext,
	type ShapeIndex,
	type XlsShapeText,
} from './legacy-excel-shape-read.js';
import { viewOf } from './legacy-excel-stream-model.js';

export type XlsControlKind =
	| 'button'
	| 'checkBox'
	| 'optionButton'
	| 'editBox'
	| 'label'
	| 'dialog'
	| 'spinner'
	| 'scrollBar'
	| 'listBox'
	| 'groupBox'
	| 'dropDown';

/** A form control on a worksheet. */
export interface XlsControl {
	/** Object id, unique on its sheet. */
	id: number;
	kind: XlsControlKind;
	name?: string;
	/** Alternative text. */
	description?: string;
	hidden: boolean;
	/** Of a control on a chart sheet: its rectangle, in fractions of the size of the chart. */
	position?: XlsBounds;
	/** Missing for a control in a group. */
	anchor?: XlsAnchor;
	/** Id of the group the control is in. */
	groupId?: number;
	enabled: boolean;
	/** Caption of a button, check box, option button, label, edit box or group box. */
	text?: XlsShapeText;
	/** Of check boxes and option buttons. */
	checked?: boolean | 'mixed';
	/** Position of a spinner or scroll bar, or of the selected item of a list, counted from 1; 0 for none. */
	value?: number;
	/** Of spinners and scroll bars. */
	min?: number;
	max?: number;
	step?: number;
	/** Of scroll bars: change when the bar itself is clicked. */
	page?: number;
	horizontal?: boolean;
	/** Cell that holds the value, such as `$A$1` or `Data!$A$1`. */
	linkedCell?: string;
	/** Cells with the items of a list. */
	listRange?: string;
	/** Items stored in the list itself. */
	items?: string[];
	/** How many items of a list box can be selected: one, several by clicking, or several with Ctrl. */
	selection?: 'single' | 'multiple' | 'extended';
	/** Positions of the selected items, counted from 1, of a list box with several. */
	selected?: number[];
	/** Items a drop-down list shows without scrolling. */
	dropDownLines?: number;
	/** Drawn with the three-dimensional look of old dialogs; missing for controls that have no choice. */
	shaded?: boolean;
	/** Macro that runs when the control is used. */
	macro?: string;
}

const KINDS: Readonly<Record<number, XlsControlKind>> = {
	0x07: 'button',
	0x0b: 'checkBox',
	0x0c: 'optionButton',
	0x0d: 'editBox',
	0x0e: 'label',
	0x0f: 'dialog',
	0x10: 'spinner',
	0x11: 'scrollBar',
	0x12: 'listBox',
	0x13: 'groupBox',
	0x14: 'dropDown',
};
export const controlKind = (shape: DrawingShape): XlsControlKind | undefined => KINDS[objectType(shape.obj) ?? -1];
export const controlType = (kind: XlsControlKind): number =>
	Number(Object.keys(KINDS).find((type) => KINDS[Number(type)] === kind));

/** Lists of Excel itself: filter arrows, pivot fields, validation and tables. */
const OWN_LISTS = [1, 3, 5, 6, 7, 9];
const UI_OBJECT = 0x0100;
const DISABLED = 0x0080;

/** Contents of `FtLbsData` after its two size fields. */
export interface ListData {
	/** `ObjFmla` with its size. */
	formula: Uint8Array;
	lines: number;
	value: number;
	flags: number;
	/** Edit box that belongs to the list. */
	edit: number;
	drop?: { style: number; lines: number; width: number; text: string };
	items?: string[];
	selected: boolean[];
}
export const LIST = { ownClass: 1, items: 2, editId: 4, flat: 8 } as const;

/** An `XLUnicodeString`. */
function stringAt(data: Uint8Array, at: number): { text: string; end: number } | undefined {
	if (at + 3 > data.length) return undefined;
	const view = viewOf(data);
	const count = view.getUint16(at, true);
	const wide = (data[at + 2]! & 1) !== 0;
	const end = at + 3 + count * (wide ? 2 : 1);
	if (end > data.length) return undefined;
	let text = '';
	for (let i = 0; i < count; i++)
		text += String.fromCharCode(wide ? view.getUint16(at + 3 + i * 2, true) : data[at + 3 + i]!);
	return { text, end };
}

/** Undefined for an empty list, or one that continues in another record. */
export function parseList(data: Uint8Array, type: number | undefined): ListData | undefined {
	const view = viewOf(data);
	if (data.length < 10) return undefined;
	const size = 2 + view.getUint16(0, true);
	let at = size + 8;
	if (at > data.length) return undefined;
	const out: ListData = {
		formula: data.slice(0, size),
		lines: view.getUint16(size, true),
		value: view.getUint16(size + 2, true),
		flags: view.getUint16(size + 4, true),
		edit: view.getUint16(size + 6, true),
		selected: [],
	};
	if (type === 0x14) {
		const text = at + 6 <= data.length ? stringAt(data, at + 6) : undefined;
		if (!text) return undefined;
		out.drop = {
			style: view.getUint16(at, true),
			lines: view.getUint16(at + 2, true),
			width: view.getUint16(at + 4, true),
			text: text.text,
		};
		at = text.end + ((text.end - at) & 1);
	}
	if (out.flags & LIST.items) {
		out.items = [];
		for (let i = 0; i < out.lines; i++) {
			const item = stringAt(data, at);
			if (!item) return undefined;
			out.items.push(item.text);
			at = item.end;
		}
	}
	if (out.flags & 0x30) {
		if (at + out.lines > data.length) return undefined;
		out.selected = Array.from(data.subarray(at, at + out.lines), (byte) => byte !== 0);
	}
	return out;
}

/** Whether an object is a form control, `'own'` for one that Excel shows by itself. */
export function isControl(shape: DrawingShape): boolean | 'own' {
	const kind = controlKind(shape);
	if (!kind || !shape.obj) return false;
	const { data } = shape.obj;
	if (kind !== 'dropDown') return true;
	if (viewOf(data).getUint16(8, true) & UI_OBJECT) return 'own';
	const list = objectParts(data)?.find((part) => part.ft === FT.list);
	// The filter arrows have no list data worth reading.
	const parsed = list && parseList(list.data, 0x14);
	if (!parsed) return list && list.data.length >= 10 ? listClass(list.data) : 'own';
	return parsed.flags & LIST.ownClass && OWN_LISTS.includes(parsed.flags >>> 8) ? 'own' : true;
}
function listClass(data: Uint8Array): boolean | 'own' {
	const size = 2 + viewOf(data).getUint16(0, true);
	if (size + 6 > data.length) return 'own';
	const flags = viewOf(data).getUint16(size + 4, true);
	return flags & LIST.ownClass && OWN_LISTS.includes(flags >>> 8) ? 'own' : true;
}

const at16 = (part: ObjectPart | undefined, at: number): number | undefined =>
	part && at + 2 <= part.data.length ? viewOf(part.data).getInt16(at, true) : undefined;

export function describeControl(shape: DrawingShape, index: ShapeIndex, context: ShapeContext): XlsControl {
	const obj = shape.obj!;
	const kind = controlKind(shape)!;
	const parts = objectParts(obj.data) ?? [];
	const part = (ft: number): ObjectPart | undefined => parts.find((item) => item.ft === ft);
	const groupId = index.groupOf(shape);
	const macro = objectFormulaText(obj, 'macro', context);
	const linkedCell = objectFormulaText(obj, 'link', context);
	const listRange = objectFormulaText(obj, 'list', context);
	const text = readShapeText(shape.node, index.drawing, context);
	const out: XlsControl = {
		...describeObject(shape),
		kind,
		...(groupId === undefined ? {} : { groupId }),
		enabled: (viewOf(obj.data).getUint16(8, true) & DISABLED) === 0,
		...(text ? { text } : {}),
		...(linkedCell === undefined ? {} : { linkedCell }),
		...(listRange === undefined ? {} : { listRange }),
		...(macro === undefined ? {} : { macro }),
	};
	const scroll = part(FT.scroll);
	const check = part(FT.checkData);
	if (check) {
		const state = at16(check, 0);
		out.checked = state === 2 ? 'mixed' : state === 1;
		out.shaded = ((at16(check, 6) ?? 0) & 1) === 0;
	}
	const box = part(FT.groupBox);
	if (box) out.shaded = ((at16(box, 4) ?? 0) & 1) === 0;
	if (scroll && scroll.data.length >= 20 && (kind === 'spinner' || kind === 'scrollBar')) {
		out.value = at16(scroll, 4)!;
		out.min = at16(scroll, 6)!;
		out.max = at16(scroll, 8)!;
		out.step = at16(scroll, 10)!;
		if (kind === 'scrollBar') {
			out.page = at16(scroll, 12)!;
			out.horizontal = at16(scroll, 14) !== 0;
		}
	}
	const list = part(FT.list);
	const data = list && parseList(list.data, objectType(obj));
	if (data) {
		out.value = data.value;
		if (data.items) out.items = data.items;
		out.shaded = (data.flags & LIST.flat) === 0;
		if (kind === 'listBox') {
			out.selection = (['single', 'multiple', 'extended'] as const)[(data.flags >>> 4) & 3] ?? 'single';
			if (out.selection !== 'single') out.selected = data.selected.flatMap((on, i) => (on ? [i + 1] : []));
		}
		if (data.drop) out.dropDownLines = data.drop.lines;
	}
	return out;
}

/** Give the option buttons of a group the cell that the file keeps with the first of them. */
export function shareLinkedCells(controls: readonly XlsControl[], shapes: readonly DrawingShape[]): void {
	const next = new Map<number, number>();
	for (const { obj } of shapes) {
		const data = objectType(obj) === 0x0c ? objectParts(obj!.data)?.find((part) => part.ft === FT.radioData) : undefined;
		if (data && data.data.length >= 2) next.set(objectId(obj!), at16(data, 0)! & 0xffff);
	}
	const byId = new Map(controls.map((control) => [control.id, control]));
	const seen = new Set<number>();
	for (const { id, linkedCell } of controls) {
		if (linkedCell === undefined || !next.has(id)) continue;
		for (let at = next.get(id); at !== undefined && at !== id && !seen.has(at); at = next.get(at)) {
			seen.add(at);
			const other = byId.get(at);
			if (other?.kind === 'optionButton') other.linkedCell ??= linkedCell;
		}
	}
}
