/**
 * Creates and changes the form controls of a worksheet: the parts of their
 * `OBJ`, their caption, and the ring that ties option buttons together.
 *
 * @module legacy-excel-control-edit
 */
import type { ShapeTarget } from './legacy-excel-chart-grid.js';
import {
	controlKind,
	controlType,
	isControl,
	LIST,
	parseList,
	type ListData,
	type XlsControlKind,
} from './legacy-excel-control-read.js';
import { art, objectId, objectType, type DrawingShape } from './legacy-excel-drawing.js';
import { DrawingEdit, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { objectFormula, ObjectParts, objectTokens, setMacro } from './legacy-excel-object-parts.js';
import { FT } from './legacy-excel-object-record.js';
import {
	addShape,
	moveObject,
	setNodeText,
	type XlsShapeTextInput,
} from './legacy-excel-shape-edit.js';
import { frameOf, type ShapeFrame } from './legacy-excel-shape-frame.js';
import { ByteWriter, needsWide, rec, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { getProp, PROP, setProps } from './ppt/edit/shape-props.js';

/** Settings of a control. Everything left out keeps its value; `null` removes a link. */
export interface XlsControlInput {
	/** Caption of a button, check box, option button, label or group box. */
	text?: string | XlsShapeTextInput;
	enabled?: boolean;
	hidden?: boolean;
	/** Of check boxes and option buttons; checking an option button clears the others of its group. */
	checked?: boolean | 'mixed';
	/** Of spinners, scroll bars and lists; an item of a list counts from 1, and 0 selects none. */
	value?: number;
	min?: number;
	max?: number;
	step?: number;
	page?: number;
	horizontal?: boolean;
	/** Cell that holds the value. It gets the value of the control now and with every change of it. */
	linkedCell?: string | null;
	/** Cells with the items of a list, instead of `items`. */
	listRange?: string | null;
	items?: readonly string[];
	selection?: 'single' | 'multiple' | 'extended';
	selected?: readonly number[];
	dropDownLines?: number;
	/** Draw with the three-dimensional look of old dialogs. */
	shaded?: boolean;
	/** Macro of the workbook's VBA project to run, such as `Module1.Update`. It is not checked, and never run here. */
	macro?: string | null;
}
export type XlsNewControlKind = Exclude<XlsControlKind, 'editBox' | 'dialog'>;

const SIZES: Readonly<Record<XlsNewControlKind, [number, number]>> = {
	button: [72, 24],
	checkBox: [96, 17.25],
	optionButton: [96, 17.25],
	label: [72, 17.25],
	spinner: [15, 30],
	scrollBar: [15, 96],
	listBox: [96, 72],
	groupBox: [144, 96],
	dropDown: [96, 17.25],
};
const NAMES: Readonly<Record<XlsNewControlKind, string>> = {
	button: 'Button',
	checkBox: 'Check Box',
	optionButton: 'Option Button',
	label: 'Label',
	spinner: 'Spinner',
	scrollBar: 'Scroll Bar',
	listBox: 'List Box',
	groupBox: 'Group Box',
	dropDown: 'Drop Down',
};
const LISTS = ['listBox', 'dropDown'];
const SCROLLS = ['spinner', 'scrollBar'];
const CHECKS = ['checkBox', 'optionButton'];
const CAPTIONS = ['button', 'checkBox', 'optionButton', 'label', 'groupBox', 'editBox'];
/** Which settings a kind of control has, besides those of every control. */
const SETTINGS: Readonly<Record<string, readonly string[]>> = {
	text: CAPTIONS,
	checked: CHECKS,
	value: [...LISTS, ...SCROLLS],
	min: SCROLLS,
	max: SCROLLS,
	step: SCROLLS,
	page: ['scrollBar'],
	horizontal: ['scrollBar'],
	linkedCell: [...LISTS, ...SCROLLS, ...CHECKS],
	listRange: LISTS,
	items: LISTS,
	selection: ['listBox'],
	selected: ['listBox'],
	dropDownLines: ['dropDown'],
	shaded: [...LISTS, ...CHECKS, 'groupBox'],
};
const COMMON = ['enabled', 'hidden', 'macro'];
const integer = (value: number, min: number, max: number): number =>
	Number.isInteger(value) && value >= min && value <= max ? value : refuse('invalid-control');
const isFlag = (value: unknown): void => {
	if (value !== undefined && typeof value !== 'boolean') refuse('invalid-control');
};

function encodeList(list: ListData): Uint8Array {
	const text = (out: ByteWriter, value: string): void => {
		const wide = needsWide(value);
		out.u16(value.length).u8(wide ? 1 : 0).chars(value, wide);
	};
	const out = new ByteWriter().bytes(list.formula).u16(list.lines).u16(list.value).u16(list.flags).u16(list.edit);
	if (list.drop) {
		const start = out.length;
		out.u16(list.drop.style).u16(list.drop.lines).u16(list.drop.width);
		text(out, list.drop.text);
		if ((out.length - start) & 1) out.u8(0);
	}
	for (const item of list.items ?? []) text(out, item);
	if (list.flags & 0x30) for (let i = 0; i < list.lines; i++) out.u8(list.selected[i] ? 1 : 0);
	return out.done();
}

/** Number of cells a list range gives items for: those of its first column. */
function rangeLines(rgce: Uint8Array): number {
	const view = viewOf(rgce);
	const base = rgce[0]!;
	if (base === 0x25) return view.getUint16(3, true) - view.getUint16(1, true) + 1;
	if (base === 0x3b) return view.getUint16(5, true) - view.getUint16(3, true) + 1;
	return base === 0x23 ? 0 : 1;
}

function setList(edit: DrawingEdit, parts: ObjectParts, input: XlsControlInput, valueText: (row: number) => string | undefined): void {
	const { value, listRange, items, selection, selected, dropDownLines, shaded } = input;
	if ([value, listRange, items, selection, selected, dropDownLines, shaded].every((item) => item === undefined)) return;
	const list = parseList(parts.get(FT.list)!, objectType(parts.shape.obj)) ?? refuse('object-layout-not-supported');
	if (listRange != null && items !== undefined) refuse('invalid-control');
	if (listRange !== undefined) {
		const rgce = listRange === null ? undefined : objectTokens(edit.editor, edit.tab, listRange, true);
		list.formula = objectFormula(rgce);
		list.lines = rgce ? Math.min(0x7fff, rangeLines(rgce)) : 0;
		list.items = undefined;
	}
	if (items !== undefined) {
		if (!Array.isArray(items) || items.length > 0x7fff) refuse('invalid-control');
		for (const item of items)
			if (typeof item !== 'string' || item.length > 255 || item.includes('\u0000')) refuse('invalid-control');
		list.formula = objectFormula(undefined);
		list.items = [...items];
		list.lines = items.length;
	}
	list.flags = (list.flags & ~LIST.items) | (list.items ? LIST.items : 0);
	if (list.value > list.lines) list.value = 0;
	if (value !== undefined) {
		list.value = integer(value, 0, list.lines);
		if (selected === undefined) list.selected = Array.from({ length: list.lines }, (_, i) => i + 1 === value);
	}
	if (selection !== undefined) {
		const mode = ['single', 'multiple', 'extended'].indexOf(selection);
		if (mode < 0) refuse('invalid-control');
		list.flags = (list.flags & ~0x30) | (mode << 4);
	}
	if (selected !== undefined) {
		if (!Array.isArray(selected) || !(list.flags & 0x30)) refuse('invalid-control');
		const chosen = new Set(selected.map((item) => integer(item, 1, list.lines)));
		list.selected = Array.from({ length: list.lines }, (_, i) => chosen.has(i + 1));
		list.value = value ?? Math.min(...chosen, 0x8000) % 0x8000;
	}
	list.selected.length = Math.min(list.selected.length, list.lines);
	if (dropDownLines !== undefined) list.drop!.lines = integer(dropDownLines, 1, 0x7fff);
	if (shaded !== undefined) list.flags = (list.flags & ~LIST.flat) | (shaded ? 0 : LIST.flat);
	if (list.drop) list.drop.text = list.value ? (list.items?.[list.value - 1] ?? valueText(list.value - 1) ?? '') : '';
	parts.set(FT.list, encodeList(list));
	// The scroll bar of the list covers the items that do not fit.
	const scroll = parts.get(FT.scroll);
	if (scroll && scroll.length >= 20 && !list.drop) {
		const shown = viewOf(scroll).getInt16(12, true);
		viewOf(scroll).setInt16(8, Math.max(0, list.lines - shown), true);
		if (viewOf(scroll).getInt16(4, true) > viewOf(scroll).getInt16(8, true)) viewOf(scroll).setInt16(4, 0, true);
	}
}

function setScroll(parts: ObjectParts, { value, min, max, step, page, horizontal }: XlsControlInput): void {
	if ([value, min, max, step, page, horizontal].every((item) => item === undefined)) return;
	isFlag(horizontal);
	const data = parts.get(FT.scroll);
	if (!data || data.length < 20) refuse('object-layout-not-supported');
	const view = viewOf(data);
	const put = (at: number, next: number | undefined, low: number): number => {
		if (next !== undefined) view.setInt16(at, integer(next, low, 30000), true);
		return view.getInt16(at, true);
	};
	const [low, high] = [put(6, min, 0), put(8, max, 0)];
	put(10, step, 0);
	put(12, page, 0);
	if (low > high) refuse('invalid-control');
	const current = Math.min(high, Math.max(low, view.getInt16(4, true)));
	view.setInt16(4, value === undefined ? current : integer(value, low, high), true);
	if (horizontal !== undefined) view.setUint16(14, horizontal ? 1 : 0, true);
}

/** Apply settings to one control; `finish` of the edit stores them. */
function change(edit: DrawingEdit, shape: DrawingShape, input: XlsControlInput, cells: ControlCells): void {
	const kind = controlKind(shape)!;
	if (typeof input !== 'object' || input === null) refuse('invalid-control');
	for (const [key, value] of Object.entries(input))
		if (value !== undefined && !COMMON.includes(key) && !SETTINGS[key]?.includes(kind)) refuse('control-has-no-such-setting');
	const { text, enabled, hidden, checked, linkedCell, listRange, shaded, macro } = input;
	[enabled, hidden, shaded].forEach(isFlag);
	const parts = new ObjectParts(shape);
	const { editor, tab } = edit;
	if (enabled !== undefined) {
		const common = parts.get(FT.common)!;
		viewOf(common).setUint16(4, (viewOf(common).getUint16(4, true) & ~0x80) | (enabled ? 0 : 0x80), true);
	}
	if (macro !== undefined) setMacro(editor, parts, macro);
	if (linkedCell !== undefined) {
		const ft = CHECKS.includes(kind) ? FT.checkLink : FT.scrollLink;
		const formula = linkedCell === null ? undefined : objectFormula(objectTokens(editor, tab, linkedCell, false)).subarray(2);
		// The buttons of a group share one cell, which the first of them keeps.
		const [first] = kind === 'optionButton' ? ring(edit, shape) : [];
		if (first && first.obj !== shape.obj) {
			const keeper = new ObjectParts(first);
			keeper.set(ft, formula);
			keeper.write();
		} else parts.set(ft, formula);
	}
	if (CHECKS.includes(kind) && (checked !== undefined || shaded !== undefined)) {
		const data = parts.get(FT.checkData);
		if (!data || data.length < 8) refuse('object-layout-not-supported');
		if (checked !== undefined) {
			const state = [false, true, 'mixed'].indexOf(checked);
			if (state < 0 || (state === 2 && kind === 'optionButton')) refuse('invalid-control');
			viewOf(data).setUint16(0, state, true);
			if (state === 1 && kind === 'optionButton')
				for (const other of ring(edit, shape)) {
					if (other.obj === shape.obj) continue;
					const next = new ObjectParts(other);
					viewOf(next.get(FT.checkData)!).setUint16(0, 0, true);
					next.write();
				}
		}
		if (shaded !== undefined) viewOf(data).setUint16(6, shaded ? 2 : 3, true);
	}
	if (kind === 'groupBox' && shaded !== undefined) {
		const data = parts.get(FT.groupBox);
		if (!data || data.length < 6) refuse('object-layout-not-supported');
		viewOf(data).setUint16(4, shaded ? 0 : 1, true);
	}
	if (LISTS.includes(kind)) setList(edit, parts, input, (row) => cells.text(listRange ?? undefined, row));
	if (SCROLLS.includes(kind)) setScroll(parts, input);
	parts.write();
	if (typeof linkedCell === 'string' || checked !== undefined || input.value !== undefined) writeLinkedCell(edit, shape, cells);
	const { node } = shape;
	art(() => {
		if (hidden !== undefined)
			setProps(node, new Map([[PROP.shapeFlags, (((getProp(node, PROP.shapeFlags) ?? 0) & ~2) | 0x20000 | (hidden ? 2 : 0)) >>> 0]]));
		if (text !== undefined) setNodeText(edit, node, typeof text === 'string' ? { text } : text);
	});
}
/** What controls need from the cells of the workbook. */
export interface ControlCells {
	/** Displayed text of an item of a list range, for the closed drop-down list; without a range, of the present one. */
	text: (range: string | undefined, row: number) => string | undefined;
	/** Store the value of a control in its linked cell. */
	write: (tab: number, row: number, col: number, value: XlsCellValue) => void;
}

/** Give the linked cell the value of the control, as Excel does; the cell decides when a file is opened. */
function writeLinkedCell(edit: DrawingEdit, shape: DrawingShape, cells: ControlCells): void {
	const kind = controlKind(shape)!;
	const list = kind === 'optionButton' ? ring(edit, shape) : [shape];
	const link = new ObjectParts(list[0]!).get(CHECKS.includes(kind) ? FT.checkLink : FT.scrollLink);
	if (!link || link.length < 11) return;
	const view = viewOf(link);
	let at = 7;
	let { tab } = edit;
	if (link[6] === 0x3a) {
		const xti = edit.editor.references.xtis()[view.getUint16(at, true)];
		if (!xti || !edit.editor.references.selfXtis().has(view.getUint16(at, true))) return;
		tab = xti.first;
		at += 2;
	} else if (link[6] !== 0x24) return;
	const state = (item: DrawingShape): number => viewOf(new ObjectParts(item).get(FT.checkData)!).getUint16(0, true);
	const value = (): XlsCellValue => {
		if (kind === 'optionButton') return list.findIndex((item) => state(item) === 1) + 1;
		if (kind === 'checkBox') return state(shape) === 2 ? { error: '#N/A' } : state(shape) === 1;
		if (LISTS.includes(kind)) return parseList(new ObjectParts(shape).get(FT.list)!, objectType(shape.obj))?.value ?? 0;
		return viewOf(new ObjectParts(shape).get(FT.scroll)!).getInt16(4, true);
	};
	cells.write(tab, view.getUint16(at, true), view.getUint16(at + 2, true) & 0xff, value());
}

const isOptionButton = (shape: DrawingShape): boolean => controlKind(shape) === 'optionButton';

/** The option buttons that work together with one: those in its group box, or those in none. */
function ring(edit: DrawingEdit, shape: DrawingShape): DrawingShape[] {
	return rings(edit).find((list) => list.some((item) => item.obj === shape.obj)) ?? [shape];
}
function rings(edit: DrawingEdit): DrawingShape[][] {
	const shapes = edit.drawing.shapes();
	const boxes = shapes.flatMap((shape) => {
		const frame = controlKind(shape) === 'groupBox' ? frameOf(shape, edit.grid) : undefined;
		return frame ? [{ frame, buttons: [] as DrawingShape[] }] : [];
	});
	const loose: DrawingShape[] = [];
	const inside = (box: ShapeFrame, { left, top, width, height }: ShapeFrame): boolean => {
		const [x, y] = [left + width / 2, top + height / 2];
		return x >= box.left && x <= box.left + box.width && y >= box.top && y <= box.top + box.height;
	};
	for (const shape of shapes.filter(isOptionButton)) {
		const frame = frameOf(shape, edit.grid);
		const around = boxes.filter((box) => frame && inside(box.frame, frame));
		const smallest = around.sort((a, b) => a.frame.width * a.frame.height - b.frame.width * b.frame.height)[0];
		(smallest?.buttons ?? loose).push(shape);
	}
	return [loose, ...boxes.map((box) => box.buttons)].filter((list) => list.length);
}
type RingLinks = Map<number, { link: Uint8Array | undefined; ring: string }>;
const idsOf = (list: readonly DrawingShape[]): number[] => list.map((shape) => objectId(shape.obj!));
/** The cell each option button is linked to, and the buttons it works with, by object id. */
function ringLinks(edit: DrawingEdit): RingLinks {
	return new Map(
		rings(edit).flatMap((list) => {
			const link = list.map((shape) => new ObjectParts(shape).get(FT.checkLink)).find((data) => data);
			const ids = idsOf(list);
			return ids.map((id) => [id, { link, ring: ids.join() }] as const);
		}),
	);
}
/** Tie the option buttons of each group together again after one came, went or moved, which then uses the cell of the others. */
function relinkOptionButtons(edit: DrawingEdit, links: RingLinks, cells: ControlCells, moved?: number): void {
	for (const list of rings(edit)) {
		const ids = idsOf(list);
		const before = links.get(ids.find((id) => id !== moved && links.has(id)) ?? ids[0]!);
		const link = before?.link;
		list.forEach((shape, i) => {
			const next = list[(i + 1) % list.length]!;
			const data = new ByteWriter().u16(list.length > 1 ? objectId(next.obj!) : 0).u16(i === 0 ? 1 : 0).done();
			const parts = new ObjectParts(shape);
			const old = parts.get(FT.radioData);
			const linked = parts.get(FT.checkLink);
			const same = i === 0 ? linked === link || (linked && link && String(linked) === String(link)) : !linked;
			if (same && old && String(old) === String(data)) return;
			parts.set(FT.radioData, data);
			parts.set(FT.checkLink, i === 0 && link ? new Uint8Array(link) : undefined);
			parts.write();
		});
		// The cell holds the position of the button in its group.
		if (before?.ring !== ids.join()) writeLinkedCell(edit, list[0]!, cells);
	}
}

/** The parts a new control has besides the common ones. */
function newParts(kind: XlsNewControlKind, height: number): [number, Uint8Array][] {
	const scroll = (max: number, page: number): Uint8Array =>
		new ByteWriter().u32(0).u16(0).u16(0).u16(max).u16(1).u16(page).u16(0).u16(16).u16(1).done();
	const words = (...values: number[]): Uint8Array => Uint8Array.from(values.flatMap((value) => [value, 0]));
	const lines = Math.max(1, Math.floor(height / 12.75));
	const list = (flags: number, drop?: ListData['drop']): Uint8Array =>
		encodeList({ formula: objectFormula(undefined), lines: 0, value: 0, flags, edit: 0, selected: [], ...(drop ? { drop } : {}) });
	switch (kind) {
		case 'checkBox':
			return [[FT.checkBox, new Uint8Array(12)], [FT.checkData, words(0, 0, 0, 3)]];
		case 'optionButton':
			return [
				[FT.checkBox, new Uint8Array(12)],
				[FT.radioButton, new Uint8Array(6)],
				[FT.checkData, words(0, 0, 0, 3)],
				[FT.radioData, new Uint8Array(4)],
			];
		case 'spinner':
			return [[FT.scroll, scroll(30000, 10)]];
		case 'scrollBar':
			return [[FT.scroll, scroll(100, 10)]];
		case 'listBox':
			return [[FT.scroll, scroll(0, lines)], [FT.list, list(LIST.flat)]];
		case 'dropDown':
			return [[FT.scroll, scroll(0, 10)], [FT.list, list(LIST.flat, { style: 0, lines: 8, width: 0, text: '' })]];
		case 'groupBox':
			return [[FT.groupBox, words(0, 0, 1)]];
		default:
			return [];
	}
}

export function insertControl(
	editor: XlsWorkbookEditor,
	target: ShapeTarget,
	kind: XlsNewControlKind,
	input: XlsObjectInput & XlsControlInput,
	cells: ControlCells,
): number {
	if (!Object.hasOwn(SIZES, kind)) refuse('unknown-control-kind');
	// Excel puts them on the worksheet behind the chart instead.
	if (typeof target !== 'number' && target.chart) refuse('charts-on-worksheets-hold-no-controls');
	const edit = new DrawingEdit(editor, target);
	const settings: Record<string, unknown> = {};
	const place: Record<string, unknown> = {};
	for (const [key, value] of Object.entries(input)) (key in SETTINGS || COMMON.includes(key) ? settings : place)[key] = value;
	const [width, height] = kind === 'scrollBar' && input.horizontal ? [SIZES[kind][1], SIZES[kind][0]] : SIZES[kind];
	const caption = CAPTIONS.includes(kind);
	const links = ringLinks(edit);
	const shape = addShape(edit, {
		type: 201,
		input: place,
		natural: { width, height },
		label: NAMES[kind],
		// Not part of a group by default, no fill, no line, text fitted to the shape.
		props: [
			[PROP.protection, 0x01000100],
			...(caption ? ([[PROP.textFlags, 0x001a0008]] as const) : []),
			[PROP.fillFlags, 0x00100000],
			[PROP.lineFlags, 0x00080000],
			[PROP.shapeFlags, 0x00020000],
		],
		obj: (id) => {
			// Locked and, except for a button, printed.
			const flags = { button: 0x4001, checkBox: 0x0011, optionButton: 0x0011, label: 0x4011, dropDown: 0x4011 } as const;
			const own = (flags as Partial<Record<XlsNewControlKind, number>>)[kind] ?? 0x6011;
			const common = new ByteWriter().u16(controlType(kind)).u16(id).u16(own).bytes(new Uint8Array(12));
			return rec(0x005d, new ByteWriter().u16(FT.common).u16(18).bytes(common.done()).u32(0).done());
		},
	});
	const size = frameOf(shape, edit.grid)!.height;
	const parts = new ObjectParts(shape);
	for (const [ft, data] of newParts(kind, size)) parts.set(ft, data);
	parts.write();
	if (kind === 'optionButton') relinkOptionButtons(edit, links, cells, objectId(shape.obj!));
	const usual: XlsShapeTextInput =
		kind === 'button' ? { horizontal: 'center', vertical: 'center' } : kind === 'groupBox' || kind === 'label' ? {} : { vertical: 'center' };
	if (caption) {
		const { text } = settings as XlsControlInput;
		settings.text = { ...usual, ...(typeof text === 'object' ? text : { text: text ?? NAMES[kind] }) };
	}
	change(edit, shape, settings as XlsControlInput, cells);
	if (kind === 'groupBox') relinkOptionButtons(edit, links, cells);
	edit.finish();
	return objectId(shape.obj!);
}

function find(edit: DrawingEdit, id: number): DrawingShape {
	return edit.find(id, (shape) => isControl(shape) === true);
}
export function setControl(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, input: XlsControlInput, cells: ControlCells): void {
	const edit = new DrawingEdit(editor, target);
	change(edit, find(edit, id), input, cells);
	edit.finish();
}
/** Move, resize or relabel a control. Option buttons then work with those they are next to. */
export function moveControl(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, input: XlsObjectInput, cells: ControlCells): void {
	const before = new DrawingEdit(editor, target);
	const kind = controlKind(find(before, id));
	const links = ringLinks(before);
	moveObject(editor, target, id, input, (shape) => isControl(shape) === true);
	if (kind !== 'optionButton' && kind !== 'groupBox') return;
	const edit = new DrawingEdit(editor, target);
	relinkOptionButtons(edit, links, cells, kind === 'optionButton' ? id : undefined);
	edit.finish();
}
export function removeControl(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, cells: ControlCells): void {
	const edit = new DrawingEdit(editor, target);
	const shape = find(edit, id);
	const links = ringLinks(edit);
	edit.remove(shape);
	relinkOptionButtons(edit, links, cells);
	edit.finish();
}
