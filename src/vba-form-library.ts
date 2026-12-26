/**
 * Controls of other libraries on a form: RefEdit, whose state is that of a text
 * box, and the common controls of Windows (MSCOMCTL.OCX), whose format is not
 * documented. Each of their settings below was changed alone in Office 16 and
 * found in the bytes that changed with it; what this package writes was read
 * back by the controls. Bytes that no setting is known for stay as they are.
 *
 * @module vba-form-library
 */

import { FormReader } from './vba-form-block.js';
import type { FormParent, FormSite } from './vba-form-tree.js';
import { BORDERS, checkText, color, invalid, MOUSE_POINTERS, named, toMetric, toPoints } from './vba-form-values.js';

const HORIZONTAL = { horizontal: 0, vertical: 1 } as const;
export const SCROLLINGS = { standard: 0, smooth: 1 } as const;
export const TICK_STYLES = { bottomRight: 0, topLeft: 1, both: 2, none: 3 } as const;
export const TIP_PLACES = { aboveLeft: 0, belowRight: 1 } as const;
export const VIEWS = { icon: 0, smallIcon: 1, list: 2, report: 3 } as const;
export const ARRANGES = { none: 0, left: 1, top: 2 } as const;
export const LABEL_EDITS = { automatic: 0, manual: 1 } as const;
export const SORT_ORDERS = { ascending: 0, descending: 1 } as const;
export const LINE_STYLES = { treeLines: 0, rootLines: 1 } as const;
export const TREE_STYLES = {
	text: 0, pictureText: 1, plusMinusText: 2, plusMinusPictureText: 3, linesText: 4, linesPictureText: 5, linesPlusMinusText: 6, linesPlusMinusPictureText: 7,
} as const;
export const BAR_STYLES = { normal: 0, simple: 1 } as const;

/** Settings of a control of another library; each control has some of them. */
export interface VbaLibrarySettings {
	readonly min?: number;
	readonly max?: number;
	readonly value?: number;
	readonly smallChange?: number;
	readonly largeChange?: number;
	readonly orientation?: keyof typeof HORIZONTAL;
	readonly scrolling?: keyof typeof SCROLLINGS;
	readonly selectRange?: boolean;
	readonly tickStyle?: keyof typeof TICK_STYLES;
	readonly tickFrequency?: number;
	/** Where a slider shows its value while it moves. */
	readonly textPosition?: keyof typeof TIP_PLACES;
	readonly view?: keyof typeof VIEWS;
	readonly arrange?: keyof typeof ARRANGES;
	readonly labelEdit?: keyof typeof LABEL_EDITS;
	readonly sortOrder?: keyof typeof SORT_ORDERS;
	readonly sorted?: boolean;
	readonly multiSelect?: boolean;
	readonly labelWrap?: boolean;
	readonly hideSelection?: boolean;
	readonly hideColumnHeaders?: boolean;
	readonly allowColumnReorder?: boolean;
	readonly checkBoxes?: boolean;
	readonly flatScrollBar?: boolean;
	readonly fullRowSelect?: boolean;
	readonly gridLines?: boolean;
	readonly hotTracking?: boolean;
	readonly hoverSelection?: boolean;
	readonly lineStyle?: keyof typeof LINE_STYLES;
	readonly treeStyle?: keyof typeof TREE_STYLES;
	/** Points. */
	readonly indentation?: number;
	readonly scroll?: boolean;
	readonly singleSelect?: boolean;
	readonly barStyle?: keyof typeof BAR_STYLES;
	/** Text of a status bar of the style `simple`. */
	readonly simpleText?: string;
	readonly showTips?: boolean;
	/** Sunken edges. */
	readonly threeD?: boolean;
}

type Kind = 'integer' | 'float' | 'points' | 'boolean' | 'string' | Readonly<Record<string, number>>;
interface Field {
	readonly at: number;
	readonly kind: Kind;
	/** Place and number of its bits in the 32 at `at`; without them the value takes all of them. */
	readonly shift?: number;
	readonly bits?: number;
}
type Fields = Readonly<Record<string, Field>>;
interface Layout {
	/** Where the part begins that all these controls have. */
	readonly common: number;
	readonly fields: Fields;
	readonly colors?: true;
	readonly noLook?: true;
}

const at = (place: number, kind: Kind = 'integer'): Field => ({ at: place, kind });
const flag = (place: number, shift: number): Field => ({ at: place, kind: 'boolean', shift, bits: 1 });
const list = (place: number, shift: number, bits: number, kind: Kind): Field => ({ at: place, kind, shift, bits });

const LAYOUTS: Readonly<Record<string, Layout>> = {
	ProgressBar: { common: 40, fields: { min: at(28, 'float'), max: at(32, 'float'), orientation: list(36, 0, 16, HORIZONTAL), scrolling: list(36, 16, 16, SCROLLINGS) } },
	Slider: {
		common: 76,
		fields: {
			orientation: at(28, HORIZONTAL), largeChange: at(32), smallChange: at(36), min: at(40), max: at(44), selectRange: flag(48, 0),
			tickStyle: at(60, TICK_STYLES), tickFrequency: at(64), value: at(68), textPosition: at(72, TIP_PLACES),
		},
	},
	ListView: {
		common: 44,
		colors: true,
		fields: {
			view: list(36, 0, 2, VIEWS), arrange: list(36, 2, 2, ARRANGES), labelEdit: list(36, 5, 1, LABEL_EDITS), sortOrder: list(36, 6, 1, SORT_ORDERS), sorted: flag(36, 7), multiSelect: flag(36, 8),
			labelWrap: flag(36, 9), hideSelection: flag(36, 10), hideColumnHeaders: flag(36, 11), allowColumnReorder: flag(36, 12), checkBoxes: flag(36, 13),
			flatScrollBar: flag(36, 14), fullRowSelect: flag(36, 15), gridLines: flag(36, 16), hotTracking: flag(36, 17), hoverSelection: flag(36, 18),
		},
	},
	TreeView: {
		common: 44,
		fields: {
			lineStyle: list(28, 0, 1, LINE_STYLES), treeStyle: list(28, 2, 3, TREE_STYLES), labelEdit: list(28, 5, 1, LABEL_EDITS), hideSelection: flag(28, 7), sorted: flag(28, 8), indentation: at(32, 'points'),
			checkBoxes: flag(36, 0), fullRowSelect: flag(36, 1), hotTracking: flag(36, 2), scroll: flag(36, 3), singleSelect: flag(36, 4),
		},
	},
	StatusBar: { common: 36, fields: { barStyle: at(28, BAR_STYLES), showTips: list(32, 0, 16, 'boolean'), simpleText: at(64, 'string') } },
	TabStrip: { common: 48, fields: { hotTracking: flag(36, 2), multiSelect: flag(36, 3) } },
	Toolbar: { common: 48, fields: { showTips: flag(28, 0) } },
	ImageList: { common: 40, fields: {}, noLook: true },
	ImageCombo: { common: 36, fields: {}, colors: true },
};
/** Flags and colours, counted from the start of the common part. */
const COMMON: Fields = { enabled: flag(12, 1), mousePointer: list(12, 3, 7, MOUSE_POINTERS), borderStyle: list(12, 0, 1, BORDERS), threeD: flag(12, 2) };
const COLORS = { textColor: 16, fillColor: 20 } as const;
/** Settings that belong to the control itself in the model, as with controls of Microsoft Forms. */
const OWN = ['enabled', 'mousePointer', 'borderStyle', 'textColor', 'fillColor'];

const CLASSES: Readonly<Record<string, string>> = {
	'{00024512-0000-0000-C000-000000000046}': 'RefEdit',
	'{CCDB0DF2-FD1A-4856-80BC-32929D8359B7}': 'ListView',
	'{DD2DBE12-F9F8-4E32-B087-DAD1DCEF0783}': 'TreeView',
	'{35053A22-8589-11D1-B16A-00C0F0283628}': 'ProgressBar',
	'{F08DF954-8592-11D1-B16A-00C0F0283628}': 'Slider',
	'{556C2772-F1AD-4DE1-8456-BD6E8F66113B}': 'ImageList',
	'{9A948063-66C3-4F63-AB46-582EDAA35047}': 'TabStrip',
	'{8B2ADD10-33B7-4506-9569-0A1E1DBBEBAE}': 'Toolbar',
	'{585AA280-ED8B-46B2-93AE-132ECFA1DAFC}': 'StatusBar',
	'{DD9DA666-8594-11D1-B16A-00C0F0283628}': 'ImageCombo',
};
export type VbaLibraryClass = 'RefEdit' | 'ListView' | 'TreeView' | 'ProgressBar' | 'Slider' | 'ImageList' | 'TabStrip' | 'Toolbar' | 'StatusBar' | 'ImageCombo';

// ---- Classes of a form ----

const classIndex = (site: FormSite): number => (site.values.get('class') as number) - 0x8000;

/** Class identifier of a control that is not of Microsoft Forms. */
export function libraryClassId(parent: FormParent, site: FormSite): string | undefined {
	const body = parent.classes[classIndex(site)]?.subarray(4);
	if (!body) return undefined;
	const mask = body[0] ?? 0;
	const size = [1, 2, 8].filter((bit) => mask & bit).length * 16;
	if (!(mask & 1) || body.length < 4 + size) return undefined;
	const hex = Array.from(body.subarray(body.length - size, body.length - size + 16), (byte) => byte.toString(16).padStart(2, '0'));
	const take = (from: number, to: number, back: boolean): string => (back ? hex.slice(from, to).reverse() : hex.slice(from, to)).join('');
	return `{${take(0, 4, true)}-${take(4, 6, true)}-${take(6, 8, true)}-${take(8, 10, false)}-${take(10, 16, false)}}`.toUpperCase();
}
export const libraryClass = (parent: FormParent, site: FormSite): VbaLibraryClass | undefined => CLASSES[libraryClassId(parent, site) ?? ''] as VbaLibraryClass | undefined;

/** `FormSiteData` has a table of classes only without this flag. */
const NO_CLASS_TABLE = 0x8000;
function addClass(parent: FormParent, site: FormSite, entry: Uint8Array): void {
	const { classes } = parent;
	let index = classes.findIndex((item) => item.length === entry.length && item.every((byte, i) => byte === entry[i]));
	if (index < 0) index = classes.push(entry) - 1;
	if (index >= 0x7fff) invalid('The form has too many kinds of controls');
	const flags = parent.values.get('flags') as number | undefined;
	if (flags !== undefined && !parent.sharesClasses) parent.values.set('flags', flags & ~NO_CLASS_TABLE);
	site.values.set('class', 0x8000 + index);
}
/** Keep the class of a control that moves; the parts of a form have one table, unless the file says otherwise. */
export function moveClass(from: FormParent, to: FormParent, site: FormSite): void {
	if (from.classes !== to.classes) addClass(to, site, from.classes[classIndex(site)] ?? invalid('The class of the control is not described in the form'));
}

const REF_EDIT = '00003c004b200000ffffffffffffffff1245020000000000c000000000000046121dd28b42ecce119e0d00aa006002f31845020000000000c000000000000046';
/** Describe the class of a new RefEdit control, as Office 16 does. */
export const addRefEdit = (parent: FormParent, site: FormSite): void => addClass(parent, site, Uint8Array.from(REF_EDIT.match(/../g)!, (byte) => Number.parseInt(byte, 16)));

// ---- State of the common controls ----

const MAGIC = 0x12344321;
const COMMON_MAGIC = 0xabcdef01;
const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

function layoutOf(name: string | undefined, state: Uint8Array | undefined): Layout | undefined {
	const layout = name === undefined ? undefined : LAYOUTS[name];
	if (!layout || !state || state.length < layout.common + 28) return undefined;
	const view = viewOf(state);
	return view.getUint32(0, true) === MAGIC && view.getUint32(4, true) === 8 && view.getUint32(layout.common, true) === COMMON_MAGIC ? layout : undefined;
}

function readField(view: DataView, { at: place, kind, shift = 0, bits = 32 }: Field): unknown {
	if (place + 4 > view.byteLength) return undefined;
	if (kind === 'string') {
		const count = view.getUint32(place, true);
		if (count > (view.byteLength - place - 4) / 2) return undefined;
		return Array.from({ length: count }, (_, i) => String.fromCharCode(view.getUint16(place + 4 + i * 2, true))).join('');
	}
	if (kind === 'float') return view.getFloat32(place, true);
	const stored = bits === 32 ? view.getInt32(place, true) : (view.getUint32(place, true) >>> shift) & (2 ** bits - 1);
	if (kind === 'points') return toPoints(stored);
	if (kind === 'integer') return stored;
	return kind === 'boolean' ? stored !== 0 : named('', kind).read(stored);
}

function writeField(state: Uint8Array, field: Field, name: string, value: unknown): Uint8Array {
	const { at: place, kind, shift = 0, bits = 32 } = field;
	const view = viewOf(state);
	if (kind === 'string') {
		const text = checkText(value, name, 255);
		const old = view.getUint32(place, true) * 2;
		if (place + 4 + old > state.length) invalid(`${name} is damaged`);
		const result = new Uint8Array(state.length - old + text.length * 2);
		result.set(state.subarray(0, place));
		const next = viewOf(result);
		next.setUint32(place, text.length, true);
		for (let i = 0; i < text.length; i++) next.setUint16(place + 4 + i * 2, text.charCodeAt(i), true);
		result.set(state.subarray(place + 4 + old), place + 4 + text.length * 2);
		// Length of what follows the size of the control.
		next.setUint32(24, view.getUint32(24, true) + text.length * 2 - old, true);
		return result;
	}
	if (kind === 'float') {
		if (typeof value !== 'number' || !Number.isFinite(Math.fround(value))) invalid(`${name} must be a number`);
		view.setFloat32(place, value as number, true);
		return state;
	}
	let stored: number;
	if (kind === 'boolean') stored = typeof value === 'boolean' ? Number(value) * (2 ** bits - 1) : invalid(`${name} must be true or false`);
	else if (kind === 'points') stored = typeof value === 'number' && value >= 0 && value <= 7200 ? toMetric(value) : invalid(`${name} must lie between 0 and 7200 points`);
	else if (kind === 'integer') stored = Number.isInteger(value) && Math.abs(value as number) <= 0x7fffffff ? (value as number) : invalid(`${name} must be a whole number`);
	else stored = named('', kind).write(value, name, undefined)!;
	if (bits === 32) view.setInt32(place, stored, true);
	else {
		const mask = (2 ** bits - 1) * 2 ** shift;
		view.setUint32(place, ((view.getUint32(place, true) & ~mask) | (stored * 2 ** shift)) >>> 0, true);
	}
	return state;
}

const commonField = (layout: Layout, name: string): Field | undefined => {
	const field = !layout.noLook && Object.hasOwn(COMMON, name) ? COMMON[name] : undefined;
	return field && { ...field, at: field.at + layout.common };
};

/** What is known of a control: its size and look, and `settings` of its own. */
export function readLibraryState(name: VbaLibraryClass | undefined, state: Uint8Array | undefined): Record<string, unknown> {
	const layout = layoutOf(name, state);
	if (!layout) return {};
	const view = viewOf(state!);
	const result: Record<string, unknown> = { width: toPoints(view.getInt32(8, true)), height: toPoints(view.getInt32(12, true)) };
	const settings: Record<string, unknown> = {};
	for (const key of Object.keys(COMMON)) {
		const field = commonField(layout, key);
		if (field) (OWN.includes(key) ? result : settings)[key] = readField(view, field);
	}
	if (layout.colors) for (const [key, place] of Object.entries(COLORS)) result[key] = color('').read(view.getUint32(layout.common + place, true));
	for (const [key, field] of Object.entries(layout.fields)) settings[key] = readField(view, field);
	return { ...result, settings: Object.freeze(Object.fromEntries(Object.entries(settings).filter(([, value]) => value !== undefined))) };
}

/** Change such a control; returns the names of the settings that it does not have. `measure` gives the new size. */
export function changeLibraryState(name: VbaLibraryClass | undefined, site: FormSite, change: Readonly<Record<string, unknown>>, measure?: (old: readonly [number, number]) => readonly [number, number]): string[] {
	const wanted = Object.entries(change).filter(([, value]) => value !== undefined);
	const layout = layoutOf(name, site.state);
	if (!layout) return measure ? invalid('The state of the control has a form that is not known, and so its size is not') : wanted.map(([key]) => key);
	let state: Uint8Array = site.state!.slice();
	if (measure) {
		const view = viewOf(state);
		const [width, height] = measure([view.getInt32(8, true), view.getInt32(12, true)]);
		view.setInt32(8, width, true);
		view.setInt32(12, height, true);
	}
	const rest: string[] = [];
	const apply = (key: string, value: unknown, own: boolean): void => {
		if (key === 'mousePointer' && value === 'custom') invalid('The mouse icon of a control of another library cannot be changed');
		const field = OWN.includes(key) === own ? (commonField(layout, key) ?? (own || !Object.hasOwn(layout.fields, key) ? undefined : layout.fields[key])) : undefined;
		if (field) state = writeField(state, field, key, value);
		else if (own && layout.colors && Object.hasOwn(COLORS, key)) viewOf(state).setUint32(layout.common + COLORS[key as keyof typeof COLORS], color('').write(value, key, undefined)!, true);
		else rest.push(own ? key : `setting ${key}`);
	};
	for (const [key, value] of wanted) {
		if (key !== 'settings') apply(key, value, true);
		else {
			if (typeof value !== 'object' || value === null) invalid('settings must be an object');
			for (const [inner, item] of Object.entries(value as object)) if (item !== undefined) apply(inner, item, false);
		}
	}
	const numbers = readLibraryState(name, state)['settings'] as VbaLibrarySettings;
	if (numbers.min !== undefined && numbers.max !== undefined && numbers.min >= numbers.max) invalid('min must be smaller than max');
	const { min, max, value } = numbers;
	if (min !== undefined && max !== undefined && value !== undefined && (value < min || value > max)) {
		if ((change['settings'] as VbaLibrarySettings | undefined)?.value !== undefined) invalid(`value must lie between ${min} and ${max}`);
		// The control does the same when its limits change.
		state = writeField(state, layout.fields['value']!, 'value', Math.min(max, Math.max(min, value)));
	}
	if (!rest.length) site.state = state;
	return rest;
}
