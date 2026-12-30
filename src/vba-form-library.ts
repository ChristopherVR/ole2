/**
 * Controls of other libraries on a form: RefEdit, whose state is that of a text
 * box, and the common controls of Windows (MSCOMCTL.OCX), whose format is not
 * documented. Each of their settings below was changed alone in Office 16 and
 * found in the bytes that changed with it; what this package writes was read
 * back by the controls. Bytes that no setting is known for stay as they are.
 *
 * @module vba-form-library
 */

import { changeFont, fontOf } from './ppt/edit/control-font.js';
import { pictureOf, storeMouseIcon, storePicture } from './ppt/edit/control-picture.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { readFormFont, writeStandardFont } from './vba-form-font.js';
import { COMMON_SIZE, readLibraryContents, writeLibraryContents, type LibraryContents, type LibraryListKind } from './vba-form-library-contents.js';
import {
	firstImageSize, readLibraryItems, writeLibraryItems, type VbaLibraryTab, type VbaListColumn, type VbaListImage, type VbaStatusPanel, type VbaToolbarButton,
} from './vba-form-library-items.js';
import { STANDARD_FONT, type FormParent, type FormSite } from './vba-form-tree.js';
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
export const STRIP_STYLES = { tabs: 0, buttons: 1, flatButtons: 2 } as const;
export const TAB_WIDTHS = { justified: 0, nonJustified: 1, fixed: 2 } as const;
export const PLACEMENTS = { top: 0, bottom: 1, left: 2, right: 3 } as const;
export const SELECTED_TABS = { standard: 0, opposite: 1 } as const;
export const BUTTON_TEXTS = { bottom: 0, right: 1 } as const;
export const LIST_PICTURES = { topLeft: 0, topRight: 1, bottomLeft: 2, bottomRight: 3, center: 4, tile: 5 } as const;
const DRAG_MODES = { manual: 0, automatic: 1 } as const;
const DROP_MODES = { none: 0, manual: 1 } as const;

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
	/** Whether the control starts a drag of its own, and whether it takes part in one that ends on it. */
	readonly dragMode?: keyof typeof DRAG_MODES;
	readonly dropMode?: keyof typeof DROP_MODES;
	/** The part of a slider that is marked while `selectRange` is on. */
	readonly selectionStart?: number;
	readonly selectionLength?: number;

	/** Names of ImageList controls on the same form; empty for none. */
	readonly imageList?: string;
	readonly hotImageList?: string;
	readonly disabledImageList?: string;
	readonly iconList?: string;
	readonly smallIconList?: string;
	readonly headerIconList?: string;

	readonly tabs?: readonly VbaLibraryTab[];
	readonly tabStyle?: keyof typeof STRIP_STYLES;
	readonly tabWidthStyle?: keyof typeof TAB_WIDTHS;
	/** Points; `tabFixedWidth` counts for the width style `fixed`. */
	readonly tabFixedWidth?: number;
	readonly tabFixedHeight?: number;
	readonly tabMinWidth?: number;
	/** Side where the tabs are. Tabs at the left or right are in several rows, unless `multiRow` says otherwise. */
	readonly placement?: keyof typeof PLACEMENTS;
	readonly multiRow?: boolean;
	/** Whether the row of the selected tab goes to the other side. */
	readonly selectedRow?: keyof typeof SELECTED_TABS;
	/** Lines between flat buttons. */
	readonly separators?: boolean;

	readonly panels?: readonly VbaStatusPanel[];

	readonly buttons?: readonly VbaToolbarButton[];
	/** Points. The control makes buttons larger where their text or image needs it. */
	readonly buttonWidth?: number;
	readonly buttonHeight?: number;
	readonly flat?: boolean;
	/** Where the text of a button is, seen from its image. */
	readonly buttonText?: keyof typeof BUTTON_TEXTS;
	readonly allowCustomize?: boolean;
	readonly wrappable?: boolean;
	readonly helpFile?: string;
	readonly helpContextId?: number;

	readonly columns?: readonly VbaListColumn[];
	/** Column that the list is sorted by, counted from 0. */
	readonly sortKey?: number;
	/** Place of the `picture` behind the list, and whether the text covers it. */
	readonly pictureAlign?: keyof typeof LIST_PICTURES;
	readonly opaqueText?: boolean;

	/** Between the parts of the path of a node. */
	readonly pathSeparator?: string;
	/** Steps of ten pixels by which the items of an ImageCombo are indented. */
	readonly itemIndent?: number;

	readonly images?: readonly VbaListImage[];
	/** Pixels; 0 while there are no images. Without a size of its own the list takes that of the first image. */
	readonly imageWidth?: number;
	readonly imageHeight?: number;
	/** The colour that is transparent while `useMaskColor` is on. */
	readonly maskColor?: string;
	readonly useMaskColor?: boolean;
}
/** Settings to change; the lists are replaced as a whole. */
export interface VbaLibrarySettingsChange extends Omit<VbaLibrarySettings, LibraryListKind> {
	readonly tabs?: readonly Partial<VbaLibraryTab>[];
	readonly panels?: readonly Partial<VbaStatusPanel>[];
	readonly buttons?: readonly VbaNewToolbarButton[];
	readonly columns?: readonly Partial<VbaListColumn>[];
	readonly images?: readonly (Partial<VbaListImage> & Pick<VbaListImage, 'picture'>)[];
}
export type VbaNewToolbarButton = Partial<Omit<VbaToolbarButton, 'menus'>> & { readonly menus?: readonly Partial<VbaToolbarButton['menus'][number]>[] };

type Kind = 'integer' | 'float' | 'floatPoints' | 'points' | 'boolean' | 'color' | Readonly<Record<string, number>>;
interface Field {
	readonly at: number;
	readonly kind: Kind;
	/** Place and number of its bits in the 32 at `at`; without them the value takes all of them. */
	readonly shift?: number;
	readonly bits?: number;
	/** A second place where the same bit is. */
	readonly copy?: Field;
}
type Fields = Readonly<Record<string, Field>>;
interface Layout {
	/** Where the part begins that all these controls have. */
	readonly common: number;
	readonly fields: Fields;
	/** Names of the settings of `COMMON` that this control has. */
	readonly has: readonly string[];
	/** Texts and lists of its contents. */
	readonly texts?: readonly string[];
	readonly list?: LibraryListKind;
	/** Settings outside of `settings` that only this control has. */
	readonly own?: Fields;
	readonly font?: true;
}

const at = (place: number, kind: Kind = 'integer'): Field => ({ at: place, kind });
const flag = (place: number, shift: number): Field => ({ at: place, kind: 'boolean', shift, bits: 1 });
const list = (place: number, shift: number, bits: number, kind: Kind): Field => ({ at: place, kind, shift, bits });

const LOOK = ['enabled', 'mousePointer', 'dropMode'];
const EDGES = ['borderStyle', 'threeD'];
const LAYOUTS: Readonly<Record<string, Layout>> = {
	ProgressBar: {
		common: 40,
		has: [...LOOK, ...EDGES],
		fields: { min: at(28, 'float'), max: at(32, 'float'), orientation: list(36, 0, 16, HORIZONTAL), scrolling: list(36, 16, 16, SCROLLINGS) },
	},
	Slider: {
		common: 76,
		has: [...LOOK, 'borderStyle'],
		fields: {
			orientation: at(28, HORIZONTAL), largeChange: at(32), smallChange: at(36), min: at(40), max: at(44), selectRange: flag(48, 0), selectionStart: at(52), selectionLength: at(56),
			tickStyle: at(60, TICK_STYLES), tickFrequency: at(64), value: at(68), textPosition: at(72, TIP_PLACES),
		},
	},
	ListView: {
		common: 44,
		has: [...LOOK, ...EDGES, 'textColor', 'fillColor'],
		texts: ['iconList', 'smallIconList', 'headerIconList'],
		list: 'columns',
		font: true,
		fields: {
			sortKey: at(28), dragMode: { ...list(44 + 12, 11, 1, DRAG_MODES), copy: list(32, 0, 16, DRAG_MODES) }, dropMode: { ...list(44 + 12, 13, 1, DROP_MODES), copy: list(32, 16, 16, DROP_MODES) },
			view: list(36, 0, 2, VIEWS), arrange: list(36, 2, 2, ARRANGES), labelEdit: list(36, 5, 1, LABEL_EDITS), sortOrder: list(36, 6, 1, SORT_ORDERS), sorted: flag(36, 7), multiSelect: flag(36, 8),
			labelWrap: flag(36, 9), hideSelection: flag(36, 10), hideColumnHeaders: flag(36, 11), allowColumnReorder: flag(36, 12), checkBoxes: flag(36, 13),
			flatScrollBar: flag(36, 14), fullRowSelect: flag(36, 15), gridLines: flag(36, 16), hotTracking: flag(36, 17), hoverSelection: flag(36, 18),
			pictureAlign: list(36, 19, 3, LIST_PICTURES), opaqueText: flag(36, 23),
		},
	},
	TreeView: {
		common: 44,
		has: [...LOOK, ...EDGES, 'dragMode'],
		texts: ['imageList', 'pathSeparator'],
		font: true,
		fields: {
			lineStyle: list(28, 0, 1, LINE_STYLES), treeStyle: list(28, 2, 3, TREE_STYLES), labelEdit: list(28, 5, 1, LABEL_EDITS), hideSelection: flag(28, 7), sorted: flag(28, 8), indentation: at(32, 'points'),
			checkBoxes: flag(36, 0), fullRowSelect: flag(36, 1), hotTracking: flag(36, 2), scroll: flag(36, 3), singleSelect: flag(36, 4),
		},
	},
	StatusBar: { common: 36, has: LOOK, texts: ['simpleText'], list: 'panels', font: true, fields: { barStyle: list(28, 0, 16, BAR_STYLES), showTips: list(32, 0, 16, 'boolean') } },
	TabStrip: {
		common: 48,
		has: LOOK,
		texts: ['imageList'],
		list: 'tabs',
		font: true,
		fields: {
			multiRow: flag(28, 0), showTips: flag(28, 1), tabWidthStyle: list(28, 3, 2, TAB_WIDTHS), tabFixedWidth: list(32, 0, 15, 'points'), tabFixedHeight: list(32, 16, 15, 'points'),
			tabStyle: list(36, 0, 2, STRIP_STYLES), hotTracking: flag(36, 2), multiSelect: flag(36, 3), placement: list(36, 4, 2, PLACEMENTS), separators: flag(36, 6),
			tabMinWidth: at(40, 'points'), selectedRow: list(44, 0, 1, SELECTED_TABS),
		},
	},
	Toolbar: {
		common: 48,
		has: [...LOOK, 'borderStyle'],
		texts: ['imageList', 'hotImageList', 'disabledImageList', 'helpFile'],
		list: 'buttons',
		fields: {
			showTips: flag(28, 0), allowCustomize: flag(28, 1), wrappable: flag(28, 3), threeD: flag(28, 4), buttonWidth: at(32, 'floatPoints'), buttonHeight: at(36, 'floatPoints'), helpContextId: at(40),
			flat: flag(44, 0), buttonText: list(44, 5, 1, BUTTON_TEXTS),
		},
	},
	ImageList: {
		common: 40,
		has: ['fillColor'],
		list: 'images',
		fields: { imageWidth: list(28, 0, 16, 'integer'), imageHeight: list(28, 16, 16, 'integer'), maskColor: at(32, 'color'), useMaskColor: list(36, 0, 16, 'boolean') },
	},
	ImageCombo: { common: 36, has: [...LOOK, 'dragMode', 'textColor', 'fillColor'], texts: ['text', 'imageList'], font: true, own: { locked: flag(28, 1) }, fields: { itemIndent: at(32) } },
};
/** Flags and colours, counted from the start of the common part. */
const COMMON: Fields = {
	enabled: flag(12, 1), mousePointer: list(12, 3, 7, MOUSE_POINTERS), borderStyle: list(12, 0, 1, BORDERS), threeD: flag(12, 2), dragMode: list(12, 11, 1, DRAG_MODES), dropMode: list(12, 13, 1, DROP_MODES),
	textColor: at(16, 'color'), fillColor: at(20, 'color'),
};
/** Settings that belong to the control itself in the model, as with controls of Microsoft Forms. */
const OWN = ['enabled', 'mousePointer', 'borderStyle', 'textColor', 'fillColor', 'locked', 'text'];
/** Optional parts of the contents, and the bits that tell they are there. */
const PRESENT = { helpFile: flag(28, 5), imageList: flag(40, 1), pathSeparator: flag(40, 0), picture: flag(36, 22) } as const;
const HAS_PART: Readonly<Record<string, readonly (keyof typeof PRESENT)[]>> = { Toolbar: ['helpFile'], TreeView: ['imageList', 'pathSeparator'], ListView: ['picture'] };
const USUAL_SEPARATOR = '\\';
/** A status bar with a panel for the time or the date looks at the clock. */
const USES_CLOCK = flag(28, 16);
const SHOWS_CLOCK = [5, 6];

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
	if (kind === 'float') return view.getFloat32(place, true);
	if (kind === 'floatPoints') return toPoints(view.getFloat32(place, true));
	if (kind === 'color') return color('').read(view.getUint32(place, true));
	const stored = bits === 32 ? view.getInt32(place, true) : (view.getUint32(place, true) >>> shift) & (2 ** bits - 1);
	if (kind === 'points') return toPoints(stored);
	if (kind === 'integer') return stored;
	return kind === 'boolean' ? stored !== 0 : named('', kind).read(stored);
}

function writeField(state: Uint8Array, field: Field, name: string, value: unknown): void {
	const { at: place, kind, shift = 0, bits = 32, copy } = field;
	const view = viewOf(state);
	if (copy) writeField(state, copy, name, value);
	if (kind === 'float') {
		if (typeof value !== 'number' || !Number.isFinite(Math.fround(value))) invalid(`${name} must be a number`);
		return view.setFloat32(place, value as number, true);
	}
	const metric = (): number => (typeof value === 'number' && value >= 0 && value <= 7200 ? toMetric(value) : invalid(`${name} must lie between 0 and 7200 points`));
	if (kind === 'floatPoints') return view.setFloat32(place, metric(), true);
	let stored: number;
	if (kind === 'boolean') stored = typeof value === 'boolean' ? Number(value) * (2 ** bits - 1) : invalid(`${name} must be true or false`);
	else if (kind === 'points') stored = metric();
	else if (kind === 'color') stored = color('').write(value, name, undefined)!;
	else if (kind === 'integer') stored = Number.isInteger(value) && Math.abs(value as number) <= 0x7fffffff ? (value as number) : invalid(`${name} must be a whole number`);
	else stored = named('', kind).write(value, name, undefined)!;
	if (bits === 32) view.setUint32(place, stored, true);
	else {
		if (stored < 0 || stored >= 2 ** bits) invalid(`${name} is too large`);
		const mask = (2 ** bits - 1) * 2 ** shift;
		view.setUint32(place, ((view.getUint32(place, true) & ~mask) | (stored * 2 ** shift)) >>> 0, true);
	}
}

const commonField = (layout: Layout, name: string): Field | undefined => {
	const field = layout.has.includes(name) && !Object.hasOwn(layout.fields, name) ? COMMON[name] : undefined;
	return field && { ...field, at: field.at + layout.common };
};
/** Where a setting is; `own` ones are not in `settings`. */
const fieldOf = (layout: Layout, name: string, own: boolean): Field | undefined => {
	if (OWN.includes(name) !== own) return undefined;
	const fields = (own ? layout.own : layout.fields) ?? {};
	return Object.hasOwn(fields, name) ? fields[name] : commonField(layout, name);
};
function contentsOf(name: VbaLibraryClass, layout: Layout, state: Uint8Array, codePage: number): LibraryContents | undefined {
	const view = viewOf(state);
	const has = (part: keyof typeof PRESENT): boolean => !!HAS_PART[name]?.includes(part) && readField(view, PRESENT[part]) === true;
	return readLibraryContents(name, state, layout.common + COMMON_SIZE, { helpFile: has('helpFile'), imageList: has('imageList'), pathSeparator: has('pathSeparator'), picture: has('picture'), codePage });
}

/** What is known of a control: its size and look, what it holds, and `settings` of its own. */
export function readLibraryState(name: VbaLibraryClass | undefined, state: Uint8Array | undefined, codePage = 1252): Record<string, unknown> {
	const layout = layoutOf(name, state);
	if (!layout) return {};
	const view = viewOf(state!);
	const result: Record<string, unknown> = { width: toPoints(view.getInt32(8, true)), height: toPoints(view.getInt32(12, true)) };
	const settings: Record<string, unknown> = {};
	for (const key of layout.has) (OWN.includes(key) ? result : settings)[key] = readField(view, fieldOf(layout, key, OWN.includes(key))!);
	for (const [key, field] of Object.entries(layout.own ?? {})) result[key] = readField(view, field);
	for (const [key, field] of Object.entries(layout.fields)) settings[key] = readField(view, field);
	const contents = contentsOf(name!, layout, state!, codePage);
	if (contents) {
		for (const key of layout.texts ?? []) (OWN.includes(key) ? result : settings)[key] = contents.texts[key] ?? (key === 'pathSeparator' ? USUAL_SEPARATOR : '');
		if (layout.list) settings[layout.list] = readLibraryItems(layout.list, contents.items);
		if (contents.font) result['font'] = fontOf(readFormFont(contents.font));
		if (contents.mouseIcon) result['mouseIcon'] = pictureOf(contents.mouseIcon);
		if (contents.picture) result['picture'] = pictureOf(contents.picture);
	}
	return { ...result, settings: Object.freeze(Object.fromEntries(Object.entries(settings).filter(([, value]) => value !== undefined))) };
}

/** What a change needs to know of the form around the control. */
export interface LibraryPlace {
	/** Gives the new size. */
	readonly measure?: (old: readonly [number, number]) => readonly [number, number];
	/** Font that the control shows while it has none of its own. */
	readonly font?: Uint8Array;
	readonly codePage?: number;
}

/** Change such a control; returns the names of the settings that it does not have. */
export function changeLibraryState(name: VbaLibraryClass | undefined, site: FormSite, change: Readonly<Record<string, unknown>>, { measure, font, codePage = 1252 }: LibraryPlace = {}): string[] {
	const wanted = Object.entries(change).filter(([, value]) => value !== undefined);
	const layout = layoutOf(name, site.state);
	if (!layout) return measure ? invalid('The state of the control has a form that is not known, and so its size is not') : wanted.map(([key]) => key);
	const state: Uint8Array = site.state!.slice();
	if (measure) {
		const view = viewOf(state);
		const [width, height] = measure([view.getInt32(8, true), view.getInt32(12, true)]);
		view.setInt32(8, width, true);
		view.setInt32(12, height, true);
	}
	const given: Record<string, unknown> = {};
	const rest: string[] = [];
	const held: [key: string, value: unknown][] = [];
	const apply = (key: string, value: unknown, own: boolean): void => {
		const field = fieldOf(layout, key, own);
		const holds = own
			? (key === 'text' && !!layout.texts?.includes(key)) || (key === 'font' && !!layout.font) || (key === 'mouseIcon' && layout.has.includes('mousePointer')) || (key === 'picture' && name === 'ListView')
			: key !== 'text' && (layout.list === key || !!layout.texts?.includes(key));
		if (field) writeField(state, field, key, value);
		else if (holds) held.push([key, value]);
		else rest.push(own ? key : `setting ${key}`);
	};
	for (const [key, value] of wanted) {
		if (key !== 'settings') apply(key, value, true);
		else {
			if (typeof value !== 'object' || value === null) invalid('settings must be an object');
			for (const [inner, item] of Object.entries(value as object)) if (item !== undefined) apply(inner, (given[inner] = item), false);
		}
	}
	if (rest.length) return rest;
	const numbers = readLibraryState(name, state, codePage)['settings'] as VbaLibrarySettings;
	if (numbers.min !== undefined && numbers.max !== undefined && numbers.min >= numbers.max) invalid('min must be smaller than max');
	const { min, max, value } = numbers;
	if (min !== undefined && max !== undefined && value !== undefined && (value < min || value > max)) {
		if (given['value'] !== undefined) invalid(`value must lie between ${min} and ${max}`);
		// The control does the same when its limits change.
		writeField(state, layout.fields['value']!, 'value', Math.min(max, Math.max(min, value)));
	}
	for (const key of ['buttonWidth', 'itemIndent', 'sortKey', 'selectionLength', 'helpContextId']) if (typeof given[key] === 'number' && given[key] < 0) invalid(`${key} must not be negative`);
	// As in the control, tabs at a side stand in several rows.
	if ((given['placement'] === 'left' || given['placement'] === 'right') && given['multiRow'] === undefined) writeField(state, layout.fields['multiRow']!, 'multiRow', true);
	if (held.length) site.state = changeContents(name!, layout, state, held, given, change, { font, codePage });
	else {
		checkSortKey(given, numbers.columns);
		site.state = state;
	}
	return [];
}

/** The list that the images of tabs, buttons and columns come from. */
const IMAGE_LISTS: Readonly<Partial<Record<LibraryListKind, 'imageList' | 'headerIconList'>>> = { tabs: 'imageList', buttons: 'imageList', columns: 'headerIconList' };
const LIST_NAMES = ['imageList', 'hotImageList', 'disabledImageList', 'iconList', 'smallIconList', 'headerIconList'] as const;

/** Refuse new names of image lists that are not there, and images that such a list does not have. `find` gives the settings of a list. */
export function checkImageLists(settings: VbaLibrarySettings, given: Readonly<Record<string, unknown>>, find: (name: string) => VbaLibrarySettings | undefined): void {
	for (const key of LIST_NAMES) if (given[key] && settings[key] && !find(settings[key])) invalid(`The form has no ImageList named ${settings[key]}`);
	for (const [list, key] of Object.entries(IMAGE_LISTS) as [LibraryListKind, 'imageList' | 'headerIconList'][]) {
		if (given[list] === undefined && given[key] === undefined) continue;
		const images = find(settings[key] ?? '')?.images;
		for (const { image } of (settings[list] ?? []) as readonly { readonly image?: number | string }[])
			if (images && image !== undefined && (typeof image === 'number' ? image > images.length : !images.some((item) => item.key === image))) invalid(`${settings[key]} has no image ${image}`);
	}
}
/** Names of image lists in `settings` that were `old` before; undefined when there are none. */
export function renamedImageLists(settings: VbaLibrarySettings | undefined, old: string, name: string): VbaLibrarySettings | undefined {
	const found = LIST_NAMES.filter((key) => settings?.[key]?.toLowerCase() === old.toLowerCase());
	return found.length ? Object.fromEntries(found.map((key) => [key, name])) : undefined;
}

function checkSortKey(given: Readonly<Record<string, unknown>>, columns: VbaLibrarySettings['columns']): void {
	if (columns && (given['sortKey'] as number | undefined ?? 0) >= Math.max(1, columns.length)) invalid('sortKey must be the number of a column, counted from 0');
}

/** Change texts, lists, pictures and the font of a control. */
function changeContents(name: VbaLibraryClass, layout: Layout, state: Uint8Array, held: readonly [string, unknown][], given: Readonly<Record<string, unknown>>, change: Readonly<Record<string, unknown>>, { font, codePage = 1252 }: LibraryPlace): Uint8Array {
	const contents = contentsOf(name, layout, state, codePage) ?? invalid('What the control holds has a form that is not known, and so it cannot be changed');
	const view = viewOf(state);
	const mark = (part: keyof typeof PRESENT, on: boolean): void => writeField(state, PRESENT[part], part, on);
	for (const [key, value] of held) {
		if (key === layout.list) {
			const mask = name === 'ImageList' && readField(view, layout.fields['useMaskColor']!) ? readField(view, layout.fields['maskColor']!) : undefined;
			contents.items = writeLibraryItems(layout.list, value, typeof mask === 'string' && /^[\dA-F]{6}$/.test(mask) ? mask : 'F0F0F0');
		} else if (key === 'font') {
			if (value === null) delete contents.font;
			else contents.font = new ByteWriter().bytes(STANDARD_FONT).bytes(writeStandardFont(changeFont(contents.font ? readFormFont(contents.font) : font ? readFormFont(font) : { name: 'Tahoma', height: 165 }, value as object))).toBytes();
		} else if (key === 'mouseIcon') {
			const pointer = commonField(layout, 'mousePointer')!;
			if (value === null) delete contents.mouseIcon;
			else contents.mouseIcon = storeMouseIcon(value);
			if (change['mousePointer'] === undefined && (value !== null || readField(view, pointer) === 'custom')) writeField(state, pointer, 'mousePointer', value === null ? 'default' : 'custom');
		} else if (key === 'picture') {
			const back = readField(view, commonField(layout, 'fillColor')!);
			if (value === null) delete contents.picture;
			else contents.picture = storePicture(value, typeof back === 'string' && /^[\dA-F]{6}$/.test(back) ? back : 'FFFFFF');
			mark('picture', value !== null);
		} else {
			contents.texts[key] = checkText(value, key, key === 'simpleText' ? 255 : undefined);
			if (key === 'pathSeparator' && value === '') invalid('pathSeparator must not be empty, because the control does not store that');
			if (key === 'helpFile' || (key === 'imageList' && name === 'TreeView')) mark(key, value !== '');
			if (key === 'pathSeparator') {
				if (value === USUAL_SEPARATOR) delete contents.texts[key];
				mark(key, value !== USUAL_SEPARATOR);
			}
		}
	}
	if (name === 'StatusBar') writeField(state, USES_CLOCK, 'barStyle', contents.items.some(({ flags }) => SHOWS_CLOCK.includes(flags & 7)));
	if (name === 'ListView') checkSortKey(given, readLibraryItems('columns', contents.items) as unknown as VbaLibrarySettings['columns']);
	if (name === 'ImageList' && given['images'] !== undefined) {
		const size = contents.items.length ? firstImageSize(contents.items) : [0, 0];
		(['imageWidth', 'imageHeight'] as const).forEach((key, i) => {
			if (!contents.items.length || (given[key] === undefined && !readField(view, layout.fields[key]!))) writeField(state, layout.fields[key]!, key, size[i]);
		});
	}
	const images = layout.list && IMAGE_LISTS[layout.list];
	if (images && !contents.texts[images] && contents.items.some(({ image, texts }) => image || texts['imageKey'])) invalid(`An image needs the name of an image list in ${images}`);
	return writeLibraryContents(name, state.subarray(0, layout.common + COMMON_SIZE), contents, codePage);
}
