/**
 * Controls on a form: reading one from its place and state, and changing it.
 *
 * @module vba-form-controls
 */

import { changeFont, fontOf, readText, writeText, type TextState } from './ppt/edit/control-font.js';
import { pictureOf, storedPictureSize, storeMouseIcon, storePicture } from './ppt/edit/control-picture.js';
import { changeControl, controlClass, decodeControlState, encodeControlState, newControl, readControl, type PptControlChange, type PptControlState, type PptControlType } from './ppt/edit/form-controls.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { FormReader, malformed, readBlock, writeBlock, type FormField, type FormPair, type FormValues } from './vba-form-block.js';
import { newTabState, readTabState, setTabs, TAB_BITS, tabsOf, writeTabState } from './vba-form-tabs.js';
import { FORM_ENABLED, FRAME_CLASS, MULTI_PAGE_CLASS, PAGE_CLASS, SITE_DEFAULT, siteClass, siteId, TAB_STRIP_CLASS, TEXT_FONT, type FormParent, type FormSite } from './vba-form-tree.js';
import { changeLibraryState, libraryClass, libraryClassId, readLibraryState } from './vba-form-library.js';
import type { VbaFormControl, VbaFormControlChange, VbaFormControlType } from './vba-form-types.js';
import {
	bit, BORDERS, character, checkPoints, checkText, color, CYCLES, DROP_STYLES, DROP_WHEN, EFFECTS, invalid, length, LIST_STYLES, marked, MATCH_ENTRIES,
	MOUSE_POINTERS, MULTI_SELECT, named, ORIENTATIONS, PICTURE_ALIGNS, PICTURE_SIZE_MODES, SCROLL_BARS, TAB_ORIENTATIONS, TAB_STYLES, toMetric, toPoints,
	TRANSITIONS, whole, type FormValueRule,
} from './vba-form-values.js';

type Rules = Readonly<Record<string, FormValueRule>>;
const CLASSES: Readonly<Record<PptControlType, number>> = {
	image: 12, spinButton: 16, commandButton: 17, label: 21, textBox: 23, listBox: 24, comboBox: 25, checkBox: 26, optionButton: 27, toggleButton: 28, scrollBar: 47,
};
const PARENTS = { page: PAGE_CLASS, frame: FRAME_CLASS, multiPage: MULTI_PAGE_CLASS } as const;
export const classOf = (type: Exclude<VbaFormControlType, 'other'>): number => (type === 'tabStrip' ? TAB_STRIP_CLASS : type in PARENTS ? PARENTS[type as keyof typeof PARENTS] : CLASSES[type as PptControlType] ?? invalid(`There is no ${String(type)} control`));
const typeOf = (site: FormSite): VbaFormControlType => {
	const cls = siteClass(site);
	const find = (names: Readonly<Record<string, number>>): string | undefined => Object.keys(names).find((name) => names[name] === cls);
	if (site.parent) return find(PARENTS) as VbaFormControlType;
	return (site.state && (cls === TAB_STRIP_CLASS ? 'tabStrip' : (find(CLASSES) as PptControlType | undefined))) || 'other';
};

const part = (field: string, shift: number): FormValueRule => {
	const rule = named(field, SCROLL_BARS);
	return { field, read: (stored = 0x0c) => rule.read((stored >> shift) & 3), write: (value, name, old = 0x0c) => (old & ~(3 << shift)) | (rule.write(value, name, undefined)! << shift) };
};
/** Settings of a form, frame or page. */
const SURFACE: Rules = {
	fillColor: color('fillColor'),
	textColor: color('textColor'),
	borderColor: color('borderColor'),
	borderStyle: named('borderStyle', BORDERS, 0),
	effect: named('effect', EFFECTS, 0),
	mousePointer: named('pointer', MOUSE_POINTERS, 0),
	pictureAlign: named('pictureAlignment', PICTURE_ALIGNS, 2),
	pictureSizeMode: named('pictureSizeMode', PICTURE_SIZE_MODES, 0),
	pictureTiling: marked('tiling'),
	zoom: whole('zoom', 100, 10, 400),
	scrollBars: part('scrollBars', 0),
	keepScrollBars: part('scrollBars', 2),
	cycle: named('cycle', CYCLES, 0),
};
const TABS: Rules = {
	selected: whole('selected', 0xffffffff, -1),
	mousePointer: named('pointer', MOUSE_POINTERS, 0),
	fillColor: color('fillColor'),
	textColor: color('textColor'),
	tabOrientation: named('orientation', TAB_ORIENTATIONS, 0),
	tabStyle: named('style', TAB_STYLES, 0),
	multiRow: marked('multiRow'),
	tabWidth: length('tabWidth'),
	tabHeight: length('tabHeight'),
	enabled: bit('bits', 2, TAB_BITS),
};
const PAGE_RULES: Rules = { transition: named('effect', TRANSITIONS, 0), transitionPeriod: whole('period', 0, 0, 10000) };

const LISTS: readonly string[] = ['comboBox', 'listBox'];
const TEXTS: readonly string[] = ['comboBox', 'textBox'];
const WORDS: readonly string[] = ['label', 'commandButton', 'checkBox', 'optionButton', 'toggleButton'];
function controlRules(type: PptControlType): Rules {
	const { bits, fields } = controlClass(type);
	const flag = (at: number, inverted = false): FormValueRule => bit('bits', 2 ** at, bits, inverted);
	const morph = [...LISTS, 'textBox', 'checkBox', 'optionButton', 'toggleButton'].includes(type);
	const own: ReadonlyArray<readonly [name: string, applies: boolean, rule: FormValueRule]> = [
		['borderColor', !morph || TEXTS.includes(type) || type === 'listBox', color('borderColor')],
		['borderStyle', !morph || TEXTS.includes(type) || type === 'listBox', named('borderStyle', BORDERS, type === 'image' ? 1 : 0)],
		['effect', type !== 'toggleButton', named('effect', EFFECTS, morph ? 2 : 0)],
		['textColor', true, color('textColor')],
		['fillColor', true, color('fillColor')],
		['mousePointer', true, named('pointer', MOUSE_POINTERS, 0)],
		['accelerator', WORDS.includes(type), character('accelerator')],
		['opaque', type === 'image' || TEXTS.includes(type) || WORDS.includes(type), flag(3)],
		['wordWrap', type === 'textBox' || WORDS.includes(type), flag(23)],
		['autoSize', TEXTS.includes(type) || WORDS.includes(type), flag(28)],
		['autoSize', type === 'image', marked('autoSize')],
		['takeFocusOnClick', true, marked('takeFocus', false)],
		['captionLeft', type === 'checkBox' || type === 'optionButton', flag(13)],
		['passwordChar', type === 'textBox', character('passwordChar')],
		['scrollBars', type === 'textBox', named('scrollBars', SCROLL_BARS, 0)],
		['integralHeight', type === 'textBox' || type === 'listBox', flag(11)],
		['hideSelection', TEXTS.includes(type), flag(29)],
		['enterKeyBehavior', type === 'textBox', flag(20)],
		['tabKeyBehavior', type === 'textBox', flag(22)],
		['keepSelection', TEXTS.includes(type), flag(21)],
		['autoTab', TEXTS.includes(type), flag(30)],
		['dragBehavior', TEXTS.includes(type), flag(19)],
		['selectionMargin', TEXTS.includes(type), flag(26)],
		['columnCount', LISTS.includes(type), whole('columnCount', 1, -1, 32767, 16)],
		['columnHeads', LISTS.includes(type), flag(10)],
		['boundColumn', LISTS.includes(type), whole('boundColumn', 1, 0, 65535)],
		['textColumn', LISTS.includes(type), whole('textColumn', 0xffff, -1, 32767, 16)],
		['listStyle', LISTS.includes(type), named('listStyle', LIST_STYLES, 0)],
		['matchEntry', LISTS.includes(type), named('matchEntry', MATCH_ENTRIES, 2)],
		['listRows', type === 'comboBox', whole('listRows', 8, 1, 32767)],
		['listWidth', type === 'comboBox', length('listWidth')],
		['matchRequired', type === 'comboBox', flag(12)],
		['multiSelect', type === 'listBox', named('multiSelect', MULTI_SELECT, 0)],
		['tripleState', type === 'checkBox' || type === 'optionButton' || type === 'toggleButton', bit('multiSelect', 1, 0)],
		['showDropButton', type === 'comboBox', named('dropButtonWhen', DROP_WHEN, 0)],
		['dropButton', type === 'comboBox', named('dropButtonStyle', DROP_STYLES, 1)],
		['smallChange', true, whole('smallChange', 1)],
		['largeChange', true, whole('largeChange', 1)],
		['delay', true, whole('delay', 50, 0)],
		['orientation', true, named('orientation', ORIENTATIONS, 0xffffffff)],
		['proportionalThumb', true, bit('proportionalThumb', 0xffff, 0xffff)],
		['pictureAlign', type === 'image', named('pictureAlignment', PICTURE_ALIGNS, 2)],
		['pictureSizeMode', type === 'image', named('pictureSizeMode', PICTURE_SIZE_MODES, 0)],
		['pictureTiling', type === 'image', marked('tiling')],
	];
	return Object.fromEntries(own.filter(([, applies, { field }]) => applies && fields.some(([name]) => name === field)).map(([name, , rule]) => [name, rule]));
}

type Numbers = Map<string, unknown>;
const readRules = (rules: Rules, values: Numbers): Record<string, unknown> => Object.fromEntries(Object.entries(rules).map(([name, { field, read }]) => [name, read(values.get(field) as number | undefined)]));
/** Store the values that `rules` know; returns the names of the others. */
function changeRules(rules: Rules, values: Numbers, change: Readonly<Record<string, unknown>>): string[] {
	const rest: string[] = [];
	// As in Office, a single border and an effect replace each other.
	if (rules['borderStyle'] && rules['effect']) {
		if (change['borderStyle'] === 'single' && change['effect'] === undefined) change = { ...change, effect: 'flat' };
		else if (change['effect'] !== undefined && change['effect'] !== 'flat' && change['borderStyle'] === undefined) change = { ...change, borderStyle: 'none' };
	}
	for (const [name, value] of Object.entries(change)) {
		if (value === undefined) continue;
		if (!Object.hasOwn(rules, name)) {
			rest.push(name);
			continue;
		}
		const { field, write } = rules[name]!;
		const stored = write(value, name, values.get(field) as number | undefined);
		if (stored === undefined) values.delete(field);
		else values.set(field, stored);
	}
	return rest;
}

/** Keep the words of a refusal of the shared control codec as an error of the form. */
export function guardedForm<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof Error && error.name === 'PptEditRefusal') return invalid(error.message);
		throw error;
	}
}

// ---- Forms, frames and pages ----

/** The font of a form: text properties, or the older font object of OLE. */
function parentFont(stored: Uint8Array): TextState {
	const body = stored.subarray(16);
	if (stored[0] === TEXT_FONT[0]) return readText(body)?.state ?? {};
	const view = new DataView(body.buffer, body.byteOffset, body.byteLength);
	let name = '';
	for (const byte of body.subarray(11)) name += String.fromCharCode(byte);
	const flags = body[3]!;
	return { name, charset: body[1]!, effects: (flags & 2) | (flags & 4) | (flags & 8), weight: view.getUint16(4, true) || 400, height: Math.round(view.getUint32(6, true) / 500) };
}
const pair = (values: FormValues, name: string, fallback: FormPair = [0, 0]): FormPair => (values.get(name) as FormPair | undefined) ?? fallback;
const DEFAULT_SIZE: FormPair = [4000, 3000];
export const parentSize = (parent: FormParent): FormPair => pair(parent.values, 'size', DEFAULT_SIZE);
export const parentEnabled = ({ values }: FormParent): boolean => (((values.get('flags') as number | undefined) ?? FORM_ENABLED) & FORM_ENABLED) !== 0;
export const setParentEnabled = ({ values }: FormParent, on: unknown): void => {
	const old = (values.get('flags') as number | undefined) ?? FORM_ENABLED;
	const next = bit('flags', FORM_ENABLED, FORM_ENABLED).write(on, 'enabled', old)!;
	if (next !== FORM_ENABLED || values.has('flags')) values.set('flags', next);
};

export function readSurface(parent: FormParent): Record<string, unknown> {
	const { values, font, picture, mouseIcon } = parent;
	const [width, height] = pair(values, 'logicalSize', DEFAULT_SIZE);
	const [left, top] = pair(values, 'scroll');
	return {
		...readRules(SURFACE, values),
		...(font ? { font: fontOf(parentFont(font)) } : {}),
		...(picture ? { picture: pictureOf(picture) } : {}),
		...(mouseIcon ? { mouseIcon: pictureOf(mouseIcon) } : {}),
		scrollWidth: toPoints(width), scrollHeight: toPoints(height), scrollLeft: toPoints(left), scrollTop: toPoints(top),
	};
}
/** Change the area of a form, frame or page; returns the names of the settings that it has no place for. */
export function changeSurface(parent: FormParent, change: Readonly<Record<string, unknown>>): string[] {
	const { values } = parent;
	return changeRules(SURFACE, values, change).filter((name) => {
		const value = change[name];
		switch (name) {
			case 'font':
				if (value === null) delete parent.font;
				else {
					const text = changeFont(parent.font ? parentFont(parent.font) : { name: 'Tahoma', charset: 0, pitch: 2 }, value as object);
					parent.font = new ByteWriter().bytes(TEXT_FONT).bytes(writeText(text)).toBytes();
				}
				return false;
			case 'picture':
				if (value === null) delete parent.picture;
				else {
					const fill = SURFACE['fillColor']!.read(values.get('fillColor') as number | undefined) as string | undefined;
					parent.picture = storePicture(value, fill && /^[0-9A-F]{6}$/.test(fill) ? fill : 'F0F0F0');
				}
				return false;
			case 'mouseIcon':
				if (value === null) delete parent.mouseIcon;
				else parent.mouseIcon = storeMouseIcon(value);
				if (value !== null) values.set('pointer', MOUSE_POINTERS.custom);
				else if (values.get('pointer') === MOUSE_POINTERS.custom) values.delete('pointer');
				return false;
			case 'scrollWidth':
			case 'scrollHeight': {
				const [width, height] = pair(values, 'logicalSize', DEFAULT_SIZE);
				const size = checkPoints(value, name, 0);
				values.set('logicalSize', name === 'scrollWidth' ? [size, height] : [width, size]);
				return false;
			}
			case 'scrollLeft':
			case 'scrollTop': {
				const [left, top] = pair(values, 'scroll');
				const at = checkPoints(value, name, 0);
				values.set('scroll', name === 'scrollLeft' ? [at, top] : [left, at]);
				return false;
			}
		}
		return true;
	});
}

// ---- Columns of lists, behind the font ----

const COLUMN: readonly FormField[] = [['width', 0, 4]];
/** Where the text properties of a control stand, and the bytes behind them. */
function textPlace(type: PptControlType, { values, rest }: PptControlState): { start: number; end: number; text: TextState } | undefined {
	let start = 0;
	for (const [name] of controlClass(type).fields) if ((name === 'picture' || name === 'mouseIcon') && values.has(name)) start += storedPictureSize(rest, start) ?? malformed('a damaged picture');
	const text = readText(rest.subarray(start));
	return text && { start, end: start + text.size, text: text.state };
}
function columnWidths(type: PptControlType, state: PptControlState): (number | undefined)[] {
	const count = (state.values.get('columnInfo') as number | undefined) ?? 0;
	const place = textPlace(type, state);
	if (!count || !place) return [];
	const stream = new FormReader(state.rest.subarray(place.end));
	if (count * 8 > stream.left) malformed('damaged columns');
	// The last column comes first.
	return Array.from({ length: count }, () => {
		const width = ((readBlock(stream, COLUMN).get('width') as number | undefined) ?? -1) | 0;
		return width < 0 ? undefined : toPoints(width);
	}).reverse();
}
function setColumnWidths(type: PptControlType, state: PptControlState, widths: unknown): void {
	if (!Array.isArray(widths) || widths.length > 1024) invalid('columnWidths must be a list of at most 1024 widths');
	const place = textPlace(type, state) ?? malformed('a damaged font');
	const w = new ByteWriter().bytes(state.rest.subarray(0, place.end));
	for (const width of [...(widths as unknown[])].reverse()) w.bytes(writeBlock(new Map(width === undefined ? [] : [['width', checkPoints(width, 'Column width', 0)]]), COLUMN));
	state.rest = w.toBytes();
	if ((widths as unknown[]).length) state.values.set('columnInfo', (widths as unknown[]).length);
	else state.values.delete('columnInfo');
}

// ---- Places ----

const SITE: Rules = {
	visible: bit('flags', 2, SITE_DEFAULT),
	tabStop: bit('flags', 1, SITE_DEFAULT),
	default: bit('flags', 4, SITE_DEFAULT),
	cancel: bit('flags', 8, SITE_DEFAULT),
	helpContextId: whole('help', 0),
};
const SITE_TEXTS = { tag: 'tag', tip: 'tip', controlSource: 'source', rowSource: 'rows' } as const;
export const siteName = (site: FormSite): string => (site.values.get('name') as string | undefined) ?? '';
export const siteTabIndex = (site: FormSite): number => (((site.values.get('tabIndex') as number | undefined) ?? 0xffff) << 16) >> 16;
export const stripOf = (parent: FormParent): FormSite | undefined => parent.pages && parent.sites.find((site) => siteId(site) === parent.pages!.values.get('strip'));
/** The pages of a MultiPage in the order of its tabs. */
export const pagesOf = (parent: FormParent): FormSite[] => parent.pages!.ids.map((id) => parent.sites.find((site) => siteId(site) === id)!);

/** A control with those in it, as plain data. */
export function readSite(owner: FormParent, site: FormSite): VbaFormControl {
	const { values, parent, state } = site;
	const type = typeOf(site);
	const [left, top] = pair(values, 'position');
	const result: Record<string, unknown> = { type, name: siteName(site), left: toPoints(left), top: toPoints(top), width: undefined, height: undefined };
	const size = ([width, height]: FormPair): void => void Object.assign(result, { width: toPoints(width), height: toPoints(height) });
	Object.assign(result, readRules(SITE, values), { tabIndex: siteTabIndex(site) });
	for (const [name, field] of Object.entries(SITE_TEXTS)) result[name] = values.get(field) ?? '';
	if (parent) {
		size(parentSize(parent));
		if (type === 'multiPage') {
			const tabs = readTabState(stripOf(parent)!.state!);
			Object.assign(result, readRules(TABS, tabs.values), { enabled: !parent.pages!.values.has('disabled'), font: fontOf(tabs.text) });
			const captions = tabsOf(tabs);
			result['controls'] = Object.freeze(
				pagesOf(parent).map((page, i) => {
					const { caption = '', accelerator = '', tip = '', visible = true, enabled = true } = captions[i] ?? {};
					const item = readSite(parent, page);
					return Object.freeze({ ...item, caption, accelerator, tip, visible, enabled, ...readRules(PAGE_RULES, parent.pages!.items[i + 1]!) });
				}),
			);
		} else {
			Object.assign(result, readSurface(parent), { enabled: parentEnabled(parent), caption: parent.values.get('caption') ?? '' });
			result['controls'] = Object.freeze(parent.sites.map((child) => readSite(parent, child)));
		}
	} else if (type === 'tabStrip') {
		const tabs = readTabState(state!);
		size(pair(tabs.values, 'size'));
		Object.assign(result, readRules(TABS, tabs.values), { tabs: Object.freeze(tabsOf(tabs)), font: fontOf(tabs.text), ...(tabs.mouseIcon ? { mouseIcon: pictureOf(tabs.mouseIcon) } : {}) });
	} else if (type === 'other') {
		const className = libraryClass(owner, site);
		Object.assign(result, className === 'RefEdit' && state ? readForms('textBox', state) : readLibraryState(className, state), { classId: libraryClassId(owner, site), className });
	} else Object.assign(result, readForms(type as PptControlType, state!));
	return Object.freeze(Object.fromEntries(Object.entries(result).filter(([, value]) => value !== undefined))) as unknown as VbaFormControl;
}

/** Settings of a control of Microsoft Forms. A RefEdit control has those of a text box. */
function readForms(kind: PptControlType, data: Uint8Array): Record<string, unknown> {
	const { shared: { type: _type, textColor: _text, fillColor: _fill, ...shared }, state } = guardedForm(() => ({ shared: readControl(kind, data), state: decodeControlState(kind, data) }));
	const { values } = state;
	const result: Record<string, unknown> = {};
	const bytes = values.get('size');
	if (bytes instanceof Uint8Array) {
		const stream = new FormReader(bytes);
		Object.assign(result, { width: toPoints(stream.number(4)), height: toPoints(stream.number(4)) });
	}
	Object.assign(result, shared, readRules(controlRules(kind), values), LISTS.includes(kind) ? { columnWidths: Object.freeze(columnWidths(kind, state)) } : {});
	if (kind === 'comboBox') result['dropDownList'] = values.get('style') === 7;
	return result;
}

/** Settings of a tab strip or MultiPage that its tabs hold. */
function changeTabState(site: FormSite, change: Record<string, unknown>): string[] {
	const tabs = readTabState(site.state!);
	const rest = changeRules(TABS, tabs.values, change).filter((name) => {
		const value = change[name];
		if (name === 'tabs') setTabs(tabs, value as never);
		else if (name === 'font') tabs.text = guardedForm(() => changeFont(tabs.text, value as object | null));
		else if (name === 'mouseIcon') {
			if (value === null) delete tabs.mouseIcon;
			else {
				tabs.mouseIcon = guardedForm(() => storeMouseIcon(value));
				tabs.values.set('pointer', MOUSE_POINTERS.custom);
			}
			if (value === null && tabs.values.get('pointer') === MOUSE_POINTERS.custom) tabs.values.delete('pointer');
		} else return true;
		return false;
	});
	const count = tabsOf(tabs).length;
	if (change['selected'] !== undefined && (change['selected'] as number) >= count) invalid('selected must be the number of a tab, counted from 0');
	site.state = writeTabState(tabs);
	return rest;
}

/** Change a control. Its name and its place in the tab order belong to the form, and are not looked at here. */
export function changeSite(owner: FormParent, site: FormSite, change: VbaFormControlChange): void {
	const { values, parent } = site;
	const type = typeOf(site);
	const { name: _name, tabIndex: _tabIndex, left, top, width, height, ...settings } = change;
	if (left !== undefined || top !== undefined) {
		const [x, y] = pair(values, 'position');
		values.set('position', [left === undefined ? x : checkPoints(left, 'left'), top === undefined ? y : checkPoints(top, 'top')]);
	}
	const page = type === 'page';
	const special: Record<string, unknown> = { ...settings };
	if (page) changePage(owner, site, special);
	let rest = changeRules(SITE, values, special).filter((name) => {
		if (!Object.hasOwn(SITE_TEXTS, name)) return true;
		const text = checkText(special[name], name);
		if (text) values.set(SITE_TEXTS[name as keyof typeof SITE_TEXTS], text);
		else values.delete(SITE_TEXTS[name as keyof typeof SITE_TEXTS]);
		return false;
	});
	const remaining = (): Record<string, unknown> => Object.fromEntries(rest.map((name) => [name, special[name]]));
	const measure = ([w, h]: FormPair): FormPair => [width === undefined ? w : checkPoints(width, 'width', 0), height === undefined ? h : checkPoints(height, 'height', 0)];
	const resized = width !== undefined || height !== undefined;
	if (type === 'other') {
		const className = libraryClass(owner, site);
		if (className === 'RefEdit' && site.state) {
			changeForms(site, 'textBox', remaining(), resized ? measure : undefined);
			rest = [];
		} else rest = changeLibraryState(className, site, remaining(), resized ? measure : undefined);
	} else if (parent) {
		if (resized) resizeParent(parent, measure(parentSize(parent)));
		if (type === 'multiPage') {
			const { enabled, tabs, ...look } = remaining();
			if (tabs !== undefined) invalid('The tabs of a MultiPage are its pages');
			if (enabled !== undefined) {
				if (typeof enabled !== 'boolean') invalid('enabled must be true or false');
				if (enabled) parent.pages!.values.delete('disabled');
				else parent.pages!.values.set('disabled', 1);
			}
			rest = changeTabState(stripOf(parent)!, look);
			if (look['selected'] !== undefined) showPage(parent);
		} else {
			rest = guardedForm(() => changeSurface(parent, remaining())).filter((name) => {
				if (name === 'enabled') setParentEnabled(parent, special[name]);
				else if (name === 'caption') {
					const text = checkText(special[name], name);
					if (text) parent.values.set('caption', text);
					else parent.values.delete('caption');
				} else return true;
				return false;
			});
		}
	} else if (type === 'tabStrip') {
		rest = changeTabState(site, remaining());
		if (resized) {
			const tabs = readTabState(site.state!);
			tabs.values.set('size', measure(pair(tabs.values, 'size')));
			site.state = writeTabState(tabs);
		}
	} else {
		changeForms(site, type as PptControlType, remaining(), resized ? measure : undefined);
		rest = [];
	}
	if (rest.length) invalid(`A ${type} control has no ${rest[0]}`);
}

/** Change the size of a frame, or of a MultiPage with its pages. */
function resizeParent(parent: FormParent, size: FormPair): void {
	const old = parentSize(parent);
	parent.values.set('size', size);
	const strip = stripOf(parent);
	if (!strip) return;
	const tabs = readTabState(strip.state!);
	tabs.values.set('size', size);
	strip.state = writeTabState(tabs);
	for (const page of pagesOf(parent)) {
		const [width, height] = parentSize(page.parent!);
		page.parent!.values.set('size', [Math.max(0, width + size[0] - old[0]), Math.max(0, height + size[1] - old[1])]);
	}
}

/** Only the page of the selected tab counts as visible. */
export function showPage(parent: FormParent): void {
	const tabs = readTabState(stripOf(parent)!.state!);
	const selected = (tabs.values.get('selected') as number | undefined) ?? -1;
	pagesOf(parent).forEach((page, i) => changeRules({ visible: SITE['visible']! }, page.values, { visible: i === selected }));
}

/** What a page shows on its tab, and how it appears, is with the MultiPage. Takes those settings out of `change`. */
function changePage(owner: FormParent, site: FormSite, change: Record<string, unknown>): void {
	const at = owner.pages!.ids.indexOf(siteId(site));
	const strip = stripOf(owner)!;
	const tabs = readTabState(strip.state!);
	const list = tabsOf(tabs) as unknown as Record<string, unknown>[];
	const tab = { ...list[at] };
	for (const name of ['caption', 'accelerator', 'tip', 'visible', 'enabled']) {
		if (change[name] !== undefined) tab[name] = change[name];
		delete change[name];
	}
	list[at] = tab;
	setTabs(tabs, list);
	strip.state = writeTabState(tabs);
	const own = Object.fromEntries(Object.keys(PAGE_RULES).map((name) => [name, change[name]]));
	changeRules(PAGE_RULES, owner.pages!.items[at + 1]!, own);
	for (const name of Object.keys(PAGE_RULES)) delete change[name];
}

const isHex = (value: unknown): boolean => typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value);
function changeForms(site: FormSite, type: PptControlType, change: Record<string, unknown>, measure?: (old: FormPair) => FormPair): void {
	const rules = controlRules(type);
	const { columnWidths: widths, dropDownList, ...rest } = change;
	const shared: Record<string, unknown> = {};
	for (const [name, value] of Object.entries(rest)) if (!Object.hasOwn(rules, name) || (name === 'fillColor' && isHex(value) && change['picture'])) shared[name] = value;
	const data = guardedForm(() => changeControl(type, site.state!, shared as PptControlChange));
	const state = guardedForm(() => decodeControlState(type, data));
	const { values } = state;
	changeRules(rules, values, Object.fromEntries(Object.entries(rest).filter(([name]) => Object.hasOwn(rules, name))));
	if (widths !== undefined) LISTS.includes(type) ? setColumnWidths(type, state, widths) : invalid(`A ${type} control has no columnWidths`);
	if (dropDownList !== undefined) {
		if (type !== 'comboBox') invalid(`A ${type} control has no dropDownList`);
		if (typeof dropDownList !== 'boolean') invalid('dropDownList must be true or false');
		values.set('style', dropDownList ? 7 : 3);
		const bits = (values.get('bits') as number | undefined) ?? controlClass(type).bits;
		values.set('bits', (dropDownList ? bits & ~0x4000 : bits | 0x4000) >>> 0);
	}
	if (measure) {
		const old = values.get('size');
		const stream = old instanceof Uint8Array ? new FormReader(old) : undefined;
		const [width, height] = measure(stream ? [stream.number(4), stream.number(4)] : [0, 0]);
		values.set('size', new ByteWriter().u32(width).u32(height).toBytes());
	}
	site.state = guardedForm(() => encodeControlState(type, state));
}

/** Points that a new control takes, as the toolbox of the editor gives them. */
export const DEFAULT_SIZES: Readonly<Record<string, readonly [number, number]>> = {
	label: [72, 18], textBox: [72, 18], comboBox: [72, 18], listBox: [72, 72], checkBox: [108, 18], optionButton: [108, 18], toggleButton: [72, 24], commandButton: [72, 24],
	tabStrip: [144, 108], scrollBar: [12.75, 63.8], spinButton: [12.75, 25.5], image: [72, 72], frame: [216, 144], multiPage: [144, 108],
};
const text = (center: boolean): TextState => ({ name: 'Tahoma', charset: 0, pitch: 2, ...(center ? { align: 3 } : {}) });
const BUTTON_COLORS = { fillColor: 0x8000000f, textColor: 0x80000012 };

/** State of a new control that holds no others. */
export function newState(type: PptControlType | 'tabStrip', extra: Readonly<Record<string, number>> = {}): Uint8Array {
	const [width, height] = DEFAULT_SIZES[type]!;
	if (type === 'tabStrip') {
		const tabs = newTabState(text(false));
		tabs.values.set('size', [toMetric(width), toMetric(height)]);
		return writeTabState(tabs);
	}
	const state = decodeControlState(type, newControl(type, width * 8, height * 8, {}));
	const { values } = state;
	for (const [name, value] of Object.entries(extra)) values.set(name, value);
	if (type === 'label') for (const name of ['fillColor', 'textColor']) values.delete(name);
	if (type === 'checkBox' || type === 'optionButton') for (const [name, value] of Object.entries(BUTTON_COLORS)) values.set(name, value);
	if (type === 'listBox') values.set('matchEntry', 0);
	if (state.rest.length) state.rest = writeText(text(type === 'commandButton' || type === 'toggleButton'));
	return encodeControlState(type, state);
}
