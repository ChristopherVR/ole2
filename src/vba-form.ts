/**
 * Forms of a macro project: reading, creating and changing them with the
 * controls on them ([MS-OFORMS]). A form is a module of the project, a
 * storage with its controls, and the settings of its window as text.
 *
 * @module vba-form
 */

import { controlClass, needControlLibrary } from './vba-control-libraries.js';
import type { FormPair, FormValues } from './vba-form-block.js';
import {
	changeSite, changeSurface, classOf, DEFAULT_SIZES, guardedForm, newState, pagesOf, parentEnabled, parentSize, readSite, readSurface, setParentEnabled,
	showPage, siteName, siteTabIndex, stripOf,
} from './vba-form-controls.js';
import { changeFrame, countChange, FRAME_SETTINGS, frameEnabled, frameSettings, newFrame, readFrame, sizeFrame, writeFrame, type FormFrame } from './vba-form-frame.js';
import { readTabState, setTabs, tabsOf, writeTabState } from './vba-form-tabs.js';
import { FRAME_CLASS, MULTI_PAGE_CLASS, PAGE_CLASS, readFormTree, siteClass, siteId, SITE_DEFAULT, SITE_PROMOTES, TAB_STRIP_CLASS, writeFormTree, type FormParent, type FormSite } from './vba-form-tree.js';
import { addRefEdit, checkImageLists, libraryClass, moveClass, renamedImageLists } from './vba-form-library.js';
import type { VbaLibrarySettings } from './vba-form-library.js';
import type { VbaForm, VbaFormChange, VbaFormControl, VbaFormControlChange, VbaFormFont, VbaNewForm, VbaNewFormControl } from './vba-form-types.js';
import { checkPoints, invalid, toMetric, toPoints } from './vba-form-values.js';
import { VbaError } from './vba-limits.js';
import type { VbaModule, VbaProject } from './vba-model.js';
import { randomVbaProjectId } from './vba-password.js';
import { vbaModuleHeader } from './vba-project-create.js';

const FRAME_STREAM = '\u0003VBFrame';
const NAME = /^\p{L}[\p{L}\p{N}_]*$/u;
const MAX_NAME = 255;
const MAX_CONTROLS = 4096;
const MAX_NESTING = 20;
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Stands for a class of the table of the form until the control has its place there. */
const REF_EDIT_CLASS = 0x7fff;
const DRAW_BUFFER = 32000;
const NO_CLASS_TABLE = 0x8004;
/** Settings of the design view that the editor gives a MultiPage. */
const PAGES_DESIGN = Uint8Array.from([0x00, 0x02, 0x0c, 0x00, 0x19, 0x00, 0x00, 0x00, 0xfc, 0x8f, 0x00, 0x00, 0xff, 0x01, 0x00, 0x00]);
/** Space that a MultiPage keeps around its pages: left, top, and both sides together. */
const PAGE_ROOM = { left: 53, top: 547, width: 106, height: 600 };
const TAKES_COLORS: readonly string[] = ['label', 'checkBox', 'optionButton', 'tabStrip', 'frame', 'multiPage'];

const newParent = (size: FormPair, values: Iterable<readonly [string, number]> = [], owner?: FormParent): FormParent => ({
	classes: owner?.classes ?? [],
	...(owner ? { sharesClasses: true as const } : {}),
	...(owner?.codePage ? { codePage: owner.codePage } : {}),
	values: new Map<string, number | FormPair>([...values, ['size', size], ['logicalSize', [0, 0]], ['drawBuffer', DRAW_BUFFER]]) as FormValues,
	sites: [],
	extra: [],
});

interface Place {
	owner: FormParent;
	site: FormSite;
}

/** A form while it is being changed. */
export class VbaFormEditor {
	readonly #tree: FormParent;
	readonly #frame: FormFrame;
	readonly #name: string;

	/** @internal */
	constructor(name: string, tree: FormParent, frame: FormFrame) {
		this.#name = name;
		this.#tree = tree;
		this.#frame = frame;
	}

	/** The form as it is now, with the changes made so far. */
	get form(): VbaForm {
		const [width, height] = parentSize(this.#tree);
		const values = {
			name: this.#name,
			...frameSettings(this.#frame),
			width: toPoints(width),
			height: toPoints(height),
			enabled: parentEnabled(this.#tree) && frameEnabled(this.#frame),
			...readSurface(this.#tree),
			controls: Object.freeze(this.#tree.sites.map((site) => readSite(this.#tree, site))),
		};
		return Object.freeze(Object.fromEntries(Object.entries(values).filter(([, value]) => value !== undefined))) as unknown as VbaForm;
	}

	/** Change the form itself. */
	set(change: VbaFormChange): void {
		const { width, height, enabled, ...rest } = change;
		if (width !== undefined || height !== undefined) {
			const [x, y] = parentSize(this.#tree);
			const size: FormPair = [width === undefined ? x : checkPoints(width, 'width', 0), height === undefined ? y : checkPoints(height, 'height', 0)];
			this.#tree.values.set('size', size);
			sizeFrame(this.#frame, ...size);
		}
		if (enabled !== undefined) {
			setParentEnabled(this.#tree, enabled);
			changeFrame(this.#frame, 'enabled', enabled);
		}
		const surface: Record<string, unknown> = {};
		for (const [name, value] of Object.entries(rest)) {
			if (value === undefined) continue;
			if (FRAME_SETTINGS.has(name)) changeFrame(this.#frame, name, value);
			else surface[name] = value;
		}
		const [unknown] = guardedForm(() => changeSurface(this.#tree, surface));
		if (unknown) invalid(`A form has no ${unknown}`);
	}

	*#all(owner = this.#tree): Generator<Place> {
		for (const site of owner.sites) {
			yield { owner, site };
			if (site.parent) yield* this.#all(site.parent);
		}
	}
	#find(name: string): Place {
		for (const place of this.#all()) if (siteName(place.site) && same(siteName(place.site), String(name))) return place;
		return invalid(`The form has no control named ${String(name)}`);
	}
	#checkName(name: unknown, self?: FormSite): string {
		if (typeof name !== 'string' || name.length > MAX_NAME || !NAME.test(name)) return invalid(`${JSON.stringify(name)} is not a name for a control`);
		for (const { site } of this.#all()) if (site !== self && same(siteName(site), name)) return invalid(`The form already has a control named ${name}`);
		return name;
	}
	#freeName(type: string): string {
		const taken = new Set([...this.#all()].map(({ site }) => siteName(site).toLowerCase()));
		const stem = type[0]!.toUpperCase() + type.slice(1);
		let number = 1;
		while (taken.has(`${stem}${number}`.toLowerCase())) number++;
		return stem + number;
	}
	#nextId(owner: FormParent): number {
		let next = (this.#tree.values.get('nextId') as number | undefined) ?? 1;
		for (const { site } of this.#all()) next = Math.max(next, siteId(site) + 1);
		for (const parent of [this.#tree, owner]) parent.values.set('nextId', next + 1);
		return next;
	}
	/** How deep a frame or page stands in the form. */
	#depth(owner: FormParent, from = this.#tree): number {
		if (from === owner) return 0;
		for (const { parent } of from.sites) {
			const depth = parent ? this.#depth(owner, parent) : -1;
			if (depth >= 0) return depth + 1;
		}
		return -1;
	}

	/** Add a control, with those in it, to the form or to the frame, page or MultiPage named `parent`. Returns its name. */
	add(control: VbaNewFormControl, parent?: string): string {
		const owner = parent === undefined ? this.#tree : (this.#find(parent).site.parent ?? invalid(`${parent} cannot hold controls`));
		return this.#add(owner, control);
	}

	#add(owner: FormParent, control: VbaNewFormControl): string {
		const { type, name: given, controls, tabIndex, ...change } = control;
		const cls = type === 'refEdit' ? REF_EDIT_CLASS : classOf(type);
		if ((cls === PAGE_CLASS) !== !!owner.pages) invalid(owner.pages ? 'A MultiPage holds pages only' : 'A page belongs to a MultiPage');
		if ([...this.#all()].length >= MAX_CONTROLS || this.#depth(owner) >= MAX_NESTING) invalid('The form has too many controls');
		const name = this.#checkName(given ?? this.#freeName(type));
		const id = this.#nextId(owner);
		const site: FormSite = {
			depth: 0,
			values: new Map<string, number | string | FormPair>([['name', name], ['id', id], ['tabIndex', this.#order(owner).length], ['class', cls], ['position', [0, 0]]]) as FormValues,
		};
		const size = DEFAULT_SIZES[type];
		const metric: FormPair = size ? [toMetric(size[0]), toMetric(size[1])] : [0, 0];
		if (cls === PAGE_CLASS) this.#addPage(owner, site, name);
		else if (cls === FRAME_CLASS) {
			site.parent = newParent(metric, [['flags', NO_CLASS_TABLE], ['effect', 3]], owner);
			if (change.caption === undefined) site.parent.values.set('caption', name);
		} else if (cls === MULTI_PAGE_CLASS) this.#addPages(owner, site, metric);
		else if (type === 'refEdit') {
			addRefEdit(owner, site);
			site.state = newState('textBox', { dropButtonStyle: 3, dropButtonWhen: 2 });
		} else {
			site.state = newState(type as Parameters<typeof newState>[0]);
			if (type === 'label') site.values.set('flags', SITE_DEFAULT & ~1);
		}
		if (site.parent) site.values.set('flags', (SITE_DEFAULT & ~0x10) | SITE_PROMOTES);
		owner.sites.push(site);
		if (cls === TAB_STRIP_CLASS && !change.tabs) changeSite(owner, site, { tabs: [{}, {}] });
		if (['label', 'commandButton', 'checkBox', 'optionButton', 'toggleButton'].includes(type) && change.caption === undefined) changeSite(owner, site, { caption: name });
		if (cls !== PAGE_CLASS) this.#takeOver(owner, site, type);
		// The page that shows is known once all pages are there.
		const { selected, ...settings } = change;
		changeSite(owner, site, cls === MULTI_PAGE_CLASS ? settings : change);
		if (change.default) this.#single('default', site);
		if (change.cancel) this.#single('cancel', site);
		const inside = controls ?? (cls === MULTI_PAGE_CLASS ? [{ type: 'page' as const }, { type: 'page' as const }] : []);
		if (inside.length && !site.parent) invalid(`A ${type} control cannot hold others`);
		for (const child of inside) this.#add(site.parent!, child);
		if (cls === MULTI_PAGE_CLASS && inside.length) changeSite(owner, site, { selected: selected ?? 0 });
		if (tabIndex !== undefined) this.#reorder(owner, site, tabIndex);
		return name;
	}

	/** The font of a form, frame or page, which without one of its own has that of what it stands on. */
	#fontOf(owner: FormParent, from = this.#tree, font?: VbaFormFont): VbaFormFont | undefined {
		const own = (readSurface(from) as unknown as VbaFormControl).font ?? font;
		if (from === owner) return own;
		const inside = from.sites.find(({ parent }) => parent && this.#depth(owner, parent) >= 0);
		return inside && this.#fontOf(owner, inside.parent, own);
	}
	/** New controls take the font, and some the colours, of what they stand on. */
	#takeOver(owner: FormParent, site: FormSite, type: string): void {
		const { textColor, fillColor } = readSurface(owner) as unknown as VbaFormControl;
		const font = this.#fontOf(owner);
		if (font && !['image', 'spinButton', 'scrollBar', 'frame'].includes(type)) changeSite(owner, site, { font });
		if (TAKES_COLORS.includes(type)) changeSite(owner, site, { ...(textColor ? { textColor } : {}), ...(fillColor ? { fillColor } : {}) });
	}

	#addPages(owner: FormParent, site: FormSite, size: FormPair): void {
		const parent = newParent(size, [['flags', NO_CLASS_TABLE | 0x4000]], owner);
		parent.design = PAGES_DESIGN;
		site.parent = parent;
		const id = this.#nextId(parent) + 1;
		parent.values.set('nextId', id + 1);
		this.#tree.values.set('nextId', id + 1);
		const tabs = readTabState(newState('tabStrip'));
		tabs.values.set('size', size);
		parent.sites.push({
			depth: 0,
			values: new Map<string, number | FormPair>([['id', id], ['tabIndex', 0], ['class', TAB_STRIP_CLASS], ['position', [0, 0]]]) as FormValues,
			state: writeTabState(tabs),
		});
		parent.pages = { items: [new Map()], values: new Map([['count', 0], ['strip', id]]) as FormValues, ids: [] };
	}

	#addPage(owner: FormParent, site: FormSite, name: string): void {
		const [width, height] = parentSize(owner);
		site.parent = newParent([Math.max(0, width - PAGE_ROOM.width), Math.max(0, height - PAGE_ROOM.height)], [['flags', NO_CLASS_TABLE]], owner);
		site.values.set('position', [PAGE_ROOM.left, PAGE_ROOM.top]);
		site.values.set('tabIndex', owner.pages!.ids.length + 1);
		const strip = stripOf(owner)!;
		const tabs = readTabState(strip.state!);
		const list = tabsOf(tabs);
		let number = Math.max((tabs.values.get('allocated') as number | undefined) ?? 0, list.length) + 1;
		while (list.some((tab) => same(tab.name, `Tab${number}`))) number++;
		setTabs(tabs, [...list, { name: `Tab${number}`, caption: name }]);
		tabs.values.set('allocated', number);
		strip.state = writeTabState(tabs);
		owner.pages!.items.push(new Map());
		owner.pages!.ids.push(siteId(site));
		owner.pages!.values.set('count', owner.pages!.ids.length);
	}

	/** Only one button answers the Enter key, and one the Esc key. */
	#single(role: 'default' | 'cancel', kept: FormSite): void {
		for (const { owner, site } of this.#all()) if (site !== kept && siteName(site) && readSiteFlag(site, role)) changeSite(owner, site, { [role]: false });
	}

	/** Controls of a form, frame or page in the order of the Tab key; pages in the order of their tabs. */
	#order(owner: FormParent): FormSite[] {
		if (owner.pages) return pagesOf(owner);
		const last = (site: FormSite): number => (siteTabIndex(site) < 0 ? 0x10000 : siteTabIndex(site));
		return owner.sites.map((site, i) => ({ site, i })).sort((a, b) => last(a.site) - last(b.site) || a.i - b.i).map(({ site }) => site);
	}
	#reorder(owner: FormParent, site: FormSite, index: unknown): void {
		const order = this.#order(owner);
		if (!Number.isInteger(index) || (index as number) < 0 || (index as number) >= order.length) invalid(`tabIndex must be a number from 0 to ${order.length - 1}`);
		const from = order.indexOf(site);
		order.splice(index as number, 0, ...order.splice(from, 1));
		if (owner.pages) {
			owner.pages.ids = order.map(siteId);
			const { items } = owner.pages;
			items.splice((index as number) + 1, 0, ...items.splice(from + 1, 1));
			const strip = stripOf(owner)!;
			const tabs = readTabState(strip.state!);
			const list = tabsOf(tabs);
			const shown = list[(tabs.values.get('selected') as number | undefined) ?? -1];
			list.splice(index as number, 0, ...list.splice(from, 1));
			setTabs(tabs, list);
			if (shown) tabs.values.set('selected', list.indexOf(shown));
			strip.state = writeTabState(tabs);
			owner.sites = [strip, ...order, ...owner.sites.filter((item) => item !== strip && !order.includes(item))];
		}
		this.#number(owner);
	}
	#number(owner: FormParent): void {
		this.#order(owner).forEach((item, i) => item.values.set('tabIndex', i + (owner.pages ? 1 : 0)));
	}

	#imageList(name: string): VbaLibrarySettings | undefined {
		for (const { owner, site } of this.#all()) if (same(siteName(site), name) && siteClass(site) >= 0x8000 && libraryClass(owner, site) === 'ImageList') return readSite(owner, site).settings;
		return undefined;
	}
	/** Controls find their image list by its name. */
	#renameImageList(old: string, name: string): void {
		for (const { owner, site } of this.#all()) {
			if (siteClass(site) < 0x8000 || site.parent) continue;
			const settings = renamedImageLists(readSite(owner, site).settings, old, name);
			if (settings) changeSite(owner, site, { settings });
		}
	}

	/** Change a control; `name` in `change` renames it. Code that mentions the old name does not follow. */
	change(name: string, change: VbaFormControlChange): void {
		const { owner, site } = this.#find(name);
		changeSite(owner, site, change);
		if (change.settings) checkImageLists(readSite(owner, site).settings ?? {}, change.settings as Record<string, unknown>, (list) => this.#imageList(list));
		if (change.name !== undefined) {
			const old = siteName(site);
			site.values.set('name', this.#checkName(change.name, site));
			if (libraryClass(owner, site) === 'ImageList') this.#renameImageList(old, change.name);
		}
		if (change.tabIndex !== undefined) this.#reorder(owner, site, change.tabIndex);
		if (change.default) this.#single('default', site);
		if (change.cancel) this.#single('cancel', site);
	}

	#take({ owner, site }: Place): void {
		if (owner.pages) {
			const at = owner.pages.ids.indexOf(siteId(site));
			const strip = stripOf(owner)!;
			const tabs = readTabState(strip.state!);
			const selected = (tabs.values.get('selected') as number | undefined) ?? 0;
			const list = tabsOf(tabs);
			list.splice(at, 1);
			setTabs(tabs, list);
			if (!list.length) tabs.values.delete('selected');
			else if (selected > at || selected >= list.length) tabs.values.set('selected', Math.max(0, selected - 1));
			strip.state = writeTabState(tabs);
			owner.pages.ids.splice(at, 1);
			owner.pages.items.splice(at + 1, 1);
			owner.pages.values.set('count', owner.pages.ids.length);
		}
		owner.sites = owner.sites.filter((item) => item !== site);
		if (owner.pages) showPage(owner);
		this.#number(owner);
	}

	/** Remove a control with all those in it. */
	remove(name: string): void {
		this.#take(this.#find(name));
	}

	/** Move a control into the frame or page named `parent`, or onto the form when that is null. */
	move(name: string, parent: string | null): void {
		const place = this.#find(name);
		const target = parent === null ? this.#tree : (this.#find(parent).site.parent ?? invalid(`${parent} cannot hold controls`));
		if (siteClass(place.site) === PAGE_CLASS || target.pages) invalid('A page stays in its MultiPage, which holds nothing else');
		if (place.site.parent && (target === place.site.parent || this.#depth(target, place.site.parent) >= 0)) invalid(`${name} cannot move into itself`);
		if (target === place.owner) return;
		this.#take(place);
		const levels = (parent_?: FormParent): number => (parent_ ? 1 + Math.max(0, ...parent_.sites.map((site) => levels(site.parent))) : 0);
		if (this.#depth(target) + levels(place.site.parent) >= MAX_NESTING) invalid('Frames are nested too deep');
		if (siteClass(place.site) >= 0x8000) moveClass(place.owner, target, place.site);
		place.site.values.set('tabIndex', target.sites.length);
		target.sites.push(place.site);
		this.#number(target);
	}
}
const readSiteFlag = (site: FormSite, role: 'default' | 'cancel'): boolean => (((site.values.get('flags') as number | undefined) ?? SITE_DEFAULT) & (role === 'default' ? 4 : 8)) !== 0;

// ---- Forms in a project ----

function findForm(project: VbaProject, name: string): VbaModule {
	const module = project.modules.find((item) => same(item.name, name));
	return module?.kind === 'designer' ? module : invalid(`The project has no form named ${name}`);
}
function setCodePage(tree: FormParent, codePage: number): void {
	tree.codePage = codePage;
	for (const { parent } of tree.sites) if (parent) setCodePage(parent, codePage);
}
function open(project: VbaProject, module: VbaModule): { editor: VbaFormEditor; tree: FormParent; frame: FormFrame } {
	const stream = project.preserved.find(({ path, data }) => data && path.length === 2 && same(path[0]!, module.streamName) && same(path[1]!, FRAME_STREAM))?.data;
	const tree = readFormTree(project.preserved, [module.streamName]);
	setCodePage(tree, project.info.codePage);
	tree.extra = tree.extra.filter(({ path }) => !(path.length === 1 && same(path[0]!, FRAME_STREAM)));
	const frame = readFrame(stream ?? new Uint8Array(0), project.info.codePage, module.name);
	return { editor: new VbaFormEditor(module.name, tree, frame), tree, frame };
}
function save(project: VbaProject, module: VbaModule, tree: FormParent, frame: FormFrame): void {
	countChange(frame);
	tree.values.set('cookie', (((tree.values.get('cookie') as number | undefined) ?? 0) + 1) >>> 0);
	const uses = (parent: FormParent): boolean => parent.sites.some((site) => (site.parent ? uses(site.parent) : siteClass(site) >= 0x8000 && libraryClass(parent, site) === 'RefEdit'));
	if (uses(tree)) needControlLibrary(project, controlClass('RefEdit.Ctrl')!.library);
	const { streamName } = module;
	const root = project.preserved.find(({ path }) => path.length === 1 && same(path[0]!, streamName)) ?? { path: [streamName] };
	const window = { path: [streamName, FRAME_STREAM], data: writeFrame(frame, project.info.codePage, module.name) };
	project.preserved = [...project.preserved.filter(({ path }) => !same(path[0]!, streamName)), root, window, ...writeFormTree(tree, [streamName])];
}

/** Read a form with its controls. Undefined when the project has no such form. */
export function readVbaForm(project: VbaProject, name: string): VbaForm | undefined {
	const module = project.modules.find((item) => same(item.name, name));
	return module?.kind === 'designer' ? open(project, module).editor.form : undefined;
}

/** Change a form. Nothing changes when `change` throws. */
export function editVbaForm(project: VbaProject, name: string, change: (form: VbaFormEditor) => void): void {
	const module = findForm(project, name);
	const { editor, tree, frame } = open(project, module);
	change(editor);
	save(project, module, tree, frame);
}

const FORMS_PACKAGE = '{AC9F2F90-E877-11CE-9F68-00AA00574A4F}';

function needForms(project: VbaProject): void {
	if (!project.packages.some((item) => same(item, FORMS_PACKAGE))) project.packages.push(FORMS_PACKAGE);
	needControlLibrary(project);
}

/** Add a form to a project, with the package and the reference that forms need. */
export function createVbaForm(project: VbaProject, form: VbaNewForm): VbaModule {
	const { name, controls = [], code = '', ...change } = form;
	if (typeof name !== 'string' || !NAME.test(name) || name.length > 31) invalid(`${JSON.stringify(name)} is not a name for a form`);
	if (project.modules.some((item) => same(item.name, name) || same(item.streamName, name)) || same(project.info.name, name) || project.preserved.some(({ path }) => same(path[0]!, name)))
		throw new VbaError('invalid-model', `The project already has something named ${name}`);
	const body = code.replace(/\r\n|\r|\n/g, '\r\n');
	const base = `0${randomVbaProjectId()}${randomVbaProjectId()}`;
	const module: VbaModule = {
		name, streamName: name, kind: 'designer', docString: '', helpContext: 0, readOnly: false, private: true,
		source: vbaModuleHeader('designer', name, base) + (body && !body.endsWith('\r\n') ? `${body}\r\n` : body),
	};
	const tree = newParent([0, 0]);
	const frame = newFrame(name);
	const editor = new VbaFormEditor(name, tree, frame);
	editor.set({ width: 229, height: 151, ...change });
	for (const control of controls) editor.add(control);
	save(project, module, tree, frame);
	project.modules.push(module);
	needForms(project);
	return module;
}

