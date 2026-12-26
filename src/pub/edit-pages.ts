/**
 * Adding and removing pages, their size and their backgrounds.
 *
 * @module pub/edit-pages
 */

import { forgetShapes, newShapeId } from '../ppt/edit/drawing-ids.js';
import { releasePictures } from '../ppt/edit/pictures.js';
import { atom, container } from '../ppt/edit/record-node.js';
import { setProps } from '../ppt/edit/shape-props.js';
import { childHandles, objectType, PO, withChildren, type PubObject } from './contents.js';
import { copyPage, copyPages } from './edit-copy.js';
import { areaToGroup } from './merge-area.js';
import { deleteShape, drawingSheet, dropUnusedPictures, entryOf, nextHandle, ownedObjects, putObjects, removeObjects, reowned, setFields } from './edit-shapes.js';
import { ART, BACKGROUND_DRAWING, clientRecord, type ArtNode } from './escher.js';
import { fieldOf, FT, joinBytes, longField, numberOf, structField, textField, textOf, u16, u32, withField, wordField, type PubField } from './fields.js';
import { withoutLayout } from './layout.js';
import { guidePlaces, GUIDES } from './layout-guides.js';
import { refusePub } from './refusal.js';
import { DOC, PAGE, PAGE_ROLE, type PageRecord, type PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

/** Field of the page settings that holds the name. */
export const PAGE_NAME = 1;

const applied = (fields: readonly PubField[], changes: readonly PubField[]): readonly PubField[] =>
	changes.reduce((list, field) => withField(list, field.id, field), fields);
const without = (fields: readonly PubField[], ids: readonly number[]): readonly PubField[] => ids.reduce((list, id) => withField(list, id, undefined), fields);
const placeField = (kind: number, index: number): PubField => ({ id: PAGE.place, type: FT.pair, data: joinBytes([u32(kind), u32(index)]) });

/** Copy a page object with the settings it owns, but nothing that is on the page. */
function emptyCopy(session: PubSession, source: PageRecord, changes: readonly PubField[]): number {
	const handle = nextHandle(session);
	const settings = [PAGE.web, PAGE.form, PAGE.guides].flatMap((id) => {
		const own = numberOf(source.fields, id);
		return own === undefined ? [] : [{ id, own }];
	});
	if (settings.length < (source.kind === 'master' ? 3 : 2)) refusePub('The page has no settings to copy');
	const links = settings.map(({ id }, i) => longField(id, handle + 1 + i, FT.own));
	// What else the page owns, such as the options of a wizard, belongs to it alone.
	const owned = source.fields.filter((field) => field.type === FT.own).map((field) => field.id);
	const fields = without(source.fields, [PAGE.count, PAGE.shapes, PAGE.ignoreMaster, PAGE.background, ...owned]);
	putObjects(session, [
		{ handle, entry: session.object(source.handle).entry, fields: applied(fields, [...links, ...changes]) },
		...settings.map(({ id, own }, i): PubObject => {
			const copy = reowned(session.object(own), handle);
			const kept = session.fields(own);
			return { handle: handle + 1 + i, entry: copy.entry, fields: id === PAGE.web ? withField(kept, PAGE_NAME, undefined) : kept };
		}),
	]);
	return handle;
}
/** A counter keeps the size it is stored in. */
const counted = (fields: readonly PubField[], id: number, value: number): PubField =>
	(fieldOf(fields, id)?.data?.length === 2 ? wordField : longField)(id, value);
/** Put pages into the list behind another one and count them. */
function listPages(session: PubSession, after: number, added: readonly number[], counter: number): void {
	setFields(session, session.document.handle, (list) => {
		const pages = childHandles(list, DOC.pages);
		pages.splice(pages.indexOf(after) + 1, 0, ...added);
		const count = numberOf(list, counter) ?? 0;
		return withField(withChildren(list, pages, 1, DOC.pages), counter, counted(list, counter, count + added.length));
	});
}

/** Add an empty page behind another one, with the same master. */
export function addPage(session: PubSession, after: number, masterId: number | undefined): number {
	const source = session.publicationPage(after);
	const count = numberOf(session.fields(session.document.handle), DOC.pageCount) ?? 0;
	const handle = emptyCopy(session, source, [placeField(2, count), ...(masterId === undefined ? [] : [longField(PAGE.master, wholeMaster(session, masterId)[0]!, FT.link)])]);
	listPages(session, after, [handle], DOC.pageCount);
	return handle;
}
/** Copy pages with everything on them, and put the copies behind another page. Text that runs over the pages runs over the copies too. */
export function duplicatePages(session: PubSession, pages: readonly number[], after: number): number[] {
	const count = numberOf(session.fields(session.document.handle), DOC.pageCount) ?? 0;
	const copies = copyPages(session, pages);
	for (const copy of copies) areaToGroup(session, copy);
	copies.forEach((copy, i) => {
		setFields(session, copy, (fields) => withField(fields, PAGE.place, placeField(2, count + i)));
		const web = numberOf(session.fields(copy), PAGE.web);
		if (web !== undefined) setFields(session, web, (fields) => withField(fields, PAGE_NAME, undefined));
	});
	listPages(session, after, copies, DOC.pageCount);
	return copies;
}
/** Copy a page with everything on it and put the copy behind it. */
export function duplicatePage(session: PubSession, handle: number): number {
	const { kind } = session.page(handle);
	if (kind === 'other') refusePub('The page cannot be copied');
	if (kind === 'page') return duplicatePages(session, [handle], handle)[0]!;
	const halves = wholeMaster(session, handle);
	const letter = freeLetter(session);
	const copies = halves.map((half) => copyPage(session, half));
	for (const copy of copies) setFields(session, copy, (fields) => applied(fields, masterNames(letter, `Master Page ${letter}`)));
	listPages(session, halves.at(-1)!, copies, DOC.masterCount);
	return copies[0]!;
}
/** Give a page another place among the pages. */
export function movePage(session: PubSession, handle: number, index: number): void {
	session.publicationPage(handle);
	const own = session.pages.filter((page) => page.kind === 'page').map((page) => page.handle);
	if (!Number.isInteger(index) || index < 0 || index >= own.length) refusePub('Page position is outside the publication');
	const order = own.filter((page) => page !== handle);
	order.splice(index, 0, handle);
	setFields(session, session.document.handle, (fields) => {
		let next = 0;
		return withChildren(fields, childHandles(fields, DOC.pages).map((page) => (own.includes(page) ? order[next++]! : page)), 1, DOC.pages);
	});
}
export function deletePage(session: PubSession, handle: number): void {
	const { kind } = session.page(handle);
	if (kind === 'other') refusePub('The page cannot be deleted');
	if (kind === 'page' && session.pages.filter((item) => item.kind === 'page').length < 2) refusePub('A publication needs at least one page');
	const gone = kind === 'master' ? wholeMaster(session, handle) : [handle];
	if (kind === 'master') {
		const first = session.pages.find((page) => page.kind === 'master' && !gone.includes(page.handle));
		if (!first) refusePub('A publication needs at least one master page');
		for (const page of session.pages)
			if (gone.includes(numberOf(page.fields, PAGE.master) ?? -1))
				setFields(session, page.handle, (fields) => withField(fields, PAGE.master, longField(PAGE.master, first.handle, FT.link)));
	}
	for (const page of gone) {
		deleteBackground(session, page);
		for (const shape of session.shapesOf(page)) deleteShape(session, shape.handle);
	}
	setFields(session, session.document.handle, (fields) => {
		const list = withChildren(fields, childHandles(fields, DOC.pages).filter((item) => !gone.includes(item)), 1, DOC.pages);
		const count = numberOf(fields, DOC.masterCount);
		if (kind === 'page' || count === undefined) return list;
		return withField(list, DOC.masterCount, counted(fields, DOC.masterCount, Math.max(1, count - gone.length)));
	});
	for (const page of gone) removeObjects(session, ownedObjects(session, page));
}

export const isMasterHalf = (page: PageRecord): boolean => page.kind === 'master' && [PAGE_ROLE.left, PAGE_ROLE.right].some((role) => role === roleOf(page));
const roleOf = (page: PageRecord): number => numberOf(page.fields, PAGE.role) ?? PAGE_ROLE.master;
/** A master page, or both halves of a two-page master. */
export function wholeMaster(session: PubSession, handle: number): number[] {
	const masters = session.pages.filter((page) => page.kind === 'master');
	const at = masters.findIndex((page) => page.handle === handle);
	if (at < 0) refusePub('The publication has no master page with this id');
	const role = roleOf(masters[at]!);
	if (role !== PAGE_ROLE.left && role !== PAGE_ROLE.right) return [handle];
	const pair = role === PAGE_ROLE.left ? masters.slice(at, at + 2) : masters.slice(Math.max(0, at - 1), at + 1);
	if (pair.length !== 2 || roleOf(pair[0]!) !== PAGE_ROLE.left || roleOf(pair[1]!) !== PAGE_ROLE.right) refusePub('The two-page master is incomplete');
	return pair.map((page) => page.handle);
}
const masterNames = (abbreviation: string, name: string): PubField[] => [
	textField(PAGE.abbreviation, `${abbreviation}\0`),
	textField(PAGE.description, `${name}\0`),
];
const lettersInUse = (session: PubSession, except: readonly number[] = []): Set<string | undefined> =>
	new Set(session.pages.filter((page) => page.kind === 'master' && !except.includes(page.handle)).map((page) => textOf(page.fields, PAGE.abbreviation)));
function freeLetter(session: PubSession): string {
	const used = lettersInUse(session);
	const letters = Array.from({ length: 26 }, (_, i) => String.fromCharCode(65 + i));
	return [...letters, ...letters.flatMap((first) => letters.map((second) => first + second))].find((letter) => !used.has(letter)) ?? refusePub('Every abbreviation is in use');
}
function checkLetter(session: PubSession, value: unknown, except: readonly number[] = []): string {
	if (typeof value !== 'string' || !value || value.length > 2 || /[\p{Cc}\s]/u.test(value)) refusePub('An abbreviation has one or two characters');
	if (lettersInUse(session, except).has(value)) refusePub('Another master page has this abbreviation');
	return value;
}
function checkMasterName(value: unknown): string {
	if (typeof value !== 'string' || !value || value.length > 100 || /\p{Cc}/u.test(value)) refusePub('A master page name has 1 to 100 characters');
	return value;
}
export interface PubMasterOptions {
	/** One or two characters; the next free letter by default. */
	readonly abbreviation?: string;
	readonly name?: string;
	/** A left and a right half, for publications with facing pages. */
	readonly twoPages?: boolean;
}
/** Add an empty master page with the layout guides of the first one. */
export function addMaster(session: PubSession, options: PubMasterOptions): number {
	const masters = session.pages.filter((page) => page.kind === 'master');
	const source = masters[0] ?? refusePub('The publication has no master page');
	const letter = options.abbreviation === undefined ? freeLetter(session) : checkLetter(session, options.abbreviation);
	const names = masterNames(letter, checkMasterName(options.name ?? `Master Page ${letter}`));
	const half = session.pageSize.width / 2;
	const point = (id: number, side: number): PubField => {
		const { value } = MIDDLES.find((middle) => middle.field === id)!;
		return structField(id, [longField(1, value + Math.round(side * half)), longField(2, value)]);
	};
	const sides = options.twoPages
		? [{ role: PAGE_ROLE.left, side: -1 }, { role: PAGE_ROLE.right, side: 1 }]
		: [{ role: PAGE_ROLE.master, side: 0 }];
	const added = sides.map(({ role, side }) =>
		emptyCopy(session, source, [...names, longField(PAGE.role, role), point(PAGE.centre, side), point(PAGE.scratchCentre, side)]),
	);
	listPages(session, masters.at(-1)!.handle, added, DOC.masterCount);
	return added[0]!;
}
/** Change what a master page is called, in both halves of a two-page one. */
export function renameMaster(session: PubSession, handle: number, change: { readonly abbreviation?: string; readonly name?: string }): void {
	const halves = wholeMaster(session, handle);
	const fields = [
		...(change.abbreviation === undefined ? [] : [textField(PAGE.abbreviation, `${checkLetter(session, change.abbreviation, halves)}\0`)]),
		...(change.name === undefined ? [] : [textField(PAGE.description, `${checkMasterName(change.name)}\0`)]),
	];
	for (const half of halves) setFields(session, half, (list) => applied(list, fields));
}
/** Show another master page behind a page, also when the page showed none before. */
export function setMaster(session: PubSession, page: number, master: number): void {
	session.publicationPage(page);
	linkMaster(session, page, wholeMaster(session, master)[0]!);
}
/** Let a page show exactly this master page, which may be one half of a pair. */
export function linkMaster(session: PubSession, page: number, master: number): void {
	setFields(session, page, (fields) => withField(withField(fields, PAGE.master, longField(PAGE.master, master, FT.link)), PAGE.ignoreMaster, undefined));
}

/** Smallest and largest side of a page Publisher sets up: 0.1 and 240 inches. */
export const SIDE = { least: 91440, most: 240 * 914400 } as const;
/** The middle of the area a page lies in, in the two coordinate systems of a page. */
export const MIDDLES = [
	{ field: PAGE.centre, value: 22860000 },
	{ field: PAGE.scratchCentre, value: 110185200 },
] as const;
/** Field of the print settings: the sheet lies on its side. */
export const LANDSCAPE = 0x0d;

const sizeField = (id: number, width: number, height: number): PubField => structField(id, [longField(1, width), longField(2, height)]);

/** Change the size of every page. Shapes keep their distance from the page centre. */
export function setPageSize(session: PubSession, width: number, height: number): void {
	for (const side of [width, height]) if (!(side >= SIDE.least && side <= SIDE.most)) refusePub('A page side must be 0.1 to 240 inches');
	const old = session.pageSize;
	if (old.width === width && old.height === height) return;
	setFields(session, session.document.handle, (fields) => withField(fields, DOC.size, sizeField(DOC.size, width, height)));
	const printing = numberOf(session.fields(session.document.handle), DOC.printing);
	if (printing !== undefined && objectType(session.object(printing)) === PO.printing)
		setFields(session, printing, (fields) => withField(fields, LANDSCAPE, width > height ? longField(LANDSCAPE, 1) : undefined));
	for (const page of session.pages) {
		// Halves of a two-page master and the scratch area start at the edge of a page.
		setFields(session, page.handle, (fields) => MIDDLES.reduce((list, { field, value }) => withField(list, field, movedPoint(fieldOf(list, field), value, old, { width, height })), fields));
		const guides = numberOf(page.fields, PAGE.guides);
		if (guides !== undefined) setFields(session, guides, (fields) => movedGuides(fields, width - old.width, height - old.height, sizeField(GUIDES.page, width, height)));
	}
	for (const record of session.backgrounds.values()) placeBackground(record, width, height);
	session.quill = withoutLayout(session.quill);
}
type Size = PubSession['pageSize'];
function movedPoint(point: PubField | undefined, middle: number, old: Size, next: Size): PubField | undefined {
	const moved = point?.fields?.map((side) => {
		const [before, after] = side.id === 1 ? [old.width / 2, next.width / 2] : [old.height / 2, next.height / 2];
		const distance = (numberOf([side], side.id) ?? middle) - middle;
		if (!distance || Math.abs(Math.abs(distance) - before) > 1) return side;
		return longField(side.id, middle + Math.round(distance < 0 ? -after : after), side.type);
	});
	return point && { ...point, ...(moved ? { fields: moved } : {}) };
}
/** The outer guides keep their margins; those in between divide the room evenly again. */
function movedGuides(fields: readonly PubField[], wider: number, higher: number, size: PubField): PubField[] {
	const list = fieldOf(fields, GUIDES.list);
	const columns = numberOf(fields, GUIDES.columns) ?? 0;
	const items = list?.fields ?? [];
	const spaced = (guides: readonly PubField[], by: number, half: number): PubField[] => {
		const first = numberOf(guides[0]?.fields, GUIDES.position) ?? 0;
		const last = (numberOf(guides.at(-1)?.fields, GUIDES.position) ?? 0) + by;
		const places = guidePlaces(first, last, guides.length - 1, half);
		return guides.map((guide, i) => ({ ...guide, fields: withField(guide.fields ?? [], GUIDES.position, longField(GUIDES.position, places[i]!)) }));
	};
	const moved = [
		...spaced(items.slice(0, columns), wider, numberOf(fields, GUIDES.columnGap) ?? 0),
		...spaced(items.slice(columns), higher, numberOf(fields, GUIDES.rowGap) ?? 0),
	];
	return withField(list ? withField(fields, GUIDES.list, { ...list, fields: moved }) : fields, GUIDES.page, size);
}

/** Properties of a background that Publisher keeps in a second record. */
const BACKGROUND_EXTRA: readonly (readonly [number, number])[] = [[0x1bf, 0x600000], [0x1ff, 0x400040], [0x8ff, 0x10000]];
const BACKGROUND_LOOK: ReadonlyMap<number, number> = new Map([[0x7f, 0x1ff01ff], [0x1bf, 0x1f001c], [0x1ff, 0xc0000]]);

function placeBackground(record: ArtNode, width: number, height: number): void {
	const at = record.children!.findIndex((node) => node.type === ART.anchor);
	const sides = [-width / 2, -height / 2, width / 2, height / 2];
	record.children![at] = clientRecord(ART.anchor, sides.map((side, i) => longField(i + 1, Math.round(side))));
}
/** The background of a page or master page, made when there is none. */
export function ensureBackground(session: PubSession, page: number): ArtNode {
	if (session.page(page).kind === 'other') refusePub('The page cannot have a background');
	const old = session.backgroundOf(page);
	if (old) return old;
	const canvas = session.canvasOf(BACKGROUND_DRAWING);
	const handle = nextHandle(session);
	const pair = { type: FT.pair, data: new Uint8Array(8) };
	putObjects(session, [
		{
			handle,
			entry: entryOf(PO.shape, page, 0x102, 22),
			fields: [wordField(SHAPE.wrap, 0x103, FT.short), { id: 0x0c, ...pair }, { id: 0x0d, ...pair }, longField(SHAPE.orientation, 0), longField(0xb7, 0)],
		},
	]);
	setFields(session, page, (fields) => withField(fields, PAGE.background, longField(PAGE.background, handle, FT.own)));
	const id = newShapeId(session.store.document, drawingSheet(session, BACKGROUND_DRAWING));
	const extra = joinBytes(BACKGROUND_EXTRA.flatMap(([property, value]) => [u16(property), u32(value)]));
	const record = container(ART.shape, [
		{ version: 2, instance: 1, type: ART.info, data: joinBytes([u32(id), u32(0xa00)]) },
		atom(ART.properties, new Uint8Array(), 0, 3),
		atom(ART.tertiary, extra, BACKGROUND_EXTRA.length, 3),
		clientRecord(ART.anchor, []),
		clientRecord(ART.data, [longField(1, handle, FT.link)]),
	]);
	setProps(record, BACKGROUND_LOOK);
	const { width, height } = session.pageSize;
	placeBackground(record, width, height);
	canvas.children!.push(record);
	return record;
}
export function deleteBackground(session: PubSession, page: number): void {
	const record = session.backgroundOf(page);
	if (!record) return;
	const handle = numberOf(session.fields(page), PAGE.background)!;
	const canvas = session.canvasOf(BACKGROUND_DRAWING);
	releasePictures(session.store.document, [record]);
	canvas.children = canvas.children!.filter((node) => node !== record);
	forgetShapes(session.store.document, drawingSheet(session, BACKGROUND_DRAWING), 1);
	setFields(session, page, (fields) => withField(fields, PAGE.background, undefined));
	removeObjects(session, ownedObjects(session, handle));
	dropUnusedPictures(session);
}
