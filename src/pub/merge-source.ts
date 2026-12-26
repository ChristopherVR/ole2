/**
 * What a publication knows about the list it is merged with: where the list
 * is, its columns, and which records to take. The list itself is never opened.
 * Text shows a column through a field, a picture through a number.
 *
 * @module pub/merge-source
 */

import { objectType, PO, type PubObject } from './contents.js';
import { entryOf, nextHandle, putObjects, removeObjects, setFields } from './edit-shapes.js';
import { replaceStoryText, stored } from './edit-text.js';
import { FT, fieldOf, joinBytes, longField, numberOf, PubFormatError, textField, textOf, trueField, u16, u32, utf16Of, viewOf, withField, wordField, type PubField } from './fields.js';
import type { PubQuill } from './quill.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { fieldToken, isLink, readTokens, tokenKind, tokenText, TOKEN_KIND, writeTokens, type QuillToken } from './tokens.js';

const SOURCE = { path: 1, table: 2, connection: 3, active: 4, shown: 6, columns: 7, filters: 8, sort: 9, contacts: 0x0b, pictures: 0x0d, folders: 0x11, kind: 0x12 } as const;
/** The document says here that empty lines are kept. */
const SUPPRESS_BLANK_LINES = 0x1a;
const KINDS = { mail: 2, catalog: 3 } as const;
const MAX_FIELDS = 255;
const MAX_NAME = 255;
/** Publisher cuts longer connection strings off. */
const MAX_CONNECTION = 510;

export type PubMergeKind = keyof typeof KINDS;
export interface PubMergeColumn {
	readonly name: string;
	/** A column of `picture` holds the path of a picture. */
	readonly type: 'text' | 'picture';
}
const COMPARISONS = ['equal', 'notEqual', 'lessThan', 'greaterThan', 'lessThanOrEqual', 'greaterThanOrEqual', 'isBlank', 'isNotBlank', 'contains', 'notContains'] as const;
export type PubMergeComparison = (typeof COMPARISONS)[number];
export interface PubMergeFilter {
	/** Name of a column. */
	readonly column: string;
	readonly comparison: PubMergeComparison;
	readonly value: string;
	/** How the filter goes together with the next one. `and` binds closer than `or`. */
	readonly conjunction: 'and' | 'or';
}
export interface PubMergeSort {
	readonly column: string;
	readonly descending: boolean;
}
export interface PubMailMerge {
	/** `mail` makes a copy of the publication for each record, `catalog` repeats an area of a page. */
	readonly kind: PubMergeKind;
	/** File that holds the list. */
	readonly path: string;
	readonly table?: string;
	/** How Publisher connects to the list. */
	readonly connection?: string;
	readonly columns: readonly PubMergeColumn[];
	/** Columns by the names Publisher gives the parts of an address, such as `First Name`. */
	readonly contactFields: Readonly<Record<string, string>>;
	readonly filters: readonly PubMergeFilter[];
	readonly sort: readonly PubMergeSort[];
	/** Paragraphs that hold nothing but empty fields are left out. */
	readonly suppressBlankLines: boolean;
}
export interface PubMailMergeChange extends Partial<Omit<PubMailMerge, 'columns' | 'contactFields' | 'filters' | 'sort' | 'table' | 'connection'>> {
	readonly table?: string | null;
	readonly connection?: string | null;
	/** Names, or names with a type. Columns that the publication shows must stay. */
	readonly columns?: readonly (string | { readonly name: string; readonly type?: PubMergeColumn['type'] })[];
	readonly filters?: readonly { readonly column: string; readonly comparison: PubMergeComparison; readonly value?: string; readonly conjunction?: 'and' | 'or' }[];
	readonly sort?: readonly { readonly column: string; readonly descending?: boolean }[];
}

function sourceOf(session: PubSession): PubObject | undefined {
	for (const object of session.contents.objects.values()) if (objectType(object) === PO.mergeSource) return object;
	return undefined;
}
const itemsOf = (session: PubSession, handle: number | undefined): readonly PubField[] =>
	handle === undefined || !session.contents.objects.has(handle) ? [] : (fieldOf(session.object(handle).fields, 2)?.fields ?? []);

/** Columns in the order that fields and pictures count them. */
export function mergeColumns(session: PubSession): readonly PubMergeColumn[] {
	const fields = sourceOf(session)?.fields;
	const pictures = itemsOf(session, numberOf(fields, SOURCE.pictures));
	return itemsOf(session, numberOf(fields, SOURCE.columns)).map((item, i) =>
		Object.freeze({ name: textOf(item.fields, 2) ?? '', type: fieldOf(pictures[i]?.fields, 1) ? 'picture' : 'text' }),
	);
}

/** Records that start with their own size: a number, a size and the data. */
function* properties(data: Uint8Array): Generator<{ readonly id: number; readonly data: Uint8Array }> {
	const view = viewOf(data);
	for (let at = 0; at < data.length; ) {
		if (at + 4 > data.length) throw new PubFormatError('Invalid list of merge fields');
		const size = view.getUint16(at + 2, true);
		if (at + 4 + size > data.length) throw new PubFormatError('Invalid list of merge fields');
		yield { id: view.getUint16(at, true), data: data.subarray(at + 4, at + 4 + size) };
		at += 4 + size;
	}
}
const CONTACT = { list: 0x16, end: 0, used: 1, name: 3, column: 4 } as const;
/** A count and a second list of properties; each entry ends with an empty one. */
function readContacts(data: Uint8Array | undefined, columns: readonly PubMergeColumn[]): Record<string, string> {
	const found: Record<string, string> = {};
	for (const list of data ? properties(data) : []) {
		if (list.id !== CONTACT.list) continue;
		let name = '';
		let used = false;
		let column = 0;
		for (const item of entries(list.data)) {
			if (item.id === CONTACT.used) used = item.data.length >= 4 && viewOf(item.data).getUint32(0, true) === 1;
			else if (item.id === CONTACT.name) name = utf16Of(item.data).replace(/\0.*$/su, '');
			else if (item.id === CONTACT.column) {
				column = item.data.length >= 4 ? viewOf(item.data).getUint32(0, true) : 0;
			} else if (item.id === CONTACT.end) {
				if (used && name && columns[column]) found[name] = columns[column].name;
				[name, used, column] = ['', false, 0];
			}
		}
	}
	return found;
}
/** Eight bytes with the number of entries, then a property that holds them. */
function* entries(data: Uint8Array): Generator<{ readonly id: number; readonly data: Uint8Array }> {
	for (const list of properties(data)) if (list.id === 1) yield* properties(list.data);
}

function readFilters(data: Uint8Array | undefined, columns: readonly PubMergeColumn[]): PubMergeFilter[] {
	const filters: PubMergeFilter[] = [];
	if (!data) return filters;
	const view = viewOf(data);
	for (let at = 0; at < data.length; ) {
		const size = at + 16 <= data.length ? view.getUint32(at, true) : 0;
		if (size < 16 || at + size > data.length) throw new PubFormatError('Invalid merge filter');
		const column = columns[view.getUint32(at + 4, true)];
		const comparison = COMPARISONS[view.getUint32(at + 8, true)];
		if (column && comparison)
			filters.push(Object.freeze({ column: column.name, comparison, conjunction: view.getUint32(at + 12, true) ? 'or' : 'and', value: utf16Of(data.subarray(at + 16, at + size)).replace(/\0.*$/su, '') }));
		at += size;
	}
	return filters;
}
function readSort(data: Uint8Array | undefined, columns: readonly PubMergeColumn[]): PubMergeSort[] {
	const sort: PubMergeSort[] = [];
	const view = data && viewOf(data);
	for (let at = 0; view && at + 8 <= view.byteLength; at += 8) {
		const column = columns[view.getUint32(at, true)];
		if (column) sort.push(Object.freeze({ column: column.name, descending: view.getUint32(at + 4, true) !== 0 }));
	}
	return sort;
}

export function readMailMerge(session: PubSession): PubMailMerge | undefined {
	const fields = sourceOf(session)?.fields;
	const path = textOf(fields, SOURCE.path);
	if (!fields || path === undefined) return undefined;
	const columns = mergeColumns(session);
	const [table, connection] = [textOf(fields, SOURCE.table), textOf(fields, SOURCE.connection)];
	return Object.freeze({
		kind: numberOf(fields, SOURCE.kind) === KINDS.catalog ? 'catalog' : 'mail',
		path,
		...(table ? { table } : {}),
		...(connection ? { connection } : {}),
		columns: Object.freeze(columns),
		contactFields: Object.freeze(readContacts(fieldOf(fields, SOURCE.contacts)?.data, columns)),
		filters: Object.freeze(readFilters(fieldOf(fields, SOURCE.filters)?.data, columns)),
		sort: Object.freeze(readSort(fieldOf(fields, SOURCE.sort)?.data, columns)),
		suppressBlankLines: fieldOf(session.document.fields, SUPPRESS_BLANK_LINES) !== undefined,
	});
}

function checkedText(value: unknown, what: string, most: number): string {
	if (typeof value !== 'string' || !value || value.length > most || /\p{Cc}|\p{Cs}/u.test(value)) refusePub(`${what} must be text of 1 to ${most} characters`);
	return value;
}
const text16 = (value: string): Uint8Array => stored(`${value}\0`).subarray(2);
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
export function columnIndex(columns: readonly PubMergeColumn[], name: unknown): number {
	const index = typeof name === 'string' ? columns.findIndex((column) => same(column.name, name)) : -1;
	if (index < 0) refusePub(`The merge list has no column named ${String(name)}`);
	return index;
}

/** Describe the list, change the description, or take it away with `null`. */
export function setMailMerge(session: PubSession, change: PubMailMergeChange | null): void {
	const source = sourceOf(session);
	if (!source) refusePub('The publication has no place for a merge list');
	const old = readMailMerge(session);
	if (change === null) {
		if (old && usedColumns(session).size) refusePub('The publication still has merge fields; remove them or merge first');
		return dropSource(session, source.handle);
	}
	if (typeof change !== 'object') refusePub('A merge list must be an object or null');
	const { kind = old?.kind ?? 'mail', path = old?.path, suppressBlankLines } = change;
	if (!Object.hasOwn(KINDS, kind)) refusePub('Unknown kind of merge');
	if (suppressBlankLines !== undefined && typeof suppressBlankLines !== 'boolean') refusePub('suppressBlankLines must be true or false');
	const before = old?.columns ?? [];
	const columns = change.columns ? checkedColumns(change.columns) : before;
	if (!columns.length) refusePub('A merge list needs columns');
	let fields: PubField[] = [...(source.fields ?? [])];
	const put = (id: number, field: PubField | undefined): void => void (fields = withField(fields, id, field));
	const label = (id: number, value: string | null | undefined, what: string, most: number): void => {
		if (value !== undefined) put(id, value === null ? undefined : textField(id, `${checkedText(value, what, most)}\0`));
	};
	label(SOURCE.path, path ?? refusePub('A merge list needs the path of its file'), 'The path of a merge list', 1024);
	label(SOURCE.table, change.table, 'The table of a merge list', MAX_NAME);
	label(SOURCE.connection, change.connection, 'The connection of a merge list', MAX_CONNECTION);
	for (const id of [SOURCE.active, SOURCE.shown]) if (!fieldOf(fields, id)) put(id, longField(id, 1));
	put(SOURCE.kind, longField(SOURCE.kind, KINDS[kind]));
	const filters = change.filters ?? (change.columns ? old?.filters : undefined);
	if (filters) put(SOURCE.filters, filters.length ? { id: SOURCE.filters, type: FT.blob, data: filterData(filters, columns) } : undefined);
	const sort = change.sort ?? (change.columns ? old?.sort : undefined);
	if (sort) put(SOURCE.sort, sort.length ? { id: SOURCE.sort, type: FT.blob, data: sortData(sort, columns) } : undefined);
	if (change.columns) {
		renumber(session, before, columns);
		// Publisher finds these again when it opens the list.
		put(SOURCE.contacts, undefined);
	}
	setFields(session, source.handle, () => fields);
	if (change.columns || !old) writeColumns(session, source.handle, columns);
	if (suppressBlankLines !== undefined)
		setFields(session, session.document.handle, (list) => withField(list, SUPPRESS_BLANK_LINES, suppressBlankLines ? trueField(SUPPRESS_BLANK_LINES) : undefined));
}
function checkedColumns(columns: NonNullable<PubMailMergeChange['columns']>): PubMergeColumn[] {
	if (!Array.isArray(columns) || columns.length > MAX_FIELDS) refusePub(`A merge list has at most ${MAX_FIELDS} columns`);
	const next = columns.map((column): PubMergeColumn => {
		const { name, type = 'text' } = typeof column === 'string' ? { name: column } : column;
		if (type !== 'text' && type !== 'picture') refusePub('A merge column holds text or pictures');
		return { name: checkedText(name, 'The name of a merge column', MAX_NAME), type };
	});
	if (new Set(next.map(({ name }) => name.toLowerCase())).size !== next.length) refusePub('Two merge columns have the same name');
	return next;
}
function filterData(filters: NonNullable<PubMailMergeChange['filters']>, columns: readonly PubMergeColumn[]): Uint8Array {
	return joinBytes(
		filters.map(({ column, comparison, value = '', conjunction = 'and' }) => {
			const number = COMPARISONS.indexOf(comparison);
			if (number < 0) refusePub('Unknown comparison');
			if (conjunction !== 'and' && conjunction !== 'or') refusePub('Filters are joined by and or or');
			if (typeof value !== 'string' || value.length > MAX_NAME || /\p{Cc}/u.test(value)) refusePub(`The value of a filter has at most ${MAX_NAME} characters`);
			const data = text16(value);
			return joinBytes([u32(16 + data.length), u32(columnIndex(columns, column)), u32(number), u32(conjunction === 'or' ? 1 : 0), data]);
		}),
	);
}
const MAX_SORT = 3;
function sortData(sort: NonNullable<PubMailMergeChange['sort']>, columns: readonly PubMergeColumn[]): Uint8Array {
	if (sort.length > MAX_SORT) refusePub(`Publisher sorts by at most ${MAX_SORT} columns`);
	return joinBytes(sort.flatMap(({ column, descending = false }) => [u32(columnIndex(columns, column)), u32(descending ? 1 : 0)]));
}
/** The two lists that name the columns and mark those with pictures. */
function writeColumns(session: PubSession, source: number, columns: readonly PubMergeColumn[]): void {
	const names = columns.map(({ name }): PubField => ({ id: 0, type: FT.struct, fields: [wordField(1, 0), textField(2, `${name}\0`)] }));
	const last = columns.map(({ type }) => type).lastIndexOf('picture');
	const marks = columns.slice(0, last + 1).map(({ type }): PubField => (type === 'picture' ? { id: 0, type: FT.struct, fields: [trueField(1)] } : { id: 0, type: FT.empty, data: new Uint8Array() }));
	const lists = [
		{ id: SOURCE.columns, type: PO.mergeColumns, revision: 1, fields: [longField(1, columns.length), { id: 2, type: FT.array, fields: names }] },
		{ id: SOURCE.pictures, type: PO.mergePictures, revision: 17, fields: [wordField(1, columns.length), ...(marks.length ? [{ id: 2, type: FT.array, fields: marks }] : [])] },
	];
	for (const { id, type, revision, fields } of lists) {
		const known = numberOf(session.fields(source), id);
		if (known !== undefined && session.contents.objects.has(known)) {
			setFields(session, known, () => fields);
			continue;
		}
		const handle = nextHandle(session);
		putObjects(session, [{ handle, entry: entryOf(type, source, 258, revision, true), fields }]);
		setFields(session, source, (list) => withField(list, id, longField(id, handle, FT.own)));
	}
	const { entry, ...rest } = session.object(source);
	putObjects(session, [{ ...rest, entry: withField(entry, REVISION, wordField(REVISION, 17)) }]);
}
/** Field of a directory entry: the version of Publisher that knows what the object holds. */
const REVISION = 0x0b;
/** Forget the list, as Publisher does in a merged publication. */
export function dropSource(session: PubSession, handle = sourceOf(session)?.handle): void {
	if (handle === undefined) return;
	const lists = [SOURCE.columns, SOURCE.pictures].flatMap((id) => numberOf(session.fields(handle), id) ?? []).filter((list) => session.contents.objects.has(list));
	setFields(session, handle, () => []);
	removeObjects(session, lists);
	const { entry, ...rest } = session.object(handle);
	putObjects(session, [{ ...rest, entry: withField(entry, REVISION, undefined) }]);
}

/** Column that a field of a text shows. The first one is stored as an empty string. */
export const tokenColumn = (token: QuillToken): number | undefined =>
	!isLink(token) && tokenKind(token) === TOKEN_KIND.merge ? (tokenText(token) || '\0').charCodeAt(0) : undefined;
const columnValue = (index: number): Uint8Array => stored(index ? String.fromCharCode(index) : '');
/** What the text of a field reads until the publication is merged. */
export const fieldLabel = (name: string): string => `«${name}»`;

/** Put a field for a column at a position of a story. */
export function insertMergeField(session: PubSession, story: number, at: number, name: string): void {
	const columns = mergeColumns(session);
	const index = columnIndex(columns, name);
	const label = fieldLabel(columns[index]!.name);
	const next = replaceStoryText(session.quill, story, { start: at, end: at }, label);
	const table = readTokens(next, story);
	const token: QuillToken = { start: at, length: label.length, fields: fieldToken(TOKEN_KIND.merge, label.length), extra: [], value: columnValue(index) };
	const tokens = [...(table?.tokens ?? []), token].sort((a, b) => a.start - b.start || a.length - b.length);
	session.quill = writeTokens(next, story, { flags: table?.flags ?? 0x1ffff, strings: table?.strings, tokens });
}

const eachStory = (quill: PubQuill): number[] => quill.stories.map((_story, i) => i);
function usedColumns(session: PubSession): Set<number> {
	const used = new Set<number>();
	for (const story of eachStory(session.quill))
		for (const token of readTokens(session.quill, story)?.tokens ?? []) {
			const column = tokenColumn(token);
			if (column !== undefined) used.add(column);
		}
	for (const object of session.contents.objects.values()) {
		const column = objectType(object) === PO.shape ? numberOf(object.fields, SHAPE.mergeColumn) : undefined;
		if (column) used.add(column - 1);
	}
	return used;
}
/** Fields go on showing the columns they showed, which may have moved. */
function renumber(session: PubSession, before: readonly PubMergeColumn[], after: readonly PubMergeColumn[]): void {
	const places = new Map<number, number>();
	for (const column of usedColumns(session)) {
		const name = before[column]?.name;
		const index = name === undefined ? -1 : after.findIndex((item) => same(item.name, name));
		if (index < 0) refusePub(`The publication still shows the merge column ${name ?? column + 1}`);
		places.set(column, index);
	}
	for (const story of eachStory(session.quill)) {
		const table = readTokens(session.quill, story);
		if (!table?.tokens.some((token) => tokenColumn(token) !== undefined)) continue;
		const tokens = table.tokens.map((token) => {
			const column = tokenColumn(token);
			return column === undefined ? token : { ...token, value: columnValue(places.get(column)!) };
		});
		session.quill = writeTokens(session.quill, story, { ...table, tokens });
	}
	for (const { handle, fields, entry } of [...session.contents.objects.values()]) {
		const column = objectType({ handle, entry }) === PO.shape ? numberOf(fields, SHAPE.mergeColumn) : undefined;
		if (column) setFields(session, handle, (list) => withField(list, SHAPE.mergeColumn, longField(SHAPE.mergeColumn, places.get(column - 1)! + 1)));
	}
}
