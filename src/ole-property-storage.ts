/**
 * Property sets that are a storage: the properties are in its stream
 * `CONTENTS`, and values that are a stream or storage are elements next to it.
 * A set is read and edited as one.
 *
 * Reference: [MS-OLEPS] 2.22 to 2.24
 *
 * @module ole-property-storage
 */
import { createEntry, deleteEntry, replaceStream, writeMetadata } from './cfb-access/edits.js';
import { openInPlace } from './cfb-in-place.js';
import { referencedElement } from './ole-property-codec.js';
import { createOlePropertySetStream, editSets, PROPERTY_SET_CONTENTS, readOlePropertySets } from './ole-property-sets.js';
import {
	FMTID_DOCUMENT_SUMMARY_INFORMATION, FMTID_SUMMARY_INFORMATION, FMTID_USER_DEFINED_PROPERTIES, formatGuid, OlePropertyError, parseGuid,
	type OlePropertyEdit, type OlePropertyEditFailure, type OlePropertyEditOptions, type OlePropertyReadOptions, type OlePropertySetStream, type OlePropertyValue,
} from './ole-property-types.js';
import { findDirectoryEntry } from './ole2-directory.js';
import { UnsupportedOle2EditError } from './ole2-document-error.js';
import { parseOle2 } from './ole2-parser-read.js';
import { ENTRY_TYPE_ROOT, ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM, Ole2ParseError, type Ole2DirectoryEntry, type Ole2File } from './ole2-parser-types.js';
import type { CompoundFileNode } from './ole2-tree-write.js';
import { upperCfbName } from './utils/cfb-name.js';

/** Content of a property that is a storage. Paths start inside it. */
export interface OlePropertyStorageElement {
	readonly entries: readonly CompoundFileNode[];
	readonly clsid?: Uint8Array;
	readonly stateBits?: number;
}
/** What a property refers to: the bytes of a stream, or a storage. */
export type OlePropertyElement = Uint8Array | OlePropertyStorageElement;

export interface OlePropertySetStorage extends OlePropertySetStream {
	readonly path: readonly string[];
	/** Streams and storages by the name that a property's value gives. A name that has no element is absent. */
	readonly elements: ReadonlyMap<string, OlePropertyElement>;
	/** Elements in the storage that no property refers to. */
	readonly unused: readonly string[];
}

/** An edit of one property. A value that refers to an element takes its content in `element`; without it the stored
 * element stays. The value's name may be empty: it follows from the property id. */
export type OlePropertyStorageEdit = OlePropertyEdit & { readonly element?: OlePropertyElement };
export type OlePropertyStorageFailure = OlePropertyEditFailure | 'not-a-property-set-storage' | 'missing-element' | 'invalid-element' | 'container-edit-refused';
export type OlePropertyStorageResult = { ok: true; bytes: Uint8Array } | { ok: false; bytes: Uint8Array; reason: OlePropertyStorageFailure };

const STREAM_TYPES: ReadonlySet<string> = new Set(['stream', 'streamed-object', 'versioned-stream']);
const SPECIAL: Readonly<Record<string, string>> = {
	[FMTID_SUMMARY_INFORMATION]: 'SummaryInformation', [FMTID_DOCUMENT_SUMMARY_INFORMATION]: 'DocumentSummaryInformation', [FMTID_USER_DEFINED_PROPERTIES]: 'DocumentSummaryInformation',
	'56616F00-C154-11CE-8553-00AA00A1F95B': 'GlobalInfo', '56616400-C154-11CE-8553-00AA00A1F95B': 'ImageContents', '56616500-C154-11CE-8553-00AA00A1F95B': 'ImageInfo',
};
const LETTERS = 'abcdefghijklmnopqrstuvwxyz012345';

/** Standard name of the stream or storage of a property set ([MS-OLEPS] 2.23), in the letter case that Windows uses. */
export function olePropertySetName(fmtid: string): string {
	const guid = parseGuid(fmtid);
	if (!guid) throw new TypeError('Invalid property-set FMTID');
	const special = SPECIAL[formatGuid(guid)];
	if (special) return `\u0005${special}`;
	let name = '';
	for (let i = 0; i < 26; i++) {
		const at = i * 5, pair = guid[at >> 3]! | ((guid[(at >> 3) + 1] ?? 0) << 8), letter = LETTERS[(pair >> (at & 7)) & 31]!;
		name += i % 8 ? letter : letter.toUpperCase();
	}
	return `\u0005${name}`;
}

/** A property set of a compound file, and whether it is a storage. */
export interface OlePropertySetLocation { readonly path: readonly string[]; readonly kind: 'stream' | 'storage'; readonly fmtids: readonly string[] }

/** Find the property sets with a standard name, in the root and in every storage. Unreadable ones are left out. */
export function listOlePropertySets(bytes: Uint8Array): OlePropertySetLocation[] {
	const file = parseOle2(bytes), found: OlePropertySetLocation[] = [];
	for (const entry of file.entries) {
		if (!entry.path?.length || !entry.name.startsWith('\u0005')) continue;
		const kind = entry.type === ENTRY_TYPE_STORAGE ? 'storage' : 'stream', stream = kind === 'stream' ? entry : file.findEntry([...entry.path, PROPERTY_SET_CONTENTS]);
		const sets = stream?.type === ENTRY_TYPE_STREAM ? readOlePropertySets(streamOf(file, stream)) : undefined;
		if (sets) found.push({ path: [...entry.path], kind, fmtids: sets.propertySets.map(({ fmtid }) => fmtid) });
	}
	return found;
}

const streamOf = (file: Ole2File, entry: Ole2DirectoryEntry): Uint8Array => new Uint8Array(file.getStreamById(entry.id) ?? new Uint8Array());
const childrenOf = (entries: readonly Ole2DirectoryEntry[], id: number): Ole2DirectoryEntry[] => entries.filter((entry) => entry.parentId === id && entry.path);

function readElement(file: Ole2File, entry: Ole2DirectoryEntry): OlePropertyElement {
	if (entry.type === ENTRY_TYPE_STREAM) return streamOf(file, entry);
	const entries: CompoundFileNode[] = [], depth = entry.path!.length;
	const visit = (parent: Ole2DirectoryEntry): void => {
		for (const child of childrenOf(file.entries, parent.id)) {
			const { created, modified, createdFileTime, modifiedFileTime, stateBits } = child;
			entries.push({
				path: child.path!.slice(depth), ...(child.type === ENTRY_TYPE_STREAM ? { data: streamOf(file, child) } : {}), stateBits, created, modified, createdFileTime, modifiedFileTime,
				...(child.clsid.some((byte) => byte) ? { clsid: new Uint8Array(child.clsid) } : {}),
			});
			if (child.type === ENTRY_TYPE_STORAGE) visit(child);
		}
	};
	visit(entry);
	return { entries, clsid: new Uint8Array(entry.clsid), stateBits: entry.stateBits };
}
function references(sets: OlePropertySetStream): Map<string, OlePropertyValue> {
	const found = new Map<string, OlePropertyValue>();
	for (const { properties } of sets.propertySets) for (const { value } of properties) {
		const name = referencedElement(value);
		if (name !== undefined) found.set(upperCfbName(name), value);
	}
	return found;
}

/**
 * Read a property set that is a storage, with every element its properties
 * refer to. `path` names the storage; `[]` is for a file that is one property
 * set as a whole ([MS-OLEPS] 2.24.2). Undefined when there is no such storage
 * or its `CONTENTS` cannot be read.
 */
export function readOlePropertySetStorage(bytes: Uint8Array, path: readonly string[], options?: OlePropertyReadOptions): OlePropertySetStorage | undefined {
	const file = parseOle2(bytes), storage = findDirectoryEntry(file.entries, path);
	if (!storage || (storage.type !== ENTRY_TYPE_STORAGE && storage.type !== ENTRY_TYPE_ROOT)) return undefined;
	const children = childrenOf(file.entries, storage.id), contents = children.find(({ name }) => upperCfbName(name) === PROPERTY_SET_CONTENTS);
	const sets = contents?.type === ENTRY_TYPE_STREAM ? readOlePropertySets(streamOf(file, contents), options) : undefined;
	if (!sets) return undefined;
	const wanted = references(sets), elements = new Map<string, OlePropertyElement>(), unused: string[] = [];
	for (const child of children) {
		const value = wanted.get(upperCfbName(child.name));
		if (value) elements.set(referencedElement(value)!, readElement(file, child));
		else if (child !== contents) unused.push(child.name);
	}
	return { ...sets, path: [...(storage.path ?? [])], elements, unused };
}

const isStorage = (element: OlePropertyElement): element is OlePropertyStorageElement => !(element instanceof Uint8Array);
/** The entries of a storage with every parent before its children. */
function ordered(entries: readonly CompoundFileNode[]): CompoundFileNode[] {
	const known = new Map<string, CompoundFileNode>(), key = (path: readonly string[]) => path.map(upperCfbName).join('/');
	for (const node of entries) {
		if (!Array.isArray(node.path) || !node.path.length || known.has(key(node.path))) throw new UnsupportedOle2EditError('invalid-element');
		known.set(key(node.path), node);
	}
	for (const { path } of entries) for (let depth = 1; depth < path.length; depth++) {
		const parent = path.slice(0, depth);
		if (!known.has(key(parent))) known.set(key(parent), { path: parent });
	}
	return [...known.values()].sort((a, b) => a.path.length - b.path.length);
}

/**
 * Edit a property set that is a storage as one transaction: the properties
 * and the streams and storages they refer to. An element goes when no property
 * refers to it any longer. The rest of the container stays where it is.
 */
export function editOlePropertySetStorage(bytes: Uint8Array, path: readonly string[], edits: readonly OlePropertyStorageEdit[], options: OlePropertyEditOptions = {}): OlePropertyStorageResult {
	const refuse = (reason: OlePropertyStorageFailure): OlePropertyStorageResult => ({ ok: false, bytes, reason });
	try {
		const copy = openInPlace(bytes), at = (...names: string[]) => findDirectoryEntry(copy.file.entries, [...path, ...names]);
		const file = parseOle2(bytes), contents = at(PROPERTY_SET_CONTENTS), stored = contents?.type === ENTRY_TYPE_STREAM ? streamOf(file, contents) : undefined;
		const before = stored && readOlePropertySets(stored, { allowDamaged: options.dropDamaged });
		if (!contents || !stored) return refuse('not-a-property-set-storage');
		if (!before) return refuse('invalid-property-set');
		const changed = new Map<string, { value: OlePropertyValue; element?: OlePropertyElement }>();
		let misplaced = false;
		const result = editSets(stored, edits, options, (edit, id) => {
			const { value, element } = edit as OlePropertyStorageEdit, given = referencedElement(value!), name = `prop${id}`;
			if (given && upperCfbName(given) !== upperCfbName(name)) throw new OlePropertyError('invalid-property-value');
			if (element && isStorage(element) === STREAM_TYPES.has(value!.type)) misplaced = true;
			changed.set(name, { value: value!, element: element ?? changed.get(name)?.element });
			return { ...value!, value: name } as OlePropertyValue;
		});
		if (edits.some(({ element, value }) => element !== undefined && (!value || referencedElement(value) === undefined || (isStorage(element) && !Array.isArray(element.entries)))) || misplaced) return refuse('invalid-element');
		if (!result.ok) return refuse(result.reason);
		const after = references(readOlePropertySets(result.bytes)!);
		for (const name of references(before).keys()) if (!after.has(name)) { const gone = at(name); if (gone && gone !== contents) copy.edit((tx) => deleteEntry(tx, gone)); }
		for (const [name, { value, element }] of changed) {
			if (!after.has(upperCfbName(name))) continue;
			const current = at(name);
			if (element === undefined) {
				if (!current || (current.type === ENTRY_TYPE_STREAM) !== STREAM_TYPES.has(value.type)) return refuse('missing-element');
			} else if (!isStorage(element) && current?.type === ENTRY_TYPE_STREAM) copy.edit((tx) => replaceStream(tx, current, element));
			else {
				if (current) copy.edit((tx) => deleteEntry(tx, current));
				copy.edit((tx) => isStorage(element) ? createEntry(tx, at(), name, undefined, { clsid: element.clsid, stateBits: element.stateBits }) : createEntry(tx, at(), name, element));
				if (isStorage(element)) for (const node of ordered(element.entries)) copy.edit((tx) => createEntry(tx, at(name, ...node.path.slice(0, -1)), node.path.at(-1)!, node.data, node));
			}
		}
		if (result.bytes !== stored) copy.edit((tx) => replaceStream(tx, at(PROPERTY_SET_CONTENTS)!, result.bytes));
		return { ok: true, bytes: copy.bytes() };
	} catch (error) {
		if (error instanceof UnsupportedOle2EditError) return refuse(/^(?:invalid-(?:element|entry-name|clsid|stream-bytes)|entry-already-exists|not-a-storage)/.test(error.reason) ? 'invalid-element' : 'container-edit-refused');
		if (error instanceof Ole2ParseError) return refuse('container-edit-refused');
		throw error;
	}
}

export interface OlePropertyStorageCreateOptions {
	readonly fmtid: string;
	/** Class identifier of the set. Windows keeps it both in the set and on its storage. */
	readonly clsid?: string;
}

/**
 * Add an empty property set that is a storage, to fill with
 * `editOlePropertySetStorage`. For a set that belongs to the file, the path is
 * `[olePropertySetName(fmtid)]`; `[]` makes the file itself the set.
 */
export function createOlePropertySetStorage(bytes: Uint8Array, path: readonly string[], { fmtid, clsid }: OlePropertyStorageCreateOptions): OlePropertyStorageResult {
	const refuse = (reason: OlePropertyStorageFailure): OlePropertyStorageResult => ({ ok: false, bytes, reason });
	const contents = createOlePropertySetStream(fmtid), guid = clsid === undefined ? undefined : parseGuid(clsid);
	if (clsid !== undefined && !guid) throw new TypeError('Invalid class identifier');
	if (guid) contents.set(guid, 8);
	try {
		const copy = openInPlace(bytes), at = (names: readonly string[]) => findDirectoryEntry(copy.file.entries, names);
		if (path.length) copy.edit((tx) => createEntry(tx, at(path.slice(0, -1)), path.at(-1)!, undefined, { clsid: guid }));
		else if (guid) copy.edit(function* (tx) { writeMetadata(tx, copy.file.root, { clsid: guid }); });
		copy.edit((tx) => createEntry(tx, at(path), PROPERTY_SET_CONTENTS, contents));
		return { ok: true, bytes: copy.bytes() };
	} catch (error) {
		if (error instanceof UnsupportedOle2EditError || error instanceof Ole2ParseError) return refuse('container-edit-refused');
		throw error;
	}
}
