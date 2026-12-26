/**
 * The Contents stream of Publisher 2002 and later: a header, a directory of
 * numbered objects, and the objects themselves as tagged fields.
 *
 * Object numbers start at 256. The directory gives each one a type, an owner
 * and its position, so objects can be rewritten at any size as long as the
 * directory and the few absolute positions in the header follow.
 *
 * @module pub/contents
 */

import {
	DEFAULT_FIELD_BUDGET,
	encodeBlock,
	encodeFields,
	fieldOf,
	FT,
	joinBytes,
	longField,
	numberOf,
	parseBlock,
	parseFields,
	PubFormatError,
	viewOf,
	withField,
	type FieldBudget,
	type PubField,
} from './fields.js';

/** Object types this library knows by name. */
export const PO = {
	shape: 0x01,
	table: 0x10,
	line: 0x20,
	/** Names of shapes that Publisher itself looks for. */
	names: 0x73,
	/** A form control of a web publication. */
	control: 0x21,
	group: 0x30,
	/** A group that a wizard or the Design Gallery made and still knows about. */
	designGroup: 0x31,
	page: 0x43,
	document: 0x44,
	/** Border art that shapes refer to by its place. */
	borderArt: 0x46,
	/** Names the storage of an embedded or linked object. */
	ole: 0x48,
	printing: 0x4b,
	/** The list that a mail merge takes its records from, with two lists it owns. */
	mergeSource: 0x54,
	mergeColumns: 0x5d,
	mergePictures: 0x84,
	/** What a wizard remembers of its work, with the lists it owns. */
	wizard: 0x58,
	wizardOptions: 0x4d,
	wizardMonths: 0x74,
	navigationSet: 0x83,
	/** Lists the text frames by story and place in the chain. */
	frameIndex: 0x61,
	tableCells: 0x63,
	/** Everything about the texts; owns the lists of frames, stories and shapes in texts. */
	text: 0x5b,
	/** Lists the shapes that stand in texts. */
	inlineShapes: 0x70,
	/** Lists the stories. */
	storyIndex: 0x65,
	picture: 0x66,
} as const;

/** Fields of a directory entry. */
const DIR = { type: 2, position: 4, owner: 5, flags: 6 } as const;
const FIRST_OBJECT = 256;
const HEADER_AT = 0x2c;
const HEADER_FIELDS = { fileSize: 8, directory: 0x0a, types: 0x0b } as const;

export interface PubObject {
	readonly handle: number;
	/** Directory fields other than the position. */
	readonly entry: readonly PubField[];
	/** Undefined when the object uses a field type that is not known. */
	readonly fields?: readonly PubField[];
	/** The stored block of an object that was not changed. */
	readonly raw?: Uint8Array;
}

export interface PubContents {
	/** Fixed header in front of the field header. */
	readonly head: Uint8Array;
	readonly header: readonly PubField[];
	readonly types: Uint8Array;
	/** Directory slots in front of the first object. */
	readonly reserved: readonly PubField[];
	readonly objects: ReadonlyMap<number, PubObject>;
	/** Directory fields around the object list, without the counters. */
	readonly trailer: readonly PubField[];
	/** Highest slot plus one: numbers below it without an object are free. */
	readonly slots: number;
}

export const objectType = (object: PubObject): number => numberOf(object.entry, DIR.type)!;
export const objectOwner = (object: PubObject): number | undefined => numberOf(object.entry, DIR.owner);
export const isGroupObject = (object: PubObject): boolean => objectType(object) === PO.group || objectType(object) === PO.designGroup;
export function objectFields(object: PubObject): readonly PubField[] {
	if (!object.fields) throw new PubFormatError(`Publisher object ${object.handle} is not understood`);
	return object.fields;
}
export const withFields = (object: PubObject, fields: readonly PubField[]): PubObject => ({
	handle: object.handle,
	entry: object.entry,
	fields,
});
export const withOwner = (object: PubObject, owner: number): PubObject => ({
	...object,
	entry: withField(object.entry, DIR.owner, longField(DIR.owner, owner, FT.link)),
});

export function parseContents(bytes: Uint8Array): PubContents {
	if (bytes.length < 0x30 || bytes[0] !== 0xe8 || bytes[1] !== 0xac)
		throw new PubFormatError('Not a Publisher Contents stream');
	if (bytes[2] === 0x22 && bytes[3] === 0)
		throw new PubFormatError('Publisher 98 and 2000 files are read by readPublisher98 and converted by upgradePublisher98');
	if (bytes[2] !== 0x2c || bytes[3] !== 0) throw new PubFormatError('Unsupported Publisher Contents version');
	const view = viewOf(bytes);
	const directoryAt = view.getUint32(0x1a, true);
	const typesAt = view.getUint32(0x1e, true);
	if (view.getUint32(8, true) !== bytes.length) throw new PubFormatError('Publisher Contents length does not match');
	const budget: FieldBudget = { fields: DEFAULT_FIELD_BUDGET };
	const header = parseBlock(bytes, HEADER_AT, budget).fields;
	if (
		numberOf(header, HEADER_FIELDS.fileSize) !== bytes.length ||
		numberOf(header, HEADER_FIELDS.directory) !== directoryAt ||
		numberOf(header, HEADER_FIELDS.types) !== typesAt
	)
		throw new PubFormatError('Publisher header positions disagree');
	const typesEnd = typesAt + view.getUint32(typesAt, true);
	if (typesEnd > bytes.length) throw new PubFormatError('Publisher type list exceeds the stream');
	const trailer = parseBlock(bytes, directoryAt, budget).fields;
	const list = trailer.find((field) => field.type === FT.structs);
	if (list?.id !== 3 || !list.fields || list.fields.length < FIRST_OBJECT)
		throw new PubFormatError('Publisher object directory is missing');
	const objects = new Map<number, PubObject>();
	list.fields.forEach((slot, handle) => {
		if (slot.type === FT.empty || handle < FIRST_OBJECT) return;
		const at = numberOf(slot.fields, DIR.position);
		const type = numberOf(slot.fields, DIR.type);
		if (!slot.fields || type === undefined) throw new PubFormatError('Invalid Publisher directory entry');
		if (at === undefined || at + 4 > bytes.length) throw new PubFormatError('Invalid Publisher object position');
		const length = view.getUint32(at, true);
		if (length < 4 || length > bytes.length - at) throw new PubFormatError('Invalid Publisher object length');
		const raw = bytes.subarray(at, at + length);
		let fields: PubField[] | undefined;
		try {
			fields = parseFields(raw, 4, raw.length, budget);
		} catch (error) {
			if (!(error instanceof PubFormatError) || budget.fields < 0) throw error;
		}
		objects.set(handle, { handle, entry: withField(slot.fields, DIR.position, undefined), fields, raw });
	});
	return {
		head: bytes.subarray(0, HEADER_AT),
		header,
		types: bytes.subarray(typesAt, typesEnd),
		reserved: list.fields.slice(0, FIRST_OBJECT),
		objects,
		trailer,
		slots: list.fields.length,
	};
}

/** Encode every object in number order and rebuild all positions. */
export function encodeContents(contents: PubContents): Uint8Array {
	const headerSize = encodeBlock(contents.header).length;
	const typesAt = contents.head.length + headerSize;
	const parts: Uint8Array[] = [contents.types];
	let at = typesAt + contents.types.length;
	const slots: PubField[] = [...contents.reserved];
	for (let handle = FIRST_OBJECT; handle < contents.slots; handle++) {
		const object = contents.objects.get(handle);
		if (!object) {
			slots.push({ id: 0, type: FT.empty, data: new Uint8Array() });
			continue;
		}
		const block = object.raw ?? encodeBlock(objectFields(object));
		slots.push({ id: 0, type: FT.struct, fields: withField(object.entry, DIR.position, longField(DIR.position, at, FT.position)) });
		parts.push(block);
		at += block.length;
	}
	const directory = encodeBlock(
		contents.trailer.map((field) => {
			if (field.type === FT.structs) return { ...field, fields: slots };
			if (field.id === 1) return longField(1, contents.slots);
			return field.id === 2 ? longField(2, contents.slots - 1) : field;
		}),
	);
	const size = at + directory.length;
	let header = withField(contents.header, HEADER_FIELDS.fileSize, longField(HEADER_FIELDS.fileSize, size));
	header = withField(header, HEADER_FIELDS.directory, longField(HEADER_FIELDS.directory, at, FT.position));
	header = withField(header, HEADER_FIELDS.types, longField(HEADER_FIELDS.types, typesAt, FT.position));
	const head = new Uint8Array(contents.head);
	const view = viewOf(head);
	view.setUint32(8, size, true);
	view.setUint32(0x1a, at, true);
	view.setUint32(0x1e, typesAt, true);
	return joinBytes([head, encodeBlock(header), ...parts, directory]);
}

/** The object list of a page, group or document: fields 1 (count) and 2. */
export function childHandles(fields: readonly PubField[], list = 2): number[] {
	return (fieldOf(fields, list)?.fields ?? []).flatMap((item) =>
		item.data?.length === 4 && item.type !== FT.empty ? [viewOf(item.data).getUint32(0, true)] : [],
	);
}
export function withChildren(fields: readonly PubField[], handles: readonly number[], count = 1, list = 2): PubField[] {
	const empty = handles.length === 0;
	const next = withField(fields, count, empty ? undefined : longField(count, handles.length));
	return withField(
		next,
		list,
		empty ? undefined : { id: list, type: FT.array, fields: handles.map((handle) => longField(0, handle, FT.own)) },
	);
}

export function editObjects(contents: PubContents, change: (objects: Map<number, PubObject>) => void): PubContents {
	const objects = new Map(contents.objects);
	change(objects);
	const slots = Math.max(contents.slots, ...[...objects.keys()].map((handle) => handle + 1));
	return { ...contents, objects, slots };
}
export const encodeObjectFields = (object: PubObject): Uint8Array => encodeFields(objectFields(object));
