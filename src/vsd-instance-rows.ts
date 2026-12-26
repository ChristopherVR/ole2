/** Rows with names that instances take from their master. An instance repeats the names: Visio shows
 * none of the rows of a section that has no list of them. */
import { vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	VSD_CHUNK_HEADER,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { readVsdNameEntries } from './vsd-edit.js';
import { joinBytes, vsdChunk, vsdList } from './vsd-records.js';
import type { VsdSheet } from './vsd-sheet.js';
import type { VsdPageChunks } from './vsd-structure.js';

const NAMES = 0xc9;
const HYPERLINKS = 0x73;
/** Rows of these lists are found by name: user rows, properties, actions, controls, connection points
 * and hyperlinks. */
const NAMED_LISTS: ReadonlySet<number> = new Set([0x67, 0x6d, 0x6e, 0x70, 0x72, HYPERLINKS]);
/** Place in a list of the flag that its rows are the shape's own, whatever the master has. */
const OWN_ROWS = 8;
/** Place of the number of lists in the header of a shape. */
const LIST_COUNT = 8;
const MARKER = 18;

interface NamedList {
	readonly list: VsdChunk;
	readonly names: VsdChunk;
}

function namedLists(master: VsdSheet): NamedList[] {
	return master.chunks.flatMap((list) => {
		if (!NAMED_LISTS.has(list.type)) return [];
		const names = master.children(list).find(({ type }) => type === NAMES);
		return names && names.length > 4 ? [{ list, names }] : [];
	});
}

/** The list of a section without rows of the instance itself. */
function inheritedList(master: VsdSheet, { list, names }: NamedList, id: number, level: number): Uint8Array {
	const { bytes } = master.block;
	return joinBytes([
		vsdList(list.type, id, level, list.type === HYPERLINKS ? [0] : [], 1),
		vsdChunk(NAMES, 0, level + 1, vsdChunkData(bytes, names), bytes[names.offset + MARKER]),
	]);
}

/** The lists that a new instance needs, with ids from `next`, and the names in them. `made` are types of
 * lists that it already has. */
export function newVsdInstanceRows(
	master: VsdSheet,
	next: number,
	made: readonly number[] = [],
): { parts: Uint8Array[]; names: number[] } {
	const lists = namedLists(master).filter(({ list }) => !made.includes(list.type));
	return {
		parts: lists.map((item, i) => inheritedList(master, item, next + i, 2)),
		names: lists.flatMap(({ names }) =>
			readVsdNameEntries(vsdChunkData(master.block.bytes, names)).map(({ name }) => name),
		),
	};
}

/** Names of rows follow the master, except in sections that the instance has made its own. */
export function refreshVsdInstanceRows(chunks: VsdPageChunks, header: VsdChunk, master: VsdSheet): VsdSplice[] {
	const { bytes } = chunks;
	const below = chunks.own(header);
	const splices: VsdSplice[] = [];
	const added: Uint8Array[] = [];
	const wanted = namedLists(master);
	for (const item of wanted) {
		// A list of points without names holds the points themselves.
		if (item.list.type === 0x72 && below.some(({ type }) => type === 0x71)) continue;
		if (below.some(({ type }) => type === item.list.type)) continue;
		added.push(inheritedList(master, item, header.list + added.length, header.level + 1));
	}
	for (const list of below) {
		if (!NAMED_LISTS.has(list.type) || bytes[list.start + OWN_ROWS]) continue;
		const rows = chunks.below(list);
		const names = rows.find(({ type }) => type === NAMES);
		if (!names) continue;
		const theirs = wanted.find((item) => item.list.type === list.type);
		const data = theirs ? vsdChunkData(master.block.bytes, theirs.names) : new Uint8Array(4);
		if (!sameBytes(data, vsdChunkData(bytes, names))) splices.push(replaceVsdChunkData(bytes, names, data));
		const kept = new Set(theirs ? master.children(theirs.list).map(({ type, id }) => `${type}.${id}`) : []);
		splices.push(
			...rows.filter((row) => row !== names && !kept.has(`${row.type}.${row.id}`)).map(removeVsdChunk),
		);
	}
	if (!added.length) return splices;
	const { ids } = readVsdListIds(bytes, header);
	const head = replaceVsdListIds(bytes, header, ids, header.list + added.length);
	const insert = new Uint8Array(head.insert);
	const count = VSD_CHUNK_HEADER + LIST_COUNT;
	dataView(insert).setUint16(count, dataView(insert).getUint16(count, true) + added.length, true);
	splices.push(
		{ ...head, insert },
		{ offset: below.at(-1)?.end ?? header.end, remove: 0, insert: joinBytes(added) },
	);
	return splices;
}

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
	a.length === b.length && a.every((value, i) => value === b[i]);
