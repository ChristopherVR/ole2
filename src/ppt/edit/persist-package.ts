/**
 * Loads the live persist objects of a binary presentation and writes changed
 * objects back ([MS-PPT] 2.1.2, 2.3.2-2.3.6).
 *
 * A commit is the format's own incremental save: replacement objects are
 * appended, followed by one PersistDirectoryAtom and one UserEditAtom that
 * points at the previous edit, and the Current User stream is pointed at the
 * new edit. Objects of any size can therefore be replaced without moving
 * anything else. `compact` instead writes only the live objects, which drops
 * superseded and deleted content.
 *
 * @module ppt/edit/persist-package
 */

import { resizeCompoundFileStream } from '../../ole2-stream-resize.js';
import { readCompoundFileStream } from '../../ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from '../../ole2-tree-write.js';
import { buildPersistDirectory, parseUserEditAtom } from '../persist-directory.js';
import { PptParseError, readRecordOrThrow } from '../record-stream.js';
import { HEADER_TOKEN_PLAIN, RT } from '../record-types.js';
import { buildPersistDirectoryAtom } from '../writer/persist-writer.js';
import { encodeNode, parseNode, viewOf, type NodeBudget, type PptNode } from './record-node.js';

const DOCUMENT = ['PowerPoint Document'];
const CURRENT_USER = ['Current User'];
const PICTURES = ['Pictures'];
const MAX_STREAM = 0x7fffffff;
const MAX_PERSIST_ID = 0xffffe;

/** The save a session started from; its commits replace their own last edit. */
export interface PptBaseline {
	bytes: Uint8Array;
	streamLength: number;
	editOffset: number;
}

export class PptPackage {
	readonly stream: Uint8Array;
	readonly editOffset: number;
	readonly directory: ReadonlyMap<number, number>;
	readonly documentPersistId: number;
	readonly persistIdSeed: number;
	readonly #currentUser: Uint8Array;
	readonly #input: Uint8Array;
	readonly #budget: NodeBudget = { records: 400000 };
	readonly #trees = new Map<number, PptNode>();
	#pictures: Uint8Array | undefined | null = null;

	constructor(input: Uint8Array) {
		const stream = readCompoundFileStream(input, DOCUMENT);
		const user = readCompoundFileStream(input, CURRENT_USER);
		if (!stream || !user) throw new PptParseError('Missing or malformed PowerPoint streams');
		const uv = viewOf(user);
		const atom = readRecordOrThrow(uv, 0);
		if (atom.recType !== RT.CurrentUserAtom || atom.recLen < 24 || atom.recLen > user.length - 8)
			throw new PptParseError('Invalid CurrentUserAtom');
		if (uv.getUint32(12, true) !== HEADER_TOKEN_PLAIN)
			throw new PptParseError('Encrypted presentations are not editable');
		this.#input = input;
		this.#currentUser = user;
		this.stream = stream;
		this.editOffset = uv.getUint32(16, true);
		const view = viewOf(stream);
		const { directory, currentEdit } = buildPersistDirectory(view, this.editOffset);
		if (currentEdit.encryptSessionPersistIdRef !== undefined)
			throw new PptParseError('Encrypted presentations are not editable');
		this.directory = directory;
		this.documentPersistId = currentEdit.docPersistIdRef;
		let highest = view.getUint32(this.editOffset + 8 + 20, true);
		for (const id of directory.keys()) highest = Math.max(highest, id);
		this.persistIdSeed = highest;
	}

	get baseline(): PptBaseline {
		return { bytes: this.#input, streamLength: this.stream.length, editOffset: this.editOffset };
	}

	/** The mutable tree of a live object. Repeated calls return the same tree. */
	object(persistId: number): PptNode {
		const known = this.#trees.get(persistId);
		if (known) return known;
		const offset = this.directory.get(persistId);
		if (offset === undefined) throw new PptParseError(`Missing persist object ${persistId}`);
		const node = parseNode(this.stream, offset, this.#budget);
		this.#trees.set(persistId, node);
		return node;
	}
	get document(): PptNode {
		const node = this.object(this.documentPersistId);
		if (node.type !== RT.Document || !node.children)
			throw new PptParseError('Invalid document container');
		return node;
	}
	get pictures(): Uint8Array | undefined {
		if (this.#pictures === null) this.#pictures = readCompoundFileStream(this.#input, PICTURES);
		return this.#pictures;
	}

	/** Whether a tree still encodes to the bytes it was read from. */
	unchanged(persistId: number, node: PptNode): boolean {
		const offset = this.directory.get(persistId);
		return offset !== undefined && sameBytes(this.#rawObject(offset), encodeNode(node));
	}

	/**
	 * Write changed and new objects. Work of an earlier commit against the same
	 * baseline is folded into the new edit, so repeated edits do not pile up.
	 */
	commit(
		changes: ReadonlyMap<number, PptNode>,
		options: {
			baseline?: PptBaseline;
			pictures?: Uint8Array;
			removed?: ReadonlySet<number>;
			lastSlideId?: number;
		} = {},
	): Uint8Array {
		const baseline = options.baseline ?? this.baseline;
		if (baseline.streamLength > this.stream.length || baseline.editOffset >= baseline.streamLength)
			throw new PptParseError('Commit baseline does not match this presentation');
		const objects = new Map<number, Uint8Array>();
		for (const [id, offset] of this.directory) {
			if (offset < baseline.streamLength || changes.has(id) || options.removed?.has(id)) continue;
			objects.set(id, this.#rawObject(offset));
		}
		let changed = (options.removed?.size ?? 0) > 0 || options.pictures !== undefined;
		for (const [id, node] of changes) {
			if (id < 1 || id > MAX_PERSIST_ID) throw new PptParseError('Persist identifier exceeds limit');
			const encoded = encodeNode(node);
			const offset = this.directory.get(id);
			if (offset !== undefined && sameBytes(this.#rawObject(offset), encoded)) {
				if (offset >= baseline.streamLength) objects.set(id, encoded);
				continue;
			}
			objects.set(id, encoded);
			changed = true;
		}
		if (!changed) return this.#input;
		return this.#write(
			this.stream.subarray(0, baseline.streamLength),
			baseline.editOffset,
			objects,
			baseline.bytes,
			options.pictures,
			options.lastSlideId,
		);
	}

	/** Rewrite only live objects as a single edit without save history. */
	compact(removed: ReadonlySet<number> = new Set(), pictures?: Uint8Array): Uint8Array {
		const objects = new Map<number, Uint8Array>();
		for (const [id, offset] of this.directory)
			if (!removed.has(id)) objects.set(id, this.#rawObject(offset));
		return this.#write(new Uint8Array(), 0, objects, this.#input, pictures);
	}

	#rawObject(offset: number): Uint8Array {
		const rec = readRecordOrThrow(viewOf(this.stream), offset);
		const end = rec.dataOffset + rec.recLen;
		if (end > this.stream.length) throw new PptParseError('Persist object payload out of bounds');
		return this.stream.subarray(offset, end);
	}

	#write(
		prefix: Uint8Array,
		previousEdit: number,
		objects: ReadonlyMap<number, Uint8Array>,
		containerBytes: Uint8Array,
		pictures: Uint8Array | undefined,
		lastSlideId?: number,
	): Uint8Array {
		const ordered = [...objects].sort((a, b) => a[0] - b[0]);
		const entries: Array<[number, number]> = [];
		let length = prefix.length;
		let highest = this.persistIdSeed;
		for (const [id, bytes] of ordered) {
			entries.push([id, length]);
			length += bytes.length;
			highest = Math.max(highest, id);
		}
		const directory = buildPersistDirectoryAtom(entries);
		const directoryOffset = length;
		const editOffset = directoryOffset + directory.length;
		const previous = readRecordOrThrow(viewOf(this.stream), this.editOffset);
		// lastSlideIdRef, version and lastView are view state and carry over.
		const edit = this.stream.slice(this.editOffset, previous.dataOffset + previous.recLen);
		const total = editOffset + edit.length;
		if (total > MAX_STREAM) throw new PptParseError('Presentation stream is too large');
		const ev = viewOf(edit);
		if (lastSlideId !== undefined) ev.setUint32(8, lastSlideId, true);
		ev.setUint32(16, previousEdit, true);
		ev.setUint32(20, directoryOffset, true);
		ev.setUint32(28, highest, true);
		const stream = new Uint8Array(total);
		stream.set(prefix);
		ordered.forEach(([, bytes], index) => stream.set(bytes, entries[index]![1]));
		stream.set(directory, directoryOffset);
		stream.set(edit, editOffset);
		parseUserEditAtom(viewOf(stream), editOffset);
		const user = new Uint8Array(this.#currentUser);
		viewOf(user).setUint32(16, editOffset, true);
		const streams: Array<[string[], Uint8Array]> = [
			[DOCUMENT, stream],
			[CURRENT_USER, user],
		];
		const pictureBytes = pictures ?? this.pictures;
		if (pictureBytes) streams.push([PICTURES, pictureBytes]);
		return replaceStreams(containerBytes, streams);
	}
}

const sameBytes = (a: Uint8Array | undefined, b: Uint8Array): boolean =>
	a !== undefined && a.length === b.length && a.every((value, index) => value === b[index]);

/**
 * Replace root streams. A container that reads without irregularities is
 * rebuilt canonically, which keeps every reachable stream and its metadata and
 * leaves no released sectors behind. Anything else is only resized in place.
 */
function replaceStreams(input: Uint8Array, streams: Array<[string[], Uint8Array]>): Uint8Array {
	const { nodes, options, warnings } = listCompoundFile(input);
	if (!warnings.length) {
		for (const [path, data] of streams) {
			const node = nodes.find(
				(item) => item.path.length === 1 && item.path[0]!.toLowerCase() === path[0]!.toLowerCase(),
			);
			if (node) node.data = data;
			else nodes.push({ path, data });
		}
		return buildCompoundFile(nodes, options);
	}
	let bytes = input;
	for (const [path, data] of streams) {
		if (sameBytes(readCompoundFileStream(bytes, path), data)) continue;
		const result = resizeCompoundFileStream(bytes, path, data);
		if (!result.ok) throw new PptParseError(`Compound stream cannot be resized: ${result.reason}`);
		bytes = result.bytes;
	}
	return bytes;
}
