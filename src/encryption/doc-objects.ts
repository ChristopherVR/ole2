/**
 * Embedded objects of an encrypted document. RC4 CryptoAPI has no `ObjectPool`:
 * each object is an FOBJH and a storage in the `Data` stream, at the position
 * its field separator names ([MS-DOC] 2.2.6.3, 2.9.94, sprmCPicLocation).
 * Opening and saving move them, so the rest of the package sees one layout.
 *
 * @module encryption/doc-objects
 */
import { DocInflateError, inflateZlib } from '../doc-inflate.js';
import { concatBytes } from '../doc-edit-prl.js';
import { SPRM } from '../doc-objects-context.js';
import { findSprm, sprmFlag, sprmUint } from '../doc-sprm.js';
import { openStoryContext } from '../doc-story.js';
import type { StoryContext } from '../doc-story.js';
import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import { buildCompoundFile, listCompoundFile } from '../ole2-tree-write.js';
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { zlibCompress } from '../utils/deflate.js';

/** Size of an FOBJH and of the length Word writes before compressed data. */
const HEADER = 8;
const COMPRESSED = 12;
const MAX_OBJECT = 256 * 1024 * 1024;
const MAX_TOTAL = 512 * 1024 * 1024;

interface ObjectMark {
	/** Current operand of sprmCPicLocation. */
	readonly location: number;
	/** The operand in the document stream, or undefined when it is stored elsewhere. */
	readonly operand: Uint8Array | undefined;
}

/** Separator characters that name an object storage. */
function objectMarks(ctx: StoryContext): ObjectMark[] {
	const out: ObjectMark[] = [];
	for (let cp = ctx.text.indexOf('\u0014'); cp >= 0; cp = ctx.text.indexOf('\u0014', cp + 1)) {
		const sprms = ctx.sprmsAt(cp);
		const at = sprmFlag(sprms, SPRM.fOle2) ? findSprm(sprms, SPRM.picLocation) : undefined;
		if (at) out.push({ location: sprmUint(at), operand: at.operand.buffer === ctx.word.buffer && at.operand.length === 4 ? at.operand : undefined });
	}
	return out;
}

const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const setOperand = (operand: Uint8Array, value: number) => viewOf(operand).setUint32(0, value, true);
const inPool = (n: CompoundFileNode) => n.path[0]!.toUpperCase() === 'OBJECTPOOL';
const rootStream = (nodes: readonly CompoundFileNode[], name: string) => nodes.find((n) => n.path.length === 1 && n.path[0]!.toUpperCase() === name.toUpperCase() && n.data);

/** The storage at a position of the `Data` stream. */
function objectAt(data: Uint8Array, at: number, budget: { left: number }): { storage: Uint8Array; end: number } | undefined {
	if (at + HEADER > data.length) return undefined;
	const view = viewOf(data);
	const size = view.getInt32(at + 4, true);
	if (view.getUint16(at, true) !== HEADER || size <= HEADER || at + size > data.length) return undefined;
	const end = at + size;
	if (!(data[at + 2]! & 1)) return { storage: data.slice(at + HEADER, end), end };
	const length = size > COMPRESSED ? view.getUint32(at + HEADER, true) : 0;
	if (!length || length > MAX_OBJECT || length > budget.left) return undefined;
	budget.left -= length;
	try {
		const storage = inflateZlib(data.subarray(at + COMPRESSED, end), length, true);
		return storage.length === length ? { storage, end } : undefined;
	} catch (error) {
		if (error instanceof DocInflateError) return undefined;
		throw error;
	}
}

/** Give the objects of a decrypted document an `ObjectPool`. Objects that cannot be read stay where they are. */
export function restoreObjectPool(bytes: Uint8Array): Uint8Array {
	let ctx: StoryContext;
	let marks: ObjectMark[];
	try {
		ctx = openStoryContext(bytes);
		marks = objectMarks(ctx);
	} catch {
		return bytes;
	}
	const { data } = ctx;
	if (!data || !marks.length) return bytes;
	const { nodes, options } = listCompoundFile(bytes);
	if (nodes.some((n) => inPool(n) && n.path.length > 1)) return bytes;
	const kept = new Uint8Array(data);
	const names = new Map<number, number>();
	const budget = { left: MAX_TOTAL };
	const ranges: [number, number][] = [];
	const added: CompoundFileNode[] = [];
	for (const mark of marks) {
		if (!mark.operand || names.has(mark.location)) continue;
		const found = objectAt(data, mark.location, budget);
		if (!found) continue;
		let listed: ReturnType<typeof listCompoundFile>;
		try {
			listed = listCompoundFile(found.storage);
		} catch {
			continue;
		}
		const name = 0x6000_0001 + names.size;
		names.set(mark.location, name);
		ranges.push([mark.location, found.end]);
		added.push({ path: ['ObjectPool', `_${name}`], clsid: listed.options.rootClsid }, ...listed.nodes.map((n) => ({ ...n, path: ['ObjectPool', `_${name}`, ...n.path] })));
	}
	if (!names.size) return bytes;
	const operands = new Set<number>();
	for (const { operand, location } of marks) {
		const name = names.get(location);
		// Characters can share one stored operand.
		if (!operand || name === undefined || operands.has(operand.byteOffset)) continue;
		operands.add(operand.byteOffset);
		setOperand(operand, name);
	}
	// Empty the old records, and give back the space of those at the end.
	let end = kept.length;
	for (const [from, to] of ranges.sort((a, b) => b[1] - a[1])) {
		kept.fill(0, from, to);
		if (to === end) end = from;
	}
	rootStream(nodes, 'WordDocument')!.data = ctx.word;
	rootStream(nodes, 'Data')!.data = kept.subarray(0, end);
	return buildCompoundFile([...nodes.filter((n) => !inPool(n)), { path: ['ObjectPool'] }, ...added], options);
}

/** Move the objects of the `ObjectPool` into the `Data` stream, for RC4 CryptoAPI. */
export function packObjectPool(bytes: Uint8Array): Uint8Array {
	const { nodes, options } = listCompoundFile(bytes);
	if (!nodes.some(inPool)) return bytes;
	const refuse = (): never => { throw new UnsupportedOle2EditError('embedded-objects-would-stay-unencrypted'); };
	const names = new Set(nodes.filter((n) => inPool(n) && n.path.length === 2).map((n) => n.path[1]!));
	const rest = nodes.filter((n) => !inPool(n));
	if (!names.size) return buildCompoundFile(rest, options);
	let ctx: StoryContext;
	let marks: ObjectMark[];
	try {
		ctx = openStoryContext(bytes);
		marks = objectMarks(ctx);
	} catch {
		return refuse();
	}
	const stored = rootStream(rest, 'Data');
	const parts: Uint8Array[] = [stored?.data ?? new Uint8Array(0)];
	let size = parts[0]!.length;
	const places = new Map<number, number>();
	const operands = new Set<number>();
	for (const { operand, location } of marks) {
		const name = `_${location}`;
		const storage = nodes.find((n) => n.path.length === 2 && inPool(n) && n.path[1] === name);
		// An object without its storage has nothing to hide.
		if (!storage) continue;
		if (!operand) return refuse();
		if (operands.has(operand.byteOffset)) continue;
		operands.add(operand.byteOffset);
		let at = places.get(location);
		if (at === undefined) {
			at = size;
			places.set(location, at);
			names.delete(name);
			const file = buildCompoundFile(
				nodes.filter((n) => n.path.length > 2 && inPool(n) && n.path[1] === name).map((n) => ({ ...n, path: n.path.slice(2) })),
				storage.clsid ? { rootClsid: storage.clsid } : {},
			);
			const packed = zlibCompress(file);
			// Word does not find an object that did not shrink.
			if (COMPRESSED + packed.length >= file.length) return refuse();
			const header = new Uint8Array(COMPRESSED);
			const view = viewOf(header);
			view.setUint16(0, HEADER, true);
			header[2] = 1;
			view.setInt32(4, COMPRESSED + packed.length, true);
			view.setUint32(8, file.length, true);
			parts.push(header, packed);
			size += COMPRESSED + packed.length;
			if (size > 0x7fffffff) return refuse();
		}
		setOperand(operand, at);
	}
	// A storage no text refers to would be lost, and must not stay readable either.
	if (names.size) return refuse();
	const data = concatBytes(parts);
	if (stored) stored.data = data;
	else rest.push({ path: ['Data'], data });
	rootStream(rest, 'WordDocument')!.data = ctx.word;
	return buildCompoundFile(rest, options);
}
