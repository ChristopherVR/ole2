/**
 * Editable record trees for one persist object ([MS-PPT] 2.3.1 record framing).
 *
 * A persist object is parsed into nodes, changed, and written back with every
 * ancestor length recomputed. Atoms and containers whose payload does not
 * frame exactly are kept as opaque bytes, so an unchanged tree always encodes
 * to its original bytes.
 *
 * @module ppt/edit/record-node
 */

import { PptParseError } from '../record-stream.js';
import { OA } from '../record-types.js';

/** One record. `children` is set for containers, `data` for everything else. */
export interface PptNode {
	version: number;
	instance: number;
	type: number;
	data?: Uint8Array;
	children?: PptNode[];
	/** Stream offset this record was read from; undefined for new records. */
	offset?: number;
}

/** Work shared by every tree parsed for one operation. */
export interface NodeBudget {
	records: number;
}

export const DEFAULT_NODE_RECORDS = 200000;
const MAX_DEPTH = 128;

const isContainerHeader = (version: number, type: number): boolean =>
	version === 15 || type === OA.ClientTextbox;

/** True when [start, end) is an exact sequence of framed records. */
function framesExactly(view: DataView, start: number, end: number): boolean {
	let pos = start;
	while (pos < end) {
		if (end - pos < 8) return false;
		const length = view.getUint32(pos + 4, true);
		if (length > end - pos - 8) return false;
		pos += 8 + length;
	}
	return true;
}

/**
 * Parse the record at `offset`. Payload bytes are views on `bytes`; callers
 * replace `data` instead of writing into it.
 */
export function parseNode(
	bytes: Uint8Array,
	offset: number,
	budget: NodeBudget = { records: DEFAULT_NODE_RECORDS },
	baseOffset = 0,
): PptNode {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const read = (at: number, end: number, depth: number): { node: PptNode; next: number } => {
		if (--budget.records < 0) throw new PptParseError('PPT edit record budget exceeded');
		if (depth > MAX_DEPTH) throw new PptParseError('PPT edit record nesting exceeds limit');
		if (!Number.isSafeInteger(at) || at < 0 || end - at < 8)
			throw new PptParseError('Record header exceeds its owner');
		const packed = view.getUint16(at, true);
		const length = view.getUint32(at + 4, true);
		const dataEnd = at + 8 + length;
		if (dataEnd > end) throw new PptParseError('Record payload exceeds its owner');
		const node: PptNode = {
			version: packed & 15,
			instance: packed >>> 4,
			type: view.getUint16(at + 2, true),
			offset: at + baseOffset,
		};
		if (isContainerHeader(node.version, node.type) && framesExactly(view, at + 8, dataEnd)) {
			node.children = [];
			for (let pos = at + 8; pos < dataEnd; ) {
				const child = read(pos, dataEnd, depth + 1);
				node.children.push(child.node);
				pos = child.next;
			}
		} else node.data = bytes.subarray(at + 8, dataEnd);
		return { node, next: dataEnd };
	};
	return read(offset, bytes.length, 0).node;
}

/** Parse a run of sibling records, such as a binary tag payload. */
export function parseNodes(bytes: Uint8Array, budget?: NodeBudget): PptNode[] | undefined {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (!framesExactly(view, 0, bytes.length)) return undefined;
	const shared = budget ?? { records: DEFAULT_NODE_RECORDS };
	const nodes: PptNode[] = [];
	for (let pos = 0; pos < bytes.length; pos += 8 + view.getUint32(pos + 4, true))
		nodes.push(parseNode(bytes, pos, shared));
	return nodes;
}

function payloadLength(node: PptNode): number {
	if (!node.children) return node.data?.length ?? 0;
	return node.children.reduce((sum, child) => sum + 8 + payloadLength(child), 0);
}

/** Encode sibling records, recomputing every container length. */
export function encodeNodes(nodes: readonly PptNode[]): Uint8Array {
	const lengths = new Map<PptNode, number>();
	const measure = (node: PptNode): number => {
		const length = node.children
			? node.children.reduce((sum, child) => sum + 8 + measure(child), 0)
			: (node.data?.length ?? 0);
		lengths.set(node, length);
		return length;
	};
	const total = nodes.reduce((sum, node) => sum + 8 + measure(node), 0);
	if (total > 0x7fffffff) throw new PptParseError('PPT object is too large to encode');
	const out = new Uint8Array(total);
	const view = new DataView(out.buffer);
	let pos = 0;
	const write = (node: PptNode): void => {
		view.setUint16(pos, (node.version & 15) | ((node.instance & 0xfff) << 4), true);
		view.setUint16(pos + 2, node.type, true);
		view.setUint32(pos + 4, lengths.get(node)!, true);
		pos += 8;
		if (node.children) for (const child of node.children) write(child);
		else if (node.data) {
			out.set(node.data, pos);
			pos += node.data.length;
		}
	};
	for (const node of nodes) write(node);
	return out;
}

export const encodeNode = (node: PptNode): Uint8Array => encodeNodes([node]);
/** Encoded size of a record including its header. */
export const nodeSize = (node: PptNode): number => 8 + payloadLength(node);

export const atom = (type: number, data: Uint8Array, instance = 0, version = 0): PptNode => ({
	version,
	instance,
	type,
	data,
});
export const container = (type: number, children: PptNode[], instance = 0): PptNode => ({
	version: 15,
	instance,
	type,
	children,
});

/** Deep copy that shares no arrays with the source. */
export function cloneNode(node: PptNode): PptNode {
	return {
		version: node.version,
		instance: node.instance,
		type: node.type,
		...(node.children
			? { children: node.children.map(cloneNode) }
			: { data: new Uint8Array(node.data ?? []) }),
	};
}

export const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

/** Depth-first walk with the chain of ancestors, outermost first. */
export function* walk(
	node: PptNode,
	ancestors: readonly PptNode[] = [],
): Generator<{ node: PptNode; ancestors: readonly PptNode[] }> {
	yield { node, ancestors };
	if (!node.children) return;
	const inner = [...ancestors, node];
	for (const child of node.children) yield* walk(child, inner);
}

export function childOf(node: PptNode, type: number, instance?: number): PptNode | undefined {
	return node.children?.find(
		(child) => child.type === type && (instance === undefined || child.instance === instance),
	);
}
export const childrenOf = (node: PptNode, type: number): PptNode[] =>
	node.children?.filter((child) => child.type === type) ?? [];

/** Copy of an atom payload with one little-endian field replaced. */
export function patched(node: PptNode, change: (view: DataView) => void): void {
	const data = new Uint8Array(node.data ?? []);
	change(viewOf(data));
	node.data = data;
}
