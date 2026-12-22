/**
 * The OfficeArt drawing of one sheet and the workbook's drawing group as record
 * trees.
 *
 * A sheet's `MSODRAWING` records hold one `OfficeArtDgContainer` cut into
 * pieces: after the client data of a shape comes its `OBJ` (and the records of
 * an embedded chart), after a client text box its `TXO`. `XlsDrawing` joins the
 * pieces into one tree, keeps those host records with the atom they follow and
 * cuts the tree again when it is written. `XlsDrawingGroup` does the same for
 * `MSODRAWINGGROUP`, which allocates shape ids and stores the pictures.
 *
 * @module legacy-excel-drawing
 */
import { emptyGroup } from './legacy-excel-comment-edit.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	rec,
	refuse,
	splitRecord,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { PptParseError } from './legacy-ppt-record-stream.js';
import {
	atom,
	childOf,
	container,
	encodeNode,
	parseNode,
	walk,
	type PptNode,
} from './ppt/edit/record-node.js';
import { getProps } from './ppt/edit/shape-props.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';
import { buildBlip, buildFbse, pictureUid } from './ppt/writer/blip-writer.js';
import type { WPictureData } from './ppt/writer/write-model.js';

export type ArtNode = PptNode;

const MSODRAWING = 0x00ec;
const MSODRAWINGGROUP = 0x00eb;
const MSODRAWINGSELECTION = 0x00ed;
const OBJ = 0x005d;
const TXO = 0x01b6;
const CONTINUE = 0x003c;
const SST = 0x00fc;
const BOF = 0x0809;
const EOF = 0x000a;
/** Records after the objects of a chart or sheet, in case it has none yet. */
const AFTER_OBJECTS = [0x1001, 0x0866, 0x001c, 0x00b0, 0x0050, 0x023e];
const CLUSTER = 1024;
const MAX_DRAWING = 0x0ffe;
const MAX_SHAPE = 0x03ffd7ff;
const FBSE_SIZE = 36;
const CONNECTOR_RULE = 0xf012;
const ARC_RULE = 0xf014;
const CALLOUT_RULE = 0xf017;
/** Properties that name a picture of the store. */
const PICTURE_PROPERTIES = [260, 390, 453];

/** Run code over the shared OfficeArt helpers, reporting their failures as refusals. */
export function art<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof PptParseError || error instanceof PptEditRefusal)
			refuse('drawing-layout-not-supported');
		throw error;
	}
}

/** One shape of a drawing with the object it belongs to. */
export interface DrawingShape {
	/** `OfficeArtSpContainer`. */
	node: ArtNode;
	/** The container to remove with the shape: itself, or the group it leads. */
	owner: ArtNode;
	/** Nested in a group, so its position is relative to that group. */
	grouped: boolean;
	/** Every enclosing group, innermost first: its own shape and its container. */
	groups: Pick<DrawingShape, 'node' | 'owner'>[];
	/** The container that holds `owner`. */
	parent: ArtNode;
	obj?: XlsRec;
	/** Records after `OBJ`, such as the substream of a chart. */
	host: XlsRec[];
}

/** What an end of a connector is attached to; shape 0 for nothing. */
export interface ConnectorEnd {
	shape: number;
	site: number;
}

export const objectType = (obj: XlsRec | undefined): number | undefined =>
	obj && obj.data.length >= 8 ? viewOf(obj.data).getUint16(4, true) : undefined;
export const objectId = (obj: XlsRec): number => viewOf(obj.data).getUint16(6, true);

/** Number of `CONTINUE` records a `TXO` owns: its characters, then its formatting runs. */
function textSpan(records: readonly XlsRec[], at: number): number {
	const { data } = records[at]!;
	if (data.length < 14) refuse('malformed-records');
	const view = viewOf(data);
	let characters = view.getUint16(10, true);
	let runs = view.getUint16(12, true);
	let next = at + 1;
	while (characters > 0 && records[next]?.op === CONTINUE) {
		const part = records[next]!.data;
		characters -= part[0]! & 1 ? (part.length - 1) >> 1 : part.length - 1;
		next++;
	}
	while (runs > 0 && records[next]?.op === CONTINUE) runs -= records[next++]!.data.length;
	return next - at;
}

export class XlsDrawing {
	/** `OfficeArtDgContainer`, or undefined while the sheet has no objects. */
	root: ArtNode | undefined;
	/** Host records after each client data or client text box atom. */
	readonly hosts = new Map<ArtNode, XlsRec[]>();
	#start = -1;
	#end = -1;

	/** `records` is one sheet substream, from `BOF` to `EOF`. */
	constructor(readonly records: XlsRec[]) {
		const parts = this.#parts();
		if (!parts.length) return;
		const bytes = new ByteWriter();
		const ends = new Map<number, XlsRec[]>();
		for (const part of parts) {
			for (const data of part.data) bytes.bytes(data);
			if (part.host.length) ends.set(bytes.length, part.host);
		}
		const joined = bytes.done();
		const root = art(() => parseNode(joined, 0));
		if (root.type !== OA.DgContainer || !root.children || sizeOf(root) !== joined.length)
			refuse('drawing-layout-not-supported');
		for (const { node } of walk(root)) {
			if (node.type !== OA.ClientData && node.type !== OA.ClientTextbox) continue;
			const end = node.offset! + sizeOf(node);
			const host = ends.get(end);
			if (!host) continue;
			this.hosts.set(node, host);
			ends.delete(end);
		}
		if (ends.size) refuse('drawing-layout-not-supported');
		this.root = root;
		if (this.#header().data?.length !== 8 || !this.#shapes().children?.length)
			refuse('drawing-layout-not-supported');
	}

	/** `MSODRAWING` payloads, each with the host records up to the next one. */
	#parts(): { data: Uint8Array[]; host: XlsRec[] }[] {
		const { records } = this;
		const parts: { data: Uint8Array[]; host: XlsRec[] }[] = [];
		let depth = 0;
		for (let at = 0; at < records.length; at++) {
			const record = records[at]!;
			if (record.op === BOF) depth++;
			if (record.op === EOF) depth--;
			const last = parts.at(-1);
			if (depth === 1 && record.op === MSODRAWING) {
				if (this.#start < 0) this.#start = at;
				else if (this.#end !== at) refuse('drawing-layout-not-supported');
				parts.push({ data: [record.data], host: [] });
				this.#end = at + 1;
				continue;
			}
			if (!last || this.#end !== at) continue;
			const nested = depth > 1 || (depth === 1 && record.op === EOF);
			if (nested) {
				if (!last.host.length) refuse('drawing-layout-not-supported');
				last.host.push(record);
				this.#end = at + 1;
			} else if (record.op === CONTINUE) {
				// Old Excel versions continue a long drawing after the object it was cut at.
				if (last.host.length) parts.push({ data: [record.data], host: [] });
				else last.data.push(record.data);
				this.#end = at + 1;
			} else if (record.op === OBJ) {
				last.host.push(record);
				this.#end = at + 1;
			} else if (record.op === TXO) {
				const span = textSpan(records, at);
				last.host.push(...records.slice(at, at + span));
				at += span - 1;
				this.#end = at + 1;
			}
			if (depth === 0) break;
		}
		return parts;
	}

	#header(): ArtNode {
		return childOf(this.root!, OA.Dg) ?? refuse('drawing-layout-not-supported');
	}
	/** The group that holds the root shape and every top-level shape. */
	#shapes(): ArtNode {
		return childOf(this.root!, OA.SpgrContainer) ?? refuse('drawing-layout-not-supported');
	}

	get id(): number {
		return this.#header().instance;
	}

	/** Every shape but the root one, in drawing order. */
	shapes(): DrawingShape[] {
		if (!this.root) return [];
		const out: DrawingShape[] = [];
		const top = this.#shapes();
		const collect = (group: ArtNode, parent: ArtNode, groups: DrawingShape['groups']): void => {
			const leader = group.children?.[0];
			const inner = group === top || !leader ? groups : [{ node: leader, owner: group }, ...groups];
			(group.children ?? []).forEach((child, index) => {
				// The first shape of a group is the group itself.
				if (child.type === OA.SpgrContainer) return collect(child, group, inner);
				if (child.type !== OA.SpContainer || !child.children) return;
				if (group === top && index === 0) return;
				const leads = group !== top && index === 0;
				const own = leads ? groups : inner;
				const data = childOf(child, OA.ClientData);
				const host = (data && this.hosts.get(data)) ?? [];
				const obj = host[0]?.op === OBJ ? host[0] : undefined;
				out.push({
					node: child,
					owner: leads ? group : child,
					grouped: own.length > 0,
					groups: own,
					parent: leads ? parent : group,
					...(obj ? { obj } : {}),
					host: obj ? host.slice(1) : host,
				});
			});
		};
		collect(top, top, []);
		return out;
	}

	/** The shape of an object id. */
	find(id: number): DrawingShape | undefined {
		return this.shapes().find((shape) => shape.obj && objectId(shape.obj) === id);
	}

	/** An object id no other object of the sheet has. */
	newObjectId(): number {
		const used = new Set(this.shapes().flatMap((shape) => (shape.obj ? [objectId(shape.obj)] : [])));
		const next = Math.max(0, ...used) + 1;
		if (next <= 0x7fff) return next;
		for (let id = 1; id <= 0x7fff; id++) if (!used.has(id)) return id;
		return refuse('object-limit');
	}

	/** Start a drawing with its root shape. */
	create(drawing: number, shape: number): void {
		const root = container(OA.SpContainer, [
			atom(OA.FSPGR, new Uint8Array(16), 0, 1),
			atom(OA.FSP, new ByteWriter().u32(shape).u32(5).done(), 0, 2),
		]);
		this.root = container(OA.DgContainer, [
			atom(OA.Dg, new ByteWriter().u32(1).u32(shape).done(), drawing),
			container(OA.SpgrContainer, [root]),
		]);
	}

	/** Append a top-level shape. `host` starts with its `OBJ`. */
	add(node: ArtNode, shape: number, host: XlsRec[]): void {
		this.#shapes().children!.push(node);
		const data = childOf(node, OA.ClientData);
		if (data) this.hosts.set(data, host);
		this.count(1, shape);
	}

	/**
	 * Remove a shape with everything inside it, and a group that would be empty
	 * without it. Connectors let go of the shape. Returns the removed shape nodes.
	 */
	remove(shape: DrawingShape): ArtNode[] {
		if (shape.grouped && shape.parent.children!.length <= 2) {
			const group = this.shapes().find((item) => item.owner === shape.parent);
			return this.remove(group ?? refuse('drawing-layout-not-supported'));
		}
		const { children } = shape.parent;
		const at = children!.indexOf(shape.owner);
		if (at < 0) refuse('drawing-layout-not-supported');
		children!.splice(at, 1);
		const removed = [...walk(shape.owner)]
			.map(({ node }) => node)
			.filter((node) => node.type === OA.SpContainer);
		this.release(new Set(removed.map(shapeId)));
		this.count(-removed.length);
		return removed;
	}

	#solver(): ArtNode | undefined {
		return childOf(this.root!, OA.SolverContainer);
	}
	/** Connector rules: which shapes the ends of a connector are attached to. */
	connections(): { rule: ArtNode; connector: number; ends: ConnectorEnd[] }[] {
		if (!this.root) return [];
		return (this.#solver()?.children ?? []).flatMap((rule) => {
			if (rule.type !== CONNECTOR_RULE || rule.data?.length !== 24) return [];
			const view = viewOf(rule.data);
			const end = (at: number): ConnectorEnd => ({
				shape: view.getUint32(at, true),
				site: view.getUint32(at + 12, true),
			});
			return [{ rule, connector: view.getUint32(12, true), ends: [end(4), end(8)] }];
		});
	}
	/**
	 * Attach the ends of a connector, or detach them where `end` is undefined.
	 * Excel takes a connector without a rule for a plain shape, so only a removed
	 * one, with no `ends` at all, loses its rule.
	 */
	connect(connector: number, ends: readonly (ConnectorEnd | undefined)[]): void {
		const drawing = this.root!;
		let solver = this.#solver();
		const old = this.connections().find((item) => item.connector === connector)?.rule;
		if (solver && old) solver.children = solver.children!.filter((rule) => rule !== old);
		const [from, to] = ends;
		if (ends.length) {
			if (!solver?.children) {
				solver = container(OA.SolverContainer, []);
				drawing.children!.push(solver);
			}
			const last = solver.children!.reduce((max, { data }) => (data && data.length >= 4 ? Math.max(max, viewOf(data).getUint32(0, true)) : max), 0);
			const data = new ByteWriter().u32(last + 1).u32(from?.shape ?? 0).u32(to?.shape ?? 0).u32(connector);
			solver.children!.push(atom(CONNECTOR_RULE, data.u32(from?.site ?? 0xffffffff).u32(to?.site ?? 0xffffffff).done(), 0, 1));
		}
		this.#tidy();
	}
	/** Take shapes that are gone out of the drawing's rules. */
	release(removed: ReadonlySet<number>): void {
		for (const { connector, ends } of this.connections()) {
			if (!removed.has(connector) && !ends.some((end) => removed.has(end.shape))) continue;
			this.connect(connector, removed.has(connector) ? [] : ends.map((end) => (removed.has(end.shape) || !end.shape ? undefined : end)));
		}
		const solver = this.#solver();
		if (solver?.children)
			solver.children = solver.children.filter(({ type, data }) => {
				const single = type === ARC_RULE || type === CALLOUT_RULE;
				return !single || !data || data.length < 8 || !removed.has(viewOf(data).getUint32(4, true));
			});
		this.#tidy();
	}
	#tidy(): void {
		const solver = this.#solver();
		if (!solver?.children) return;
		solver.instance = solver.children.length;
		if (!solver.children.length) this.root!.children = this.root!.children!.filter((node) => node !== solver);
	}

	/** Change the shape count and note the id used last. */
	count(delta: number, last?: number): void {
		const header = this.#header();
		const data = header.data!.slice();
		const view = viewOf(data);
		view.setUint32(0, Math.max(0, view.getUint32(0, true) + delta), true);
		if (last !== undefined) view.setUint32(4, last, true);
		header.data = data;
	}

	/** Records of the drawing with its host records. */
	#encode(): XlsRec[] {
		if (!this.root) return [];
		const bytes = art(() => encodeNode(this.root!));
		const out: XlsRec[] = [];
		let position = 0;
		let cut = 0;
		const emit = (host: readonly XlsRec[]): void => {
			if (position > cut) out.push(...splitRecord(MSODRAWING, bytes.slice(cut, position)));
			cut = position;
			out.push(...host);
		};
		const visit = (node: ArtNode): void => {
			position += 8 + (node.children ? 0 : (node.data?.length ?? 0));
			node.children?.forEach(visit);
			const host = this.hosts.get(node);
			if (host?.length) emit(host);
		};
		visit(this.root);
		emit([]);
		return out;
	}

	/** Put the drawing back into the sheet's records. */
	write(): void {
		const { records } = this;
		const parts = this.#encode();
		let start = this.#start;
		let span = this.#end - this.#start;
		if (start < 0) {
			let depth = 0;
			start = records.findIndex(({ op }) => {
				if (op === BOF) depth++;
				if (op === EOF) depth--;
				return depth === 1 && AFTER_OBJECTS.includes(op);
			});
			if (start < 0) refuse('malformed-records');
			span = 0;
		}
		records.splice(start, span, ...parts);
		this.#start = start;
		this.#end = start + parts.length;
		// The selected shapes may be gone or have moved.
		if (records[this.#end]?.op === MSODRAWINGSELECTION) records.splice(this.#end, 1);
	}
}

/** Encoded size of a node without encoding it. */
function sizeOf(node: ArtNode): number {
	if (!node.children) return 8 + (node.data?.length ?? 0);
	return node.children.reduce((sum, child) => sum + sizeOf(child), 8);
}

export function shapeId(shape: ArtNode): number {
	const data = childOf(shape, OA.FSP)?.data;
	if (!data || data.length < 8) refuse('drawing-layout-not-supported');
	return viewOf(data).getUint32(0, true);
}
export function setShapeId(shape: ArtNode, id: number): void {
	const node = childOf(shape, OA.FSP);
	if (!node?.data || node.data.length < 8) refuse('drawing-layout-not-supported');
	node.data = node.data.slice();
	viewOf(node.data).setUint32(0, id, true);
}

/** The workbook's `MSODRAWINGGROUP`: shape id clusters, counters and the picture store. */
export class XlsDrawingGroup {
	readonly root: ArtNode;
	readonly #clusters: { drawing: number; used: number }[] = [];
	#shapes: number;
	#drawings: number;
	#last: number;

	constructor(readonly globals: XlsRec[]) {
		const out = new ByteWriter();
		let inside = false;
		for (const { op, data } of globals) {
			inside = op === MSODRAWINGGROUP || (inside && op === CONTINUE);
			if (inside) out.bytes(data);
		}
		const joined = out.length ? out.done() : emptyGroup();
		this.root = art(() => parseNode(joined, 0));
		const { data } = this.#header();
		if (this.root.type !== OA.DggContainer || !data || data.length < 16 || data.length % 8)
			refuse('drawing-layout-not-supported');
		const view = viewOf(data);
		this.#last = view.getUint32(0, true);
		this.#shapes = view.getUint32(8, true);
		this.#drawings = view.getUint32(12, true);
		for (let at = 16; at < data.length; at += 8)
			this.#clusters.push({ drawing: view.getUint32(at, true), used: view.getUint32(at + 4, true) });
	}

	#header(): ArtNode {
		return childOf(this.root, OA.Dgg) ?? refuse('drawing-layout-not-supported');
	}

	/** Reserve one shape id of a drawing. */
	shape(drawing: number): number {
		let index = this.#clusters.findIndex((item) => item.drawing === drawing && item.used < CLUSTER);
		if (index < 0) index = this.#clusters.push({ drawing, used: 0 }) - 1;
		const id = (index + 1) * CLUSTER + this.#clusters[index]!.used++;
		if (id > MAX_SHAPE) refuse('drawing-limit');
		this.#last = Math.max(this.#last, id + 1);
		this.#shapes++;
		return id;
	}

	/** Start a drawing; returns its id and the id of its root shape. */
	drawing(): { drawing: number; shape: number } {
		const drawing = this.#clusters.reduce((max, item) => Math.max(max, item.drawing), 0) + 1;
		if (drawing > MAX_DRAWING) refuse('drawing-limit');
		this.#drawings++;
		return { drawing, shape: this.shape(drawing) };
	}

	/** Give `drawing` one more shape, starting the drawing when the sheet has none. */
	reserve(drawing: XlsDrawing): number {
		if (!drawing.root) {
			const ids = this.drawing();
			drawing.create(ids.drawing, ids.shape);
		}
		return this.shape(drawing.id);
	}

	forget(shapes: number): void {
		this.#shapes = Math.max(0, this.#shapes - shapes);
	}

	#store(): ArtNode | undefined {
		return childOf(this.root, OA.BStoreContainer);
	}
	/** Store entries; a shape's picture index is one-based. */
	entries(): readonly ArtNode[] {
		return this.#store()?.children ?? [];
	}

	/** Store a picture and return its index. An identical picture is shared. */
	addPicture(picture: WPictureData): number {
		const uid = pictureUid(picture);
		const entries = this.entries();
		const found = entries.findIndex(({ type, data }) => {
			if (type !== OA.FBSE || !data || data.length <= FBSE_SIZE) return false;
			return viewOf(data).getUint32(24, true) > 0 && uid.every((byte, i) => data[2 + i] === byte);
		});
		if (found >= 0) {
			this.retain(found + 1, 1);
			return found + 1;
		}
		const blip = buildBlip(picture, uid);
		const entry = art(() => parseNode(buildFbse(picture, uid, 0, blip.length), 0));
		entry.data = new ByteWriter().bytes(entry.data!).bytes(blip).done();
		let store = this.#store();
		if (!store) {
			store = container(OA.BStoreContainer, []);
			this.root.children!.splice(this.root.children!.indexOf(this.#header()) + 1, 0, store);
		}
		const free = entries.findIndex(isFree);
		if (free >= 0) store.children![free] = entry;
		else store.children!.push(entry);
		if (store.children!.length > 0x0fff) refuse('picture-limit');
		store.instance = store.children!.length;
		return free >= 0 ? free + 1 : store.children!.length;
	}

	/** Change how many shapes use a picture. */
	retain(index: number, delta: number): void {
		const entry = this.entries()[index - 1];
		if (entry?.type !== OA.FBSE || !entry.data || entry.data.length < FBSE_SIZE) return;
		entry.data = entry.data.slice();
		const view = viewOf(entry.data);
		view.setUint32(24, Math.max(0, view.getUint32(24, true) + delta), true);
	}

	/**
	 * Empty the slots of pictures that no shape in `drawings` uses. Slots keep
	 * their position, because shapes refer to them by index.
	 */
	release(index: number, drawings: Iterable<ArtNode>): void {
		this.retain(index, -1);
		const entry = this.entries()[index - 1];
		if (entry?.type !== OA.FBSE || !entry.data || entry.data.length < FBSE_SIZE) return;
		if (viewOf(entry.data).getUint32(24, true) > 0) return;
		for (const root of drawings) {
			for (const { node } of walk(root)) {
				if (node.type !== OA.SpContainer || !node.children) continue;
				if (PICTURE_PROPERTIES.some((id) => getProps(node, id).includes(index))) {
					this.retain(index, 1);
					return;
				}
			}
		}
		const store = this.#store()!;
		store.children![index - 1] = atom(OA.FBSE, new Uint8Array(FBSE_SIZE), 0, 2);
		while (store.children!.length && isFree(store.children!.at(-1)!)) store.children!.pop();
		store.instance = store.children!.length;
		if (!store.children!.length)
			this.root.children = this.root.children!.filter((child) => child !== store);
	}

	write(): void {
		const header = new ByteWriter()
			.u32(this.#last)
			.u32(this.#clusters.length + 1)
			.u32(this.#shapes)
			.u32(this.#drawings);
		for (const { drawing, used } of this.#clusters) header.u32(drawing).u32(used);
		this.#header().data = header.done();
		const bytes = art(() => encodeNode(this.root));
		const parts: XlsRec[] = [];
		for (let at = 0; at < bytes.length; at += MAX_RECORD_DATA) {
			// Two records of this type, then continuations (MS-XLS 2.1.7.20.3).
			const op = parts.length < 2 ? MSODRAWINGGROUP : CONTINUE;
			parts.push(rec(op, bytes.slice(at, at + MAX_RECORD_DATA)));
		}
		const { globals } = this;
		let inside = false;
		let at = -1;
		const kept: XlsRec[] = [];
		for (const record of globals) {
			inside = record.op === MSODRAWINGGROUP || (inside && record.op === CONTINUE);
			if (!inside) kept.push(record);
			else if (at < 0) at = kept.length;
		}
		if (at < 0) at = kept.findIndex((record) => record.op === SST);
		if (at < 0) at = kept.length - 1;
		kept.splice(at, 0, ...parts);
		globals.splice(0, globals.length, ...kept);
	}
}

/** A store slot without a picture. */
const isFree = ({ type, data }: ArtNode): boolean =>
	type === OA.FBSE &&
	data?.length === FBSE_SIZE &&
	viewOf(data).getUint32(20, true) === 0 &&
	viewOf(data).getUint32(24, true) === 0;
