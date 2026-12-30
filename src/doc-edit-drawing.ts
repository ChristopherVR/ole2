/**
 * The drawing part of the table stream as an editable tree: the drawing group
 * with its shape id clusters and picture store, then the drawing of the main
 * text and that of the headers ([MS-DOC] 2.9.172 OfficeArtContent,
 * [MS-ODRAW] 2.2.12 to 2.2.16, 2.2.46 to 2.2.49).
 *
 * @module doc-edit-drawing
 */
import { record } from './doc-edit-art.js';
import { refuse } from './doc-edit-error.js';
import { concatBytes } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';
import { ART, readArtRecord } from './doc-officeart.js';

export const DRAWINGS = 50;
const CLUSTER = 1024;
const MAX_DEPTH = 32;
const FDG = 0xf008;
const SPGR = 0xf009;

export interface ArtNode {
	ver: number;
	inst: number;
	type: number;
	/** Child records of a container. */
	children?: ArtNode[];
	/** Body of any other record. */
	data: Uint8Array;
}

const u32 = (v: number) => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24];
const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const leaf = (type: number, data: Uint8Array, inst = 0, ver = 0): ArtNode => ({ ver, inst, type, data });
const NO_BYTES = new Uint8Array(0);
export const container = (type: number, children: ArtNode[]): ArtNode => ({ ver: 15, inst: 0, type, children, data: NO_BYTES });

/** Read `[at, limit)` as records; the whole range must be covered so nothing is lost when it is written back. */
export function parseArt(bytes: Uint8Array, at: number, limit: number, budget: { left: number }, depth = 0): ArtNode[] {
	const out: ArtNode[] = [];
	while (at < limit) {
		const rec = readArtRecord(bytes, at, limit);
		if (!rec || depth > MAX_DEPTH || budget.left-- <= 0) return refuse('invalid-drawing');
		const node: ArtNode = { ver: rec.ver, inst: rec.inst, type: rec.type, data: NO_BYTES };
		if (rec.ver === 15 && rec.type !== ART.bstore) node.children = parseArt(bytes, rec.body, rec.end, budget, depth + 1);
		else if (rec.type === ART.bstore) node.children = parseArt(bytes, rec.body, rec.end, budget, depth + 1);
		else node.data = bytes.slice(rec.body, rec.end);
		out.push(node);
		at = rec.end;
	}
	return out;
}

export const writeArt = (node: ArtNode): Uint8Array =>
	record(node.type, node.children ? concatBytes(node.children.map(writeArt)) : node.data, node.inst, node.ver === 15, node.ver);

export const childOf = (node: ArtNode, type: number): ArtNode | undefined => node.children?.find((c) => c.type === type);

/** Position in the FSPA table a shape belongs to, and its text box, are stored in its client records. */
export interface ShapeEntry {
	/** SpContainer, or the group container of a group. */
	readonly node: ArtNode;
	/** Container of the drawing the shape is in. */
	readonly parent: ArtNode;
	readonly drawing: Drawing;
}

interface Drawing {
	/** 0 for the main text, 1 for headers. */
	readonly label: number;
	readonly node: ArtNode;
}

/** The container that describes a shape or group itself. */
export const headOf = (node: ArtNode): ArtNode => spOf(node) ?? refuse('invalid-drawing');

const spOf = (node: ArtNode): ArtNode | undefined => (node.type === ART.spContainer ? node : node.children?.find((c) => c.type === ART.spContainer));
export const shapeId = (node: ArtNode): number | undefined => {
	const fsp = spOf(node) && childOf(spOf(node)!, ART.fsp);
	return fsp && fsp.data.length >= 8 ? view(fsp.data).getUint32(0, true) : undefined;
};

export class DrawingEditor {
	readonly #group!: ArtNode;
	readonly #drawings: Drawing[] = [];

	constructor(src: EditSource) {
		const { ctx } = src;
		const at = ctx.pair(DRAWINGS);
		if (at.lcb === 0) {
			this.#group = container(ART.dggContainer, [leaf(ART.fdggBlock, Uint8Array.of(...u32(CLUSTER), ...u32(1), ...u32(0), ...u32(0)))]);
			return;
		}
		if (at.fc > ctx.table.length || at.lcb > ctx.table.length - at.fc) refuse('invalid-drawing');
		const bytes = ctx.table.subarray(at.fc, at.fc + at.lcb);
		const budget = { left: ctx.limits.maxRecords };
		const group = readArtRecord(bytes, 0, bytes.length);
		if (group?.type !== ART.dggContainer) return refuse('invalid-drawing');
		this.#group = parseArt(bytes, 0, group.end, budget)[0]!;
		for (let pos = group.end; pos < bytes.length;) {
			const rec = readArtRecord(bytes, pos + 1, bytes.length);
			if (rec?.type !== ART.dgContainer) return refuse('invalid-drawing');
			this.#drawings.push({ label: bytes[pos]!, node: parseArt(bytes, pos + 1, rec.end, budget)[0]! });
			pos = rec.end;
		}
	}

	bytes(): Uint8Array {
		return concatBytes([writeArt(this.#group), ...this.#drawings.flatMap((d) => [Uint8Array.of(d.label), writeArt(d.node)])]);
	}

	#fdgg(): Uint8Array {
		const block = childOf(this.#group, ART.fdggBlock);
		if (!block || block.data.length < 16 || (block.data.length - 16) % 8 !== 0) return refuse('invalid-drawing');
		return block.data;
	}

	/** Shapes with an id of their own, outermost first. */
	find(spid: number): ShapeEntry | undefined {
		for (const drawing of this.#drawings) {
			const parent = childOf(drawing.node, ART.spgrContainer);
			// The first child describes the drawing's own coordinate space.
			const node = parent?.children?.slice(1).find((c) => shapeId(c) === spid);
			if (parent && node) return { node, parent, drawing };
		}
		return undefined;
	}

	/** Nodes from `top` down to the shape or group with an id. */
	path(top: ArtNode, spid: number): ArtNode[] | undefined {
		if (shapeId(top) === spid) return [top];
		if (top.type !== ART.spgrContainer) return undefined;
		for (const child of top.children!.slice(1)) {
			const below = this.path(child, spid);
			if (below) return [top, ...below];
		}
		return undefined;
	}

	/** Every shape container of the main (0) or header (1) drawing, nested ones included. */
	shapes(label: number): ArtNode[] {
		const out: ArtNode[] = [];
		const walk = (node: ArtNode) => {
			if (node.type === ART.spContainer) out.push(node);
			node.children?.forEach(walk);
		};
		for (const d of this.#drawings) if (d.label === label) walk(d.node);
		return out;
	}

	#drawing(label: number): Drawing {
		const known = this.#drawings.find((d) => d.label === label);
		if (known) return known;
		const id = 1 + this.#drawings.reduce((n, d) => Math.max(n, childOf(d.node, FDG)?.inst ?? 0), 0);
		const drawing: Drawing = {
			label,
			node: container(ART.dgContainer, [
				leaf(FDG, Uint8Array.of(...u32(0), ...u32(0)), id),
				container(ART.spgrContainer, []),
			]),
		};
		this.#drawings.push(drawing);
		this.#drawings.sort((a, b) => a.label - b.label);
		const fdgg = this.#fdgg();
		view(fdgg).setUint32(12, view(fdgg).getUint32(12, true) + 1, true);
		const patriarch = this.allocate(drawing);
		childOf(drawing.node, ART.spgrContainer)!.children!.push(container(ART.spContainer, [
			leaf(SPGR, new Uint8Array(16), 0, 1),
			leaf(ART.fsp, Uint8Array.of(...u32(patriarch), 5, 0, 0, 0), 0, 2), // a group, the topmost one
		]));
		return drawing;
	}

	/** A new shape id from a cluster of 1024 the drawing owns ([MS-ODRAW] 2.2.46 OfficeArtIDCL). */
	allocate(drawing: Drawing): number {
		const block = childOf(this.#group, ART.fdggBlock)!;
		const fdg = childOf(drawing.node, FDG);
		if (!fdg || fdg.data.length < 8) return refuse('invalid-drawing');
		let fdgg = this.#fdgg();
		let cluster = -1;
		for (let i = 0; 16 + i * 8 < fdgg.length; i++) {
			if (view(fdgg).getUint32(16 + i * 8, true) === fdg.inst && view(fdgg).getUint32(20 + i * 8, true) < CLUSTER) cluster = i;
		}
		if (cluster < 0) {
			fdgg = concatBytes([fdgg, Uint8Array.of(...u32(fdg.inst), ...u32(0))]);
			block.data = fdgg;
			cluster = (fdgg.length - 16) / 8 - 1;
			view(fdgg).setUint32(4, cluster + 2, true);
		}
		const used = view(fdgg).getUint32(20 + cluster * 8, true);
		const id = (cluster + 1) * CLUSTER + used;
		view(fdgg).setUint32(20 + cluster * 8, used + 1, true);
		view(fdgg).setUint32(0, Math.max(view(fdgg).getUint32(0, true), id + 1), true);
		view(fdgg).setUint32(8, view(fdgg).getUint32(8, true) + 1, true);
		view(fdg.data).setUint32(0, view(fdg.data).getUint32(0, true) + 1, true);
		view(fdg.data).setUint32(4, id, true);
		return id;
	}

	/** Add a shape to the main (0) or header (1) drawing. */
	add(label: number, make: (spid: number) => ArtNode): number {
		const drawing = this.#drawing(label);
		const spid = this.allocate(drawing);
		(childOf(drawing.node, ART.spgrContainer) ?? refuse('invalid-drawing')).children!.push(make(spid));
		return spid;
	}

	/** Take in a shape or group of another document, on top of the others; returns what became of the numbers in it. */
	adopt(label: number, node: ArtNode): Map<number, number> {
		const drawing = this.#drawing(label), numbers = new Map<number, number>();
		const walk = (n: ArtNode) => {
			const fsp = n.type === ART.spContainer ? childOf(n, ART.fsp) : undefined;
			if (fsp) {
				if (fsp.data.length < 8) refuse('invalid-drawing');
				const spid = this.allocate(drawing), v = view(fsp.data);
				numbers.set(v.getUint32(0, true), spid);
				v.setUint32(0, spid, true);
			}
			n.children?.forEach(walk);
		};
		walk(node);
		(childOf(drawing.node, ART.spgrContainer) ?? refuse('invalid-drawing')).children!.push(node);
		return numbers;
	}

	remove(entry: ShapeEntry): void {
		entry.parent.children!.splice(entry.parent.children!.indexOf(entry.node), 1);
		const count = (node: ArtNode): number => (node.type === ART.spContainer ? 1 : 0) + (node.children ?? []).reduce((n, c) => n + count(c), 0);
		this.uncount(entry.drawing, count(entry.node));
	}

	/** Take shapes off the counts of a drawing. */
	uncount(drawing: Drawing, gone: number): void {
		const fdg = childOf(drawing.node, FDG)!;
		const fdgg = this.#fdgg();
		view(fdg.data).setUint32(0, Math.max(1, view(fdg.data).getUint32(0, true) - gone), true);
		view(fdgg).setUint32(8, Math.max(1, view(fdgg).getUint32(8, true) - gone), true);
	}

	/** Entries of the picture store. */
	get store(): readonly ArtNode[] { return childOf(this.#group, ART.bstore)?.children ?? []; }

	/** Add a picture store entry and return its one-based index. */
	addToStore(entry: Uint8Array): number {
		let store = childOf(this.#group, ART.bstore);
		if (!store) {
			store = container(ART.bstore, []);
			this.#group.children!.splice(this.#group.children!.findIndex((c) => c.type === ART.fdggBlock) + 1, 0, store);
		}
		store.children!.push(...parseArt(entry, 0, entry.length, { left: 1 }));
		store.inst = store.children!.length;
		return store.inst;
	}

	/**
	 * Keep only the stored pictures that a shape property names, renumber the names,
	 * and pass each kept entry to `visit`.
	 */
	packStore(visit: (entry: ArtNode) => void): void {
		const store = childOf(this.#group, ART.bstore);
		if (!store) return;
		const uses: { view: DataView; at: number; index: number }[] = [];
		const walk = (node: ArtNode) => {
			if (node.type === ART.fopt || node.type === ART.secondaryFopt || node.type === ART.tertiaryFopt) {
				for (let i = 0, at = 0; i < node.inst && at + 6 <= node.data.length; i++, at += 6) {
					const id = view(node.data).getUint16(at, true);
					// fBid without fComplex: the value is an index into the picture store.
					if ((id & 0xc000) === 0x4000) uses.push({ view: view(node.data), at: at + 2, index: view(node.data).getUint32(at + 2, true) });
				}
			}
			node.children?.forEach(walk);
		};
		walk(this.#group);
		for (const d of this.#drawings) walk(d.node);
		const live = new Set(uses.map((u) => u.index));
		const place = new Map<number, number>();
		const kept = store.children!.filter((_, i) => live.has(i + 1) && place.set(i + 1, place.size + 1));
		for (const u of uses) u.view.setUint32(u.at, place.get(u.index) ?? 0, true);
		kept.forEach(visit);
		store.children = kept;
		store.inst = kept.length;
		if (!kept.length) this.#group.children!.splice(this.#group.children!.indexOf(store), 1);
	}

	/** Change how many shapes use a stored picture. */
	countReference(index: number, by: number): void {
		const entry = this.store[index - 1];
		if (entry?.type !== ART.fbse || entry.data.length < 36) return;
		view(entry.data).setUint32(24, Math.max(0, view(entry.data).getUint32(24, true) + by), true);
	}
}
