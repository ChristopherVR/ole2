/**
 * Adds, moves and removes nodes of SmartArt in the data part of its OOXML copy
 * (ECMA-376 part 1, 21.4.3). PowerPoint makes the presentation points of new
 * nodes itself when it lays the graphic out; those of removed nodes go with them.
 *
 * @module ppt/ooxml/smart-art-nodes
 */

import { refuse } from '../edit/text-body.js';
import type { ShapeCopy } from './shape-copy.js';
import { Diagram } from './smart-art.js';
import { numberNodes } from './smart-art-numbers.js';
import { writeTextXml } from './text-xml.js';
import { attribute, child, childrenNamed, element, isElement, setAttribute, type XmlElement } from './xml.js';

/** Where a node goes: next to another one, or as the last one below it. */
export type PptSmartArtPlace = { readonly before: string } | { readonly after: string } | { readonly below: string };

/** The nodes of a graphic as a tree whose edges are the connections that place them. */
class NodeTree {
	readonly #copy: ShapeCopy;
	readonly #diagram: Diagram;
	readonly #points: XmlElement;
	readonly #links: XmlElement;
	/** Links below each node, in order. */
	readonly #below = new Map<string, XmlElement[]>();
	readonly #above = new Map<string, XmlElement>();
	readonly #root: string;

	constructor(copy: ShapeCopy) {
		this.#copy = copy;
		this.#diagram = new Diagram(copy);
		const { root } = this.#diagram.xml;
		this.#points = child(root, 'dgm:ptLst') ?? refuse('SmartArt has no list of points');
		this.#links = child(root, 'dgm:cxnLst') ?? refuse('SmartArt has no list of connections');
		this.#root = attribute(this.#diagram.root, 'modelId')!;
		for (const link of childrenNamed(this.#links, 'dgm:cxn')) {
			if ((attribute(link, 'type') ?? 'parOf') !== 'parOf') continue;
			const [from, to] = [attribute(link, 'srcId') ?? '', attribute(link, 'destId') ?? ''];
			if (this.#above.has(to)) refuse('SmartArt places a node twice');
			this.#above.set(to, link);
			const list = this.#below.get(from);
			if (list) list.push(link);
			else this.#below.set(from, [link]);
		}
		for (const list of this.#below.values()) list.sort((a, b) => order(a, 'srcOrd') - order(b, 'srcOrd'));
		const nodes = this.#diagram.nodes();
		if (nodes.length !== this.#above.size) refuse('SmartArt has nodes that belong nowhere');
	}
	#link(id: string): XmlElement {
		return this.#above.get(id) ?? refuse('SmartArt has no such node');
	}
	parent(id: string): string {
		return attribute(this.#link(id), 'srcId')!;
	}
	children(id: string): string[] {
		return (this.#below.get(id) ?? []).map((link) => attribute(link, 'destId')!);
	}
	get root(): string {
		return this.#root;
	}
	/** Parent and position that a place stands for. */
	at(place: PptSmartArtPlace | undefined): { parent: string; index: number } {
		if (!place) return { parent: this.#root, index: this.children(this.#root).length };
		if ('below' in place) {
			this.#link(place.below);
			return { parent: place.below, index: this.children(place.below).length };
		}
		const id = 'before' in place ? place.before : place.after;
		const parent = this.parent(id);
		return { parent, index: this.children(parent).indexOf(id) + ('before' in place ? 0 : 1) };
	}
	#detach(link: XmlElement): void {
		const list = this.#below.get(attribute(link, 'srcId')!)!;
		list.splice(list.indexOf(link), 1);
	}
	#attach(link: XmlElement, parent: string, index: number): void {
		const list = this.#below.get(parent) ?? [];
		this.#below.set(parent, list);
		setAttribute(link, 'srcId', parent);
		list.splice(index, 0, link);
	}
	/** Hang a node with everything below it elsewhere; `index` counts without the node itself. */
	hang(id: string, parent: string, index: number): void {
		for (let up = parent; up !== this.#root; up = this.parent(up)) if (up === id) refuse('A SmartArt node cannot be moved below itself');
		const link = this.#link(id);
		this.#detach(link);
		this.#attach(link, parent, index);
	}
	add(parent: string, index: number, text: string, assistant: boolean): string {
		const [id, link, before, after] = [newId(), newId(), newId(), newId()];
		const body = (): XmlElement => element('dgm:t', {}, [element('a:bodyPr'), element('a:lstStyle'), element('a:p', {}, [element('a:endParaRPr', { lang: 'en-US' })])]);
		const point = element('dgm:pt', { modelId: id, type: assistant ? 'asst' : undefined }, [element('dgm:prSet'), element('dgm:spPr'), body()]);
		writeTextXml(child(point, 'dgm:t')!, text);
		const between = (own: string, type: string): XmlElement => element('dgm:pt', { modelId: own, type, cxnId: link }, [element('dgm:prSet'), element('dgm:spPr'), body()]);
		this.#points.children.push(point, between(before, 'parTrans'), between(after, 'sibTrans'));
		const edge = element('dgm:cxn', { modelId: link, srcId: parent, destId: id, srcOrd: 0, destOrd: 0, parTransId: before, sibTransId: after });
		this.#links.children.push(edge);
		this.#above.set(id, edge);
		this.#attach(edge, parent, index);
		return id;
	}
	/** Take out a node that has nothing below it, with the points that show it. */
	drop(id: string): void {
		const link = this.#link(id);
		this.#detach(link);
		this.#above.delete(id);
		const gone = new Set([id, ...['parTransId', 'sibTransId'].map((name) => attribute(link, name) ?? '')]);
		for (const point of childrenNamed(this.#points, 'dgm:pt')) if (gone.has(attribute(child(point, 'dgm:prSet') ?? point, 'presAssocID') ?? '-')) gone.add(attribute(point, 'modelId')!);
		remove(this.#points, (point) => gone.has(attribute(point, 'modelId') ?? ''));
		remove(this.#links, (item) => item === link || gone.has(attribute(item, 'srcId') ?? '') || gone.has(attribute(item, 'destId') ?? ''));
	}
	store(): void {
		for (const list of this.#below.values()) for (const [index, link] of list.entries()) if (attribute(link, 'srcOrd') !== String(index)) setAttribute(link, 'srcOrd', index);
		this.#arrange();
		numberNodes(this.#copy, this.#diagram);
		this.#copy.replace(this.#diagram.name, this.#diagram.xml);
	}
	/**
	 * Bring the presentation points in line. PowerPoint keeps what its user changed on a
	 * shape with these points, but takes their old order for the new one.
	 */
	#arrange(): void {
		const owners = new Map<string, string>();
		for (const point of childrenNamed(this.#points, 'dgm:pt')) if (attribute(point, 'type') === 'pres') owners.set(attribute(point, 'modelId') ?? '', attribute(child(point, 'dgm:prSet') ?? point, 'presAssocID') ?? '');
		/** The node of each node and transition, and the position of each node in reading order. */
		const nodes = new Map<string, string>();
		const places = new Map<string, number>();
		const walk = (id: string): void => {
			for (const next of this.children(id)) {
				const link = this.#link(next);
				places.set(next, places.size);
				for (const name of [next, attribute(link, 'parTransId'), attribute(link, 'sibTransId')]) if (name) nodes.set(name, next);
				walk(next);
			}
		};
		walk(this.#root);
		const nodeOf = (link: XmlElement): string | undefined => nodes.get(owners.get(attribute(link, 'destId') ?? '') ?? '');
		/** Branches follow each other as their nodes do. In each, points of nodes further down stay between those of its own node. */
		const ordered = (links: readonly XmlElement[]): XmlElement[] => {
			const present = new Set(links.map((link) => nodeOf(link)!));
			const branches = new Map<string, XmlElement[]>();
			for (const link of links) {
				let branch = nodeOf(link)!;
				for (let up = branch; up !== this.#root; up = this.parent(up)) if (present.has(up)) branch = up;
				branches.set(branch, [...(branches.get(branch) ?? []), link]);
			}
			return [...branches]
				.sort(([a], [b]) => places.get(a)! - places.get(b)!)
				.flatMap(([branch, own]) => {
					const below = ordered(own.filter((link) => nodeOf(link) !== branch));
					return own.map((link) => (nodeOf(link) === branch ? link : below.shift()!));
				});
		};
		const groups = new Map<string, XmlElement[]>();
		for (const link of childrenNamed(this.#links, 'dgm:cxn')) if (attribute(link, 'type') === 'presParOf') groups.set(attribute(link, 'srcId') ?? '', [...(groups.get(attribute(link, 'srcId') ?? '') ?? []), link]);
		// Points of nodes exchange their places among themselves; the others stay between them.
		for (const group of groups.values()) {
			const known = group.filter((link) => nodeOf(link) !== undefined).sort((a, b) => order(a, 'srcOrd') - order(b, 'srcOrd'));
			const slots = known.map((link) => order(link, 'srcOrd'));
			for (const [i, link] of ordered(known).entries()) setAttribute(link, 'srcOrd', slots[i]);
		}
		// Which shape shows a node depends on its place and on the number of nodes. PowerPoint finds all of this anew where it is left out.
		remove(this.#links, (link) => attribute(link, 'type') === 'presOf' && attribute(link, 'srcId') !== this.#root);
	}
}
const order = (link: XmlElement, name: string): number => Number(attribute(link, name) ?? 0);
function remove(list: XmlElement, unwanted: (item: XmlElement) => boolean): void {
	list.children = list.children.filter((item) => !isElement(item) || !unwanted(item));
}
export function newId(): string {
	const hex = [...crypto.getRandomValues(new Uint8Array(16))].map((byte, i) => (i === 6 ? (byte & 15) | 64 : i === 8 ? (byte & 63) | 128 : byte).toString(16).padStart(2, '0')).join('').toUpperCase();
	return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`;
}

export type NodeEdit =
	| { readonly kind: 'add'; readonly text: string; /** Last on the first level where it is left out. */ readonly place: PptSmartArtPlace | undefined; readonly assistant: boolean }
	| { readonly kind: 'move'; readonly id: string; readonly place: PptSmartArtPlace }
	| { readonly kind: 'remove' | 'promote' | 'demote'; readonly id: string };

export interface PptSmartArtNodeInput {
	/** One paragraph; line breaks are vertical tabs. */
	readonly text: string;
	/** 1 for the first level, which is the standard; at most one more than that of the node before. */
	readonly level?: number;
	/** Whether this is an assistant of an organisation chart. */
	readonly assistant?: boolean;
}
/** More nodes than any layout shows, and far fewer than would take noticeable time. */
const MAX_NODES = 5000;
/** Put nodes into a graphic that has none. */
export function plantNodes(copy: ShapeCopy, nodes: readonly PptSmartArtNodeInput[]): void {
	if (!Array.isArray(nodes) || nodes.length > MAX_NODES) refuse(`SmartArt takes a list of at most ${MAX_NODES} nodes`);
	const tree = new NodeTree(copy);
	const path = [tree.root];
	const counts = [0];
	for (const { text, level = 1, assistant = false } of nodes as readonly PptSmartArtNodeInput[]) {
		if (!Number.isInteger(level) || level < 1 || level > path.length) refuse('Level of a SmartArt node must be a number from 1 to one more than that of the node before');
		if (typeof text !== 'string' || /\r/.test(text)) refuse('Text of a SmartArt node is one paragraph; a line break is a vertical tab');
		path.length = counts.length = level;
		path.push(tree.add(path[level - 1]!, counts[level - 1]!++, text, assistant));
		counts.push(0);
	}
	tree.store();
}

/** Returns the identifier of the node that was edited or added. */
export function editNodes(copy: ShapeCopy, edit: NodeEdit): string {
	const tree = new NodeTree(copy);
	const id = apply(tree, edit);
	tree.store();
	return id;
}
function apply(tree: NodeTree, edit: NodeEdit): string {
	if (edit.kind === 'add') {
		if (/\r/.test(edit.text)) refuse('Text of a SmartArt node is one paragraph; a line break is a vertical tab');
		const { parent, index } = tree.at(edit.place);
		return tree.add(parent, index, edit.text, edit.assistant);
	}
	const { id } = edit;
	const [parent, children] = [tree.parent(id), tree.children(id)];
	const siblings = tree.children(parent);
	const index = siblings.indexOf(id);
	switch (edit.kind) {
		case 'move': {
			if (('before' in edit.place ? edit.place.before : 'after' in edit.place ? edit.place.after : undefined) === id) refuse('A SmartArt node cannot be moved next to itself');
			const { parent: to, index: at } = tree.at(edit.place);
			tree.hang(id, to, at - (to === parent && at > index ? 1 : 0));
			break;
		}
		case 'promote':
			if (parent === tree.root) refuse('SmartArt node is on the first level already');
			// What follows on the old level belongs to the node then, as in an outline.
			for (const next of siblings.slice(index + 1)) tree.hang(next, id, tree.children(id).length);
			tree.hang(id, tree.parent(parent), tree.children(tree.parent(parent)).indexOf(parent) + 1);
			break;
		case 'demote': {
			const above = siblings[index - 1] ?? refuse('SmartArt node has none before it on its level, so it cannot go below one');
			tree.hang(id, above, tree.children(above).length);
			// Nodes below it stay on their level.
			for (const next of children) tree.hang(next, above, tree.children(above).length);
			break;
		}
		case 'remove': {
			const [first, ...rest] = children;
			// The first node below takes the place.
			if (first !== undefined) {
				for (const next of rest) tree.hang(next, first, tree.children(first).length);
				tree.hang(first, parent, index);
			}
			tree.drop(id);
		}
	}
	return id;
}
