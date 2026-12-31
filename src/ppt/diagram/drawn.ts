/**
 * Which shapes a laid out graphic shows, in which order, and with which texts.
 *
 * @module ppt/diagram/drawn
 */

import { placed, type Placed } from './arrange.js';
import type { Box } from './solve.js';

/** A shape of the drawing. `text` is the box whose text it shows. */
export interface DrawnShape extends Placed {
	readonly text: Placed | undefined;
}

export function drawnShapes(root: Box): DrawnShape[] {
	const boxes = placed(root);
	const all = boxes.filter(({ box: { node, type, link } }) => node.shape.type !== 'none' && (type !== 'conn' || link));
	const texts = new Map<Placed, Placed>();
	const shownItems = new Set<Placed>();
	const owned = new Map<string, Placed[]>();
	const keyOf = ({ box: { node } }: Placed): string => node.content.map(({ id }) => id).join(' ');
	const shown = new Set<string>();
	const named = new Map<Box, Placed[]>();
	for (const item of all) {
		if (item.box.node.shape.hidden) continue;
		shownItems.add(item);
		if (item.box.type === 'tx') {
			texts.set(item, item);
			shown.add(keyOf(item));
		}
		else {
			const key = keyOf(item);
			if (key && !item.box.node.shape.picture) owned.set(key, [...(owned.get(key) ?? []), item]);
		}
		const parent = item.box.parent;
		if (parent) named.set(parent, [...(named.get(parent) ?? []), item]);
	}
	for (const item of all) {
		const { box } = item;
		if (!box.node.shape.hidden || box.type !== 'tx') continue;
		const free = (shape: Placed): boolean => !texts.has(shape);
		const holds = ({ seen: at }: Placed): boolean => item.seen.x >= at.x - SLACK && item.seen.y >= at.y - SLACK && item.seen.x + item.seen.w <= at.x + at.w + SLACK && item.seen.y + item.seen.h <= at.y + at.h + SLACK;
		const leader = box.node.spec.moveWith;
		const key = keyOf(item);
		// The text of a hidden shape goes to the shape that shows the same and that it lies in.
		const shape = (box.parent?.type === 'conn' ? all.find((other) => other.box === box.parent) : undefined)
			?? (leader ? named.get(box.parent!)?.find((other) => other.box.node.name === leader && free(other) && other.box.type === 'sp' && other.box.node.content.length > 0 && other.box.node.content.every((point) => box.node.content.includes(point))) : undefined)
			?? (key ? owned.get(key)?.find((other) => free(other) && holds(other)) : undefined);
		if (shape) texts.set(shape, item);
		else if (box.paragraphs.some(({ text }) => text) && !shown.has(key)) {
			shownItems.add(item);
			texts.set(item, item);
		}
	}
	// A connector without a text of its own repeats the text of the shape that shows the same.
	const said = new Map<string, Placed>();
	for (const item of all) if (item.box.type === 'tx' && !said.has(keyOf(item))) said.set(keyOf(item), item);
	for (const item of all) if ((item.box.type === 'conn' || (item.box.type === 'sp' && shownItems.has(item) && !item.box.node.shape.picture)) && !item.box.children.length && !texts.has(item) && keyOf(item)) {
		const same = said.get(keyOf(item));
		if (same) texts.set(item, texts.get(same) ?? same);
	}
	return stacked(root, boxes).filter((item) => shownItems.has(item) && (item.w > 0 || item.h > 0)).map((item) => ({ ...item, text: texts.get(item) }));
}
/** Every box stands in front of those before it, less or more by the number of boxes that its layout says. */
function stacked(root: Box, boxes: readonly Placed[]): readonly Placed[] {
	const places = new Map(boxes.map((item) => [item.box, item]));
	const list: Placed[] = [];
	const walk = (box: Box, reversed: boolean): void => {
		list.push(places.get(box)!);
		const back = reversed || box.node.spec.topFirst;
		for (const next of back ? [...box.children].reverse() : box.children) walk(next, back);
	};
	walk(root, false);
	const isShape = ({ box }: Placed): boolean => box.node.shape.type !== 'none';
	/** Shapes from the back to the front, with the number that each has without a move. */
	const shapes = list.filter(isShape).map((item, at) => ({ item, at, key: at, first: 0 }));
	if (!shapes.some(({ item }) => item.box.node.shape.zOrder)) return list;
	const ends = new Map<Box, number>();
	for (const { item, at } of shapes) for (let up = item.box.parent; up; up = up.parent) ends.set(up, at);
	let last: Box | undefined;
	for (const shape of shapes) {
		const way = shape.item.box.node.shape.zOrder;
		if (!way) continue;
		// It goes behind any others, but in front of those only that have the same parent.
		if (way > 0) [shape.key, shape.first] = [Math.min(shape.at + way, ends.get(shape.item.box.parent!)!), 1 + shape.at + way];
		else if (shape.at + way < 0 || (shape.at + way === 0 && shape.item.box.parent !== last)) {
			// The last one that gets to the very back lies behind the others there.
			[shape.key, shape.first] = [-1, -shape.at];
			last = shape.item.box.parent;
		}
		else [shape.key, shape.first] = [shape.at + way, -1];
	}
	return shapes.sort((a, b) => a.key - b.key || a.first - b.first || a.at - b.at).map(({ item }) => item);
}
/** Millimetres by which a text may stand out of the shape. */
const SLACK = 0.01;
