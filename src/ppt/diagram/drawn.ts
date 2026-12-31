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
	return stacked(root, boxes).filter((item) => shownItems.has(item)).map((item) => ({ ...item, text: texts.get(item) }));
}
/** Every box stands in front of those before it, less or more by the number of boxes that its layout says. */
function stacked(root: Box, boxes: readonly Placed[]): readonly Placed[] {
	const places = new Map(boxes.map((item) => [item.box, item]));
	const list: Placed[] = [];
	const walk = (box: Box): void => {
		list.push(places.get(box)!);
		for (const next of box.node.spec.topFirst ? [...box.children].reverse() : box.children) walk(next);
	};
	walk(root);
	const moved = list.filter(({ box }) => box.node.shape.zOrder);
	if (moved.length > MOST_MOVED) return list;
	for (const item of moved) {
		const at = list.indexOf(item);
		const way = item.box.node.shape.zOrder;
		list.splice(at, 1);
		// It goes behind any others, but in front of those only that have the same parent.
		let last = at;
		if (way > 0) while (last < list.length && within(list[last]!.box, item.box.parent)) last++;
		list.splice(Math.max(0, Math.min(last, at + way)), 0, item);
	}
	return list;
}
function within(box: Box, parent: Box | undefined): boolean {
	for (let up: Box | undefined = box; up; up = up.parent) if (up === parent) return true;
	return false;
}
const MOST_MOVED = 2000;
/** Millimetres by which a text may stand out of the shape. */
const SLACK = 0.01;
