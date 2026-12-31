/**
 * Trees of boxes (the algorithms `hierRoot` and `hierChild`, ECMA-376 part 1,
 * 21.4.7.2). A branch takes only the room that its shapes take up, so that
 * branches can move below each other's roots.
 *
 * @module ppt/diagram/hierarchy
 */

import type { Budget } from './data.js';
import { Unlaid } from './definition.js';
import { Box, valueOf } from './solve.js';

interface Item {
	readonly box: Box;
	x: number;
	y: number;
	readonly w: number;
	readonly h: number;
}
interface Branch {
	readonly items: readonly Item[];
	/** Shape at the top of the branch. */
	readonly root: Item | undefined;
}
export const isTree = (box: Box): boolean => box.type === 'hierRoot' || box.type === 'hierChild';
const near = 1e-6;

/** Shapes of a tree, without its containers. */
export function leavesOf(tree: Box): Box[] {
	return tree.children.flatMap((next) => (isTree(next) ? leavesOf(next) : next.type === 'conn' ? [] : [next]));
}
/** Containers in a tree. */
export function containersOf(tree: Box): Box[] {
	return [tree, ...tree.children.flatMap((next) => (isTree(next) ? containersOf(next) : []))];
}

/** Places of all shapes of a tree. `zoom` is the factor of the sizes and `spread` that of the room between them. */
export function growTree(tree: Box, zoom: number, spread: number, budget: Budget): readonly Item[] {
	const move = ({ items }: Branch, x: number, y: number): void => {
		for (const item of items) {
			item.x += x;
			item.y += y;
		}
	};
	const space = (box: Box, name: string): number => (valueOf(box, name) ?? 0) * spread;
	/** Way that a branch has to go so that it stays apart from the others, along x or y. */
	const apart = (before: readonly Item[], { items }: Branch, room: number, flat: boolean): number => {
		budget.spend(before.length * items.length);
		let way = -Infinity;
		for (const a of before) for (const b of items) {
			const meets = flat ? a.y < b.y + b.h - near && b.y < a.y + a.h - near : a.x < b.x + b.w - near && b.x < a.x + a.w - near;
			if (meets) way = Math.max(way, flat ? a.x + a.w + room - b.x : a.y + a.h + room - b.y);
		}
		return way;
	};
	const row = (box: Box): Branch[] => {
		const direction = box.param('linDir', 'fromL');
		const flat = direction === 'fromL' || direction === 'fromR';
		const branches = box.children.filter((next) => next.type !== 'conn').map((next) => (next.type === 'hierRoot' ? branchOf(next) : leaf(next)));
		if (direction === 'fromR' || direction === 'fromB') branches.reverse();
		const room = space(box, 'sibSp');
		const align = box.param('chAlign', flat ? 't' : 'l');
		const done: Item[] = [];
		for (const branch of branches) {
			if (!branch.root) continue;
			// The roots stand in a line.
			move(branch, flat ? 0 : (align === 'r' ? -branch.root.w : 0) - branch.root.x, flat ? (align === 'b' ? -branch.root.h : 0) - branch.root.y : 0);
			const way = done.length ? apart(done, branch, room, flat) : 0;
			if (way !== -Infinity) move(branch, flat ? way : 0, flat ? 0 : way);
			done.push(...branch.items);
		}
		return branches.filter((branch) => branch.root);
	};
	const leaf = (box: Box): Branch => {
		if (isTree(box)) throw new Unlaid('Layout has a tree of another kind');
		const root: Item = { box, x: 0, y: 0, w: (box.extent?.w ?? box.w) * zoom, h: (box.extent?.h ?? box.h) * zoom };
		return { items: [root], root };
	};
	const branchOf = (box: Box): Branch => {
		const shapes = box.children.filter((next) => !isTree(next) && next.type !== 'conn');
		const lists = box.children.filter((next) => next.type === 'hierChild');
		if (shapes.length !== 1 || lists.slice(1).some((next) => next.children.length)) throw new Unlaid('Layout has a tree of another kind');
		const root = leaf(shapes[0]!).root!;
		const below = lists[0] ? row(lists[0]) : [];
		if (!below.length) return { items: [root], root };
		if (lists[0]!.node.algorithm.params.has('secLinDir')) throw new Unlaid('Layout has a tree of another kind');
		const align = box.param('hierAlign', 'tCtrCh');
		const room = space(box, 'sp');
		const offset = box.values.get('alignOff') ?? 0;
		const all: Branch = { items: below.flatMap(({ items }) => items), root: undefined };
		const roots = below.map((branch) => branch.root!);
		const [left, right] = [Math.min(...roots.map((item) => item.x)), Math.max(...roots.map((item) => item.x + item.w))];
		const [top, bottom] = [Math.min(...roots.map((item) => item.y)), Math.max(...roots.map((item) => item.y + item.h))];
		const middle = align.slice(1);
		if (align.startsWith('t') || align.startsWith('b')) {
			const x = middle === 'L' ? root.w * offset - left : middle === 'R' ? root.w * (1 - offset) - right : root.w / 2 - (left + right) / 2;
			move(all, x, align.startsWith('t') ? root.h + room - top : -room - bottom);
		} else {
			const y = middle === 'T' ? root.h * offset - top : middle === 'B' ? root.h * (1 - offset) - bottom : root.h / 2 - (top + bottom) / 2;
			move(all, align.startsWith('l') ? root.w + room - left : -room - right, y);
		}
		return { items: [root, ...all.items], root };
	};
	return tree.type === 'hierRoot' ? branchOf(tree).items : row(tree).flatMap(({ items }) => items);
}
