/**
 * The nodes of SmartArt and the transitions between them, and the ways through
 * them that layout definitions name (ECMA-376 part 1, 21.4.7.1 and 21.4.7.21).
 *
 * @module ppt/diagram/data
 */

import { attribute, child, childrenNamed, type XmlElement } from '../ooxml/xml.js';
import { Unlaid, type AxisStep, type Condition } from './definition.js';

export type PointType = 'doc' | 'node' | 'asst' | 'parTrans' | 'sibTrans';
export interface Point {
	readonly id: string;
	readonly type: PointType;
	readonly element: XmlElement | undefined;
	readonly parent: Point | undefined;
	/** Children with the transitions before and after each of them. */
	readonly below: Point[];
	/** Position in `below` of the parent. */
	index: number;
	/** 0 for the document. A transition is as deep as the node it leads to. */
	readonly depth: number;
	/** Position in reading order. */
	place: number;
}
/** What presentation points of the file say about a shape that its user changed. */
export interface Customs {
	readonly variables: ReadonlyMap<string, XmlElement>;
}

export const isNode = (point: Point): boolean => point.type === 'node' || point.type === 'asst';

/** Bounded, so that a file cannot make the work grow without end. */
export class Budget {
	#left: number;
	constructor(steps: number) {
		this.#left = steps;
	}
	spend(steps = 1): void {
		this.#left -= steps;
		if (this.#left < 0) throw new Unlaid('SmartArt is too large to be laid out here');
	}
}

/** Read the data part. Returns the document point. */
export function readPoints(model: XmlElement): Point {
	const known = new Map<string, XmlElement>();
	for (const item of childrenNamed(child(model, 'dgm:ptLst') ?? model, 'dgm:pt')) known.set(attribute(item, 'modelId') ?? '', item);
	const links = new Map<string, { order: number; to: string; before: string; after: string }[]>();
	for (const link of childrenNamed(child(model, 'dgm:cxnLst') ?? model, 'dgm:cxn')) {
		if ((attribute(link, 'type') ?? 'parOf') !== 'parOf') continue;
		const from = attribute(link, 'srcId') ?? '';
		const list = links.get(from) ?? [];
		if (!list.length) links.set(from, list);
		list.push({ order: Number(attribute(link, 'srcOrd') ?? 0), to: attribute(link, 'destId') ?? '', before: attribute(link, 'parTransId') ?? '', after: attribute(link, 'sibTransId') ?? '' });
	}
	const start = [...known].find(([, item]) => attribute(item, 'type') === 'doc');
	if (!start) throw new Unlaid('SmartArt has no document point');
	const root: Point = { id: start[0], type: 'doc', element: start[1], parent: undefined, below: [], index: 0, depth: 0, place: 0 };
	const seen = new Set([root.id]);
	const waiting = [root];
	while (waiting.length) {
		const parent = waiting.pop()!;
		const add = (id: string, type: PointType, element: XmlElement | undefined): Point => {
			const point: Point = { id, type, element, parent, below: [], index: parent.below.length, depth: parent.depth + 1, place: 0 };
			parent.below.push(point);
			return point;
		};
		for (const { to, before, after } of (links.get(parent.id) ?? []).sort((a, b) => a.order - b.order)) {
			const element = known.get(to);
			// Damaged files can lead in circles.
			if (!element || seen.has(to)) continue;
			seen.add(to);
			add(before, 'parTrans', known.get(before));
			waiting.push(add(to, attribute(element, 'type') === 'asst' ? 'asst' : 'node', element));
			add(after, 'sibTrans', known.get(after));
			if (parent.depth > 60) throw new Unlaid('SmartArt is nested too deeply to be laid out here');
		}
	}
	let place = 0;
	const number = (point: Point): void => {
		point.place = place++;
		point.below.forEach(number);
	};
	number(root);
	return root;
}

export const matches = (type: string, point: Point): boolean => {
	switch (type) {
		case 'all':
			return true;
		case 'node':
			return isNode(point);
		case 'norm':
			return point.type === 'node';
		case 'nonNorm':
			return point.type !== 'node';
		case 'asst':
			return point.type === 'asst';
		case 'nonAsst':
			return point.type === 'node';
		default:
			return point.type === type;
	}
};
function* descendants(point: Point): Generator<Point> {
	for (const next of point.below) {
		yield next;
		yield* descendants(next);
	}
}
function along(point: Point, axis: string): Iterable<Point> {
	const { parent } = point;
	const ancestors = (): Point[] => {
		const list: Point[] = [];
		for (let up = parent; up; up = up.parent) list.push(up);
		return list;
	};
	const top = (): Point => ancestors().at(-1) ?? point;
	switch (axis) {
		case 'self':
			return [point];
		case 'ch':
			return point.below;
		case 'des':
			return descendants(point);
		case 'desOrSelf':
			return [point, ...descendants(point)];
		case 'par':
			return parent ? [parent] : [];
		case 'ancst':
			return ancestors();
		case 'ancstOrSelf':
			return [point, ...ancestors()];
		case 'followSib':
			return parent ? parent.below.slice(point.index + 1) : [];
		case 'precedSib':
			return parent ? parent.below.slice(0, point.index) : [];
		case 'follow':
			return [...descendants(top())].filter((item) => item.place > point.place);
		case 'preced':
			return [...descendants(top())].filter((item) => item.place < point.place);
		case 'root':
			return [top()];
		case 'none':
			return [];
		default:
			throw new Unlaid(`Layout uses the unknown axis ${axis}`);
	}
}
const lastTransition = (point: Point): boolean => point.type === 'sibTrans' && point.index === point.parent!.below.length - 1;

/** Points that a path leads to. */
export function follow(from: Point, steps: readonly AxisStep[], budget: Budget): Point[] {
	let now = [from];
	for (const { axis, type, start, count, step, hideLast } of steps) {
		now = now.flatMap((point) => {
			const found: Point[] = [];
			for (const item of along(point, axis)) {
				budget.spend();
				if (matches(type, item) && !(hideLast && lastTransition(item) && axis !== 'self')) found.push(item);
			}
			const first = start < 0 ? found.length + start : Math.max(0, start - 1);
			const result: Point[] = [];
			for (let i = first; i >= 0 && i < found.length && (!count || result.length < count); i += step || 1) result.push(found[i]!);
			return result;
		});
	}
	return now;
}

const compare = (operator: string, a: number, b: number): boolean => {
	switch (operator) {
		case 'equ':
			return a === b;
		case 'neq':
			return a !== b;
		case 'gt':
			return a > b;
		case 'lt':
			return a < b;
		case 'gte':
			return a >= b;
		case 'lte':
			return a <= b;
		default:
			throw new Unlaid(`Layout uses the unknown comparison ${operator}`);
	}
};
/** `variable` gives the value of a layout variable where the condition stands. */
export function holds({ steps, func, argument, operator, value }: Condition, at: Point, variable: (name: string) => string, budget: Budget): boolean {
	if (func === 'var') {
		const now = variable(argument);
		if (operator === 'equ' || operator === 'neq') return (now === value) === (operator === 'equ');
		return compare(operator, Number(now), Number(value));
	}
	const found = follow(at, steps, budget);
	// Of all points of a longer way the last one counts.
	const own = steps.length > 1 ? found.at(-1) : found[0];
	const position = (): { before: number; all: number } => {
		if (!own?.parent) return { before: 1, all: 1 };
		const siblings = own.parent.below.filter((item) => item.type === own.type || (isNode(item) && isNode(own)));
		budget.spend(siblings.length);
		return { before: siblings.indexOf(own) + 1, all: siblings.length };
	};
	const wanted = Number(value);
	switch (func) {
		case 'cnt':
			return compare(operator, found.length, wanted);
		case 'pos':
			return compare(operator, position().before, wanted);
		case 'revPos':
			return compare(operator, position().all - position().before + 1, wanted);
		case 'posOdd':
			return compare(operator, position().before % 2, wanted);
		case 'posEven':
			return compare(operator, 1 - (position().before % 2), wanted);
		case 'depth':
			return compare(operator, own?.depth ?? 0, wanted);
		case 'maxDepth': {
			// The path can go up before it goes down.
			const from = steps.length > 1 ? (follow(at, steps.slice(0, -1), budget)[0] ?? at) : at;
			return compare(operator, found.reduce((most, item) => Math.max(most, item.depth - from.depth), 0), wanted);
		}
		default:
			throw new Unlaid(`Layout uses the unknown function ${func}`);
	}
}
