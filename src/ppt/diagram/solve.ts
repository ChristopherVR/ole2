/**
 * Sizes and places of the presentation nodes of a graphic: carries out the
 * constraints, rules and algorithms of its layout (ECMA-376 part 1, 21.4.2 and
 * 21.4.7). Lengths are in millimetres, fonts and margins in points, as in the
 * definitions. Rules that the standard leaves open were measured in PowerPoint.
 *
 * @module ppt/diagram/solve
 */

import { matches, type Budget } from './data.js';
import type { Constraint, Rule, Selector } from './definition.js';
import type { PresNode } from './expand.js';
import type { Link } from './connect.js';
import type { Frame, Paragraph } from './text-box.js';

export const MM = 72 / 25.4;

export class Box {
	readonly children: Box[];
	readonly values = new Map<string, number>();
	/** Bounds that constraints set. */
	readonly most = new Map<string, Map<Line, number>>();
	/** Sizes beyond which a rule does not make the box larger. */
	readonly ceilings = new Map<string, number>();
	readonly least = new Map<string, Map<Line, number>>();
	/** Most that rules leave of a value. */
	readonly caps = new Map<string, number>();
	/** Values that were set to be equal; other constraints do not change them. */
	readonly fixed = new Set<string>();
	/** Whether width and height were set to be equal. */
	square = false;
	/** Factors that rules put on values. */
	readonly shares = new Map<string, number>();
	/** Factors that make the box fit its parent; they change nothing for other boxes that go by its size. */
	fitX = 1;
	fitY = 1;
	/** The same for the box alone and not for what it holds. */
	ownX = 1;
	ownY = 1;
	/** How much narrower and lower the contents became that go by the other direction, as they did not fit the room of the box. */
	crossX = 1;
	crossY = 1;
	/** The same for what goes by the same direction of the box, whose own size stays. */
	tightX = 1;
	tightY = 1;
	/** Size of a box with a fixed relation of width and height, within its frame. */
	inner: { w: number; h: number } | undefined;
	/** Room that the contents took up when the parent made them smaller. */
	slot: { readonly w: number; readonly h: number } | undefined;
	/** Values that the box itself sets to a number. */
	readonly plain = new Set<string>();
	/** Values that go by the size of the parent. */
	readonly tied = new Set<string>();
	/** Adjustments of the shape that the layout of the parent gives, in parts of one. */
	bent: ReadonlyMap<number, number> | undefined;
	/** Which node set a value. */
	readonly owners = new Map<string, Box>();
	readonly depth: number;
	/** Fonts that are as large as those of other boxes. */
	readonly fonts = new Map<string, FontCap>();
	/** Constraints that keep a value equal to that of other nodes. */
	readonly groups = new Map<string, Group>();
	/** Place in the parent, before the zoom of the parent. */
	x = 0;
	y = 0;
	w = 0;
	h = 0;
	/** Factor of the room between the boxes of a tree. */
	spread = 1;
	/** Factor of the children. */
	zoom = 1;
	/** Factors by which rules have made the box larger. */
	readonly grown = new Map<string, number>();
	/** Factors of the constraints that set the values. */
	readonly factors = new Map<string, number>();
	rotation = 0;
	/** What the children take up, in relation to the box. */
	extent: Frame | undefined;
	/** Place of a connector in the graphic. */
	link: Link | undefined;
	paragraphs: readonly Paragraph[] = [];
	readonly lines: readonly Line[];
	constructor(readonly node: PresNode, readonly parent: Box | undefined, readonly order: Box[]) {
		order.push(this);
		this.depth = parent ? parent.depth + 1 : 0;
		this.children = node.children.map((item) => new Box(item, this, order));
		// What is said about shapes that are not there still counts for those that go by them.
		const said = new Map(node.constraints.filter(({ refType, value, operator }) => (refType || value) && (operator === 'none' || operator === 'equ')).map((item) => [`${item.type} ${keyOf(item.target)}`, item]));
		const through = (item: Constraint, depth = 0): { constraint: Constraint; source: Box | undefined } => {
			const source = item.refType ? targetsOf(this, item.source)[0] : undefined;
			const next = item.refType && !source && depth < 4 ? said.get(`${item.refType} ${keyOf(item.source)}`) : undefined;
			if (!next || next === item) return { constraint: item, source };
			const { constraint: { refType, source: from, factor, value }, source: other } = through(next, depth + 1);
			return { constraint: { ...item, refType, source: from, factor: item.factor * factor, value: value * item.factor }, source: other };
		};
		this.lines = node.constraints.map((given) => ({ owner: this, given, ...through(given), targets: targetsOf(this, given.target), group: { grown: new Map() } }));
	}
	get type(): string {
		return this.node.algorithm.type;
	}
	/** Clockwise turn in degrees, from 0 up to 360. */
	get turn(): number {
		return (((this.rotation + this.node.shape.rotation) % 360) + 360) % 360;
	}
	get adjustments(): ReadonlyMap<number, number> {
		return this.bent ?? this.node.shape.adjustments;
	}
	param(name: string, standard: string): string {
		return this.node.algorithm.params.get(name) ?? standard;
	}
}
interface Group {
	readonly grown: Map<string, number>;
	/** Size of the source before a list made its boxes smaller. */
	before?: number;
}
interface Line {
	readonly owner: Box;
	/** The constraint of the definition, and what it comes to when it names a shape that is not there. */
	readonly given: Constraint;
	readonly constraint: Constraint;
	readonly targets: readonly Box[];
	readonly source: Box | undefined;
	readonly group: Group;
}
/** Make boxes keep a font equal; those that already do so with others take these with them. */
function unite(boxes: readonly Box[], type: string): void {
	const caps = new Set(boxes.map((box) => box.fonts.get(type)).filter((item) => item !== undefined));
	const [all = { boxes: new Set<Box>(), most: Infinity }] = caps;
	for (const other of caps) if (other !== all) for (const box of other.boxes) {
		all.boxes.add(box);
		box.fonts.set(type, all);
	}
	for (const box of boxes) {
		all.boxes.add(box);
		box.fonts.set(type, all);
	}
}
/** Find the fonts that PowerPoint makes smaller together: those that one constraint compares, on either side of it. */
export function uniteFonts(root: Box): void {
	for (const box of root.order) {
		/** Boxes that go by a font that no shape has. */
		const absent = new Map<string, Box>();
		for (const { given: { type, refType, operator, factor, source }, targets } of box.lines) {
			if (!isFont(type) || operator === 'none' || operator === 'gte') continue;
			if (operator === 'equ' && refType === type && factor === 1) {
				const same = targetsOf(box, source);
				const key = `${type} ${keyOf(source)}`;
				const other = same.length ? undefined : absent.get(key);
				if (!same.length && targets[0]) absent.set(key, targets[0]);
				unite([...targets, ...same, ...(other ? [other] : [])], type);
			} else {
				unite(targets, type);
				if (operator === 'lte' && refType === type) unite(targetsOf(box, source), type);
			}
		}
	}
}
interface FontCap {
	readonly boxes: Set<Box>;
	/** Most that rules leave of the font. */
	most: number;
}
const keyOf = ({ relation, name, points }: Selector): string => `${relation}:${name}:${points}`;
export function targetsOf(box: Box, { relation, name, points }: Selector): Box[] {
	if (relation === 'self') return [box];
	const fits = ({ node }: Box): boolean => {
		// A node counts as what it shows.
		const point = node.content[0] ?? node.point;
		return (!name || node.name === name) && (points === 'all' || (node.content.length > 0 && matches(points, point)));
	};
	if (relation === 'ch') return box.children.filter(fits);
	const found: Box[] = [];
	const walk = (from: Box): void => {
		for (const next of from.children) {
			if (fits(next)) found.push(next);
			walk(next);
		}
	};
	walk(box);
	return found;
}
const isFont = (type: string): boolean => type === 'primFontSz' || type === 'secFontSz';

/**
 * How much smaller containers have made a size that a node set, as the node `level` sees it:
 * a node sees what it and those around it shrank, but not what those below it did.
 * What is as deep as `from` counts in full, as it stands in another part of the graphic.
 */
function shrunk(box: Box, type: string, owner: Box | undefined, level: Box, from: number): number {
	if (type !== 'w' && type !== 'h') return 1;
	const side = type === 'w' ? 'fitX' : 'fitY';
	// What a box says about itself goes by the size that it has got.
	if (owner === box && !box.plain.has(type)) return Math.min(1, box[side] / box[side === 'fitX' ? 'fitY' : 'fitX']);
	let factor = level === box || box.depth >= from ? box[side] * box[type === 'w' ? 'ownX' : 'ownY'] : 1;
	for (let up = box.parent; up && up.depth > (owner?.depth ?? -1); up = up.parent) if (up.depth <= level.depth || up.depth >= from) factor *= up[side];
	return factor;
}
/** How much smaller the lists between a box and one far above became, for a size that the box takes from a value given there. */
function between(box: Box, type: 'w' | 'h', owner: Box | undefined): number {
	let factor = 1;
	for (let up = box.parent; up && owner && up.depth > owner.depth; up = up.parent) factor *= up.type === 'lin' ? (type === 'w' ? up.fitX : up.fitY) : 1;
	return factor;
}
function hasGrown({ source, constraint: { refType } }: Line): boolean {
	return source !== undefined && refType !== undefined && (source.groups.get(refType)?.grown.get(refType) ?? source.grown.get(refType) ?? 1) > 1;
}
/** Value of a box as another node sees it, from other values where it has none of its own. */
export function valueOf(box: Box, type: string, level = box.parent ?? box, from = Infinity): number | undefined {
	if (type === 'w' || type === 'h') {
		if (box.inner && (level === box || box.depth >= from)) return box.inner[type];
	}
	return frameOf(box, type, level, from);
}
/** The same without the fixed relation that width and height can have. */
export function frameOf(box: Box, type: string, level: Box, from = Infinity): number | undefined {
	const value = plainValue(box, type, level, from);
	let [least, most] = [-Infinity, Infinity];
	for (const [{ owner }, limit] of box.least.get(type) ?? []) least = Math.max(least, limit * shrunk(box, type, owner, level, from));
	for (const [{ owner }, limit] of box.most.get(type) ?? []) most = Math.min(most, limit * shrunk(box, type, owner, level, from));
	// PowerPoint heeds two bounds that leave nothing to choose only once the size that they go by has grown.
	const bounded = value === undefined || least > most || (least === most && ![...(box.least.get(type)?.keys() ?? [])].some(hasGrown)) ? value : Math.max(least, Math.min(most, value));
	if (bounded === undefined || !box.square || (type !== 'w' && type !== 'h')) return bounded;
	box.square = false;
	const other = frameOf(box, type === 'w' ? 'h' : 'w', level, from)!;
	box.square = true;
	return Math.min(bounded, other);
}
function plainValue(box: Box, type: string, level: Box, from = Infinity): number | undefined {
	const more = OFFSETS.has(type) ? box.values.get(`${type}Off`) : undefined;
	const base = basicValue(box, type, level, from);
	return base === undefined || more === undefined ? base : base + more;
}
const OFFSETS: ReadonlySet<string> = new Set(['w', 'h', 'l', 't', 'r', 'b', 'ctrX', 'ctrY']);
function basicValue(box: Box, type: string, level: Box, from = Infinity): number | undefined {
	const own = box.values.get(type);
	if (isFont(type) && own !== undefined) return capped(box, type, own);
	const grown = box.groups.get(type)?.grown.get(type) ?? box.grown.get(type) ?? 1;
	if (own !== undefined) return own * (box.shares.get(type) ?? 1) * grown * shrunk(box, type, box.owners.get(type), level, from);
	const has = (name: string): boolean => box.values.has(name);
	const of = (name: string): number => (box.values.get(name) ?? 0) + (box.values.get(`${name}Off`) ?? 0);
	const size = (name: 'w' | 'h'): number => valueOf(box, name, level, from)!;
	const near = (name: string): number => basicValue(box, name, level, from)!;
	switch (type) {
		case 'w':
		case 'h': {
			const [near, far] = type === 'w' ? ['l', 'r'] : ['t', 'b'];
			if (has(near!) && has(far!)) return of(far!) - of(near!);
			if (!box.parent) return undefined;
			const room = valueOf(box.parent, type, level.depth < box.parent.depth ? level : box.parent, from)!;
			const rest = has(near!) && box.parent.type === 'composite' ? room - of(near!) : room;
			return rest * grown * (level === box || box.depth >= from ? (type === 'w' ? box.fitX * box.ownX : box.fitY * box.ownY) : 1);
		}
		case 'l':
			return has('r') ? of('r') - size('w') : has('ctrX') ? of('ctrX') - size('w') / 2 : 0;
		case 't':
			return has('b') ? of('b') - size('h') : has('ctrY') ? of('ctrY') - size('h') / 2 : 0;
		case 'r':
			return near('l') + size('w');
		case 'b':
			return near('t') + size('h');
		case 'ctrX':
			return near('l') + size('w') / 2;
		case 'ctrY':
			return near('t') + size('h') / 2;
		case 'primFontSz':
			// A font that only has a limit starts as one without a rule.
			return capped(box, type, 36);
		case 'secFontSz':
			return capped(box, type, Math.max(1, Math.round(valueOf(box, 'primFontSz')! * 0.78)));
		case 'lMarg':
		case 'rMarg':
		case 'tMarg':
		case 'bMarg':
			return valueOf(box, 'primFontSz')! * 0.56;
		default:
			return undefined;
	}
}
/** Smallest font that the rules leave a box; infinite without a rule for it. */
export function leastFont(box: Box, depth = 0): number {
	const values = box.node.rules.filter(({ type }) => isFont(type)).map(({ value }) => value);
	for (let above = box.parent; above; above = above.parent) values.push(...above.node.rules.filter(({ type, target }) => isFont(type) && target.relation !== 'self' && (!target.name || target.name === box.node.name)).map(({ value }) => value));
	// A font that goes by the one of another box is as small as that lets it be.
	if (!values.length && depth < 4) for (let above: Box | undefined = box; above; above = above.parent) values.push(...above.lines.filter(({ constraint: { type, refType }, source, targets }) => isFont(type) && refType && isFont(refType) && source && source !== box && targets.includes(box)).map(({ source, constraint: { factor } }) => leastFont(source!, depth + 1) * factor));
	return Math.min(...values);
}
function capped(box: Box, type: string, value: number): number {
	return Math.min(value, box.caps.get(type) ?? Infinity, box.fonts.get(type)?.most ?? Infinity);
}

/** Make a box with a fixed relation of width and height as large as its frame lets it be. */
function keepRatio(box: Box): void {
	const ratio = box.type === 'composite' ? Number(box.param('ar', '0')) : 0;
	if (!(ratio > 0)) return;
	const [w, h] = [frameOf(box, 'w', box)!, frameOf(box, 'h', box)!];
	box.inner = !(w > 0) || !(h > 0) || (w === Infinity && h === Infinity) ? undefined : w / h > ratio ? { w: h * ratio, h } : { w, h: w / ratio };
}
/** Carry all constraints out, twice, as some name values that come later. */
export function evaluate(root: Box, w: number, h: number, budget: Budget): void {
	for (const box of root.order) for (const map of [box.owners, box.values, box.most, box.least, box.groups]) map.clear();
	for (const box of root.order) {
		box.fixed.clear();
		box.square = false;
	}
	for (let pass = 0; pass < 2; pass++) {
		root.values.set('w', w);
		root.values.set('h', h);
		for (const box of root.order) evaluateOwn(box, root, budget);
	}
}
/** A size from deep in a list as its boxes were before the list made them smaller, for they become so together. */
function together(line: Line, box: Box, target: Box, added: number): number {
	const [source, type] = [line.source!, line.constraint.refType!];
	const from = apart(source, target, box);
	if (from !== Infinity || (type !== 'w' && type !== 'h')) return outside(source, type, box, from, added);
	let small = false;
	for (let up = source.parent; up && up !== box; up = up.parent) small ||= up.fitX < 1 || up.fitY < 1;
	const value = small ? line.group.before : undefined;
	return value ?? (line.group.before = outside(source, type, box, from, added));
}
/** Carry the constraints of a box and all below it out again. */
export function evaluateBelow(box: Box, root: Box, budget: Budget): void {
	const walk = (from: Box): void => {
		evaluateOwn(from, root, budget);
		from.children.forEach(walk);
	};
	walk(box);
	walk(box);
}
const ACROSS: ReadonlySet<string> = new Set(['w', 'l', 'r', 'ctrX']);
const DOWN: ReadonlySet<string> = new Set(['h', 't', 'b', 'ctrY']);
const FREE: ReadonlySet<string> = new Set(['w', 'h', 'sp', 'sibSp']);
/** A size, or the room between boxes, as another part of the graphic sees it. */
function outside(box: Box, type: string, level: Box, from: number, added: number): number {
	const value = valueOf(box, type, level, from)! - added;
	if (type === 'w' || type === 'h') return value;
	let factor = 1;
	for (let up: Box | undefined = box; up && up.depth >= from; up = up.parent) factor *= up.fitY;
	return value * factor;
}
function squeezed(box: Box, type: string, refType: string | undefined, own: boolean): number {
	if (!refType) return 1;
	if (ACROSS.has(type)) return DOWN.has(refType) ? box.crossX : own && ACROSS.has(refType) ? box.tightX : 1;
	if (DOWN.has(type)) return ACROSS.has(refType) ? box.crossY : own && DOWN.has(refType) ? box.tightY : 1;
	return 1;
}
/** How much smaller the containers of a box have made what it holds: a size in millimetres shrinks with the rest. */
export function zoomed(box: Box, type: 'w' | 'h'): number {
	let factor = 1;
	for (let up: Box | undefined = box; up; up = up.parent) factor *= type === 'w' ? up.fitX : up.fitY;
	return factor;
}
/** Whether a layout keeps a size of boxes equal of which there is only this one. */
function isAlone(box: Box, type: string): boolean {
	for (let above = box.parent; above; above = above.parent) for (const { constraint, targets } of above.lines) if (constraint.type === type && constraint.operator === 'equ' && targets.includes(box)) return targets.length === 1;
	return false;
}
/** Depth from which a box is in another part of the graphic than a second one. */
function apart(box: Box, other: Box, level: Box): number {
	let [a, b]: [Box, Box] = [box, other];
	while (a.depth > b.depth) a = a.parent!;
	while (b.depth > a.depth) b = b.parent!;
	while (a !== b) [a, b] = [a.parent!, b.parent!];
	if (a === other && other !== level && (a.type === 'lin' || a.type === 'composite')) return a.depth + 1;
	// Boxes of a list become smaller together, so that nothing changes between them.
	return a.type === 'composite' ? a.depth + 2 : Infinity;
}
/** Give a node a value that its layout found, and hand it on by the constraints of `owner` that refer to it. */
export function carryOut(box: Box, type: string, value: number, budget: Budget, owner = box): void {
	box.values.set(type, value);
	for (const { constraint, targets, source } of owner.lines) {
		if (source !== box || constraint.refType !== type || constraint.operator === 'gte' || constraint.operator === 'lte') continue;
		budget.spend(targets.length + 1);
		for (const target of targets) if (target !== box) target.values.set(constraint.type, value * constraint.factor);
	}
}
/** Carry the constraints of one node out. */
export function evaluateOwn(box: Box, root: Box, budget: Budget): void {
	keepRatio(box);
	for (const line of box.lines) {
		const { constraint: { type, refType, factor, value: fixed, operator }, targets, source, group } = line;
		budget.spend(targets.length + 1);
		const own = source === box && targets[0] === box && (refType === 'w' || refType === 'h');
		// A side that follows the other one of the same shape goes by what that is without it.
		if (source && targets.length === 1 && targets[0] === source && operator === 'equ' && factor === 1) source.square = false;
		const base = refType ? source && (own ? frameOf(box, refType, box) : valueOf(source, refType, box)) : fixed;
		if (base === undefined) continue;
		const free = refType !== undefined && FREE.has(refType) && source !== box && source!.parent !== box;
		// What is added to a size counts for the box alone.
		const added = refType === 'w' || refType === 'h' ? (source!.values.get(`${refType}Off`) ?? 0) : 0;
		const plain = refType ? (base - added) * factor : base;
		for (const target of targets) {
			const value = free ? together(line, box, target, added) * factor : (!refType || (box.parent?.type === 'cycle' && /^user[A-Z]$/.test(refType))) && (target !== box || box.type !== 'conn') && (type === 'w' || type === 'h') ? plain * zoomed(box, type) : target === box ? (source === box && refType && /^user[A-Z]$/.test(refType) && (type === 'w' || type === 'h') ? plain * between(box, type, box.owners.get(refType)) : plain) : plain * squeezed(box, type, refType, source === box);
			if (target === root && (type === 'w' || type === 'h')) continue;
			if (operator === 'equ') {
				if (!isFont(type)) target.groups.set(type, group);
				if (source === target && refType !== type && 'wh'.includes(type) && 'wh'.includes(refType ?? '-') && factor === 1) target.square = !target.node.algorithm.params.has('ar');
			}
			// Nothing changes no value that is there.
			if (!refType && !fixed && operator !== 'lte' && operator !== 'gte' && !type.endsWith('Marg') && (operator === 'equ' || isFont(type) || (target === box && (target.values.has(type) || type === 'h')))) continue;
			// What the nodes around a node say about it goes before what it says itself.
			if (target === box && operator === 'none' && !isFont(type) && target.values.has(type) && target.owners.get(type) !== box) continue;
			if (operator === 'equ') target.fixed.add(type);
			else if (operator === 'none' && target.fixed.has(type)) continue;
			if (operator === 'none' || operator === 'equ') target.factors.set(type, factor);
			if (operator === 'gte' || operator === 'lte') {
				// A length that the layout only passes on binds boxes that are kept equal. A single one only does not grow beyond it.
				if (source === box && operator === 'lte' && refType && /^user[A-Z]$/.test(refType) && isAlone(box, type)) {
					box.ceilings.set(type, value);
					continue;
				}
				// A side that is no more than one that follows it is not bound by that.
				if (own && operator === 'lte' && refType !== type && box.lines.some(({ constraint: other, targets: [first] }) => first === box && other.type === refType && other.refType === type && other.operator === 'none' && other.factor * factor >= 1)) continue;
				// A side that is at least a share of the other one makes that smaller, and does not grow itself.
				if (operator === 'gte' && source === target && target !== box && factor > 0 && ((type === 'h' && refType === 'w') || (type === 'w' && refType === 'h'))) {
					const side = target.values.get(type);
					if (side !== undefined && target.values.has(refType)) {
						if (!target.most.has(refType)) target.most.set(refType, new Map());
						target.most.get(refType)!.set(line, side / factor);
					}
					continue;
				}
				const bounds = operator === 'gte' ? target.least : target.most;
				if (!bounds.has(type)) bounds.set(type, new Map());
				if (operator === 'lte' && isFont(type) && refType && isFont(refType) && factor < 1) {
					// A share of another font binds once that font became smaller, in whole points.
					bounds.get(type)!.set(line, base < (source?.values.get(refType) ?? 0) ? Math.round(value) : Infinity);
					// It goes before a smaller share of the same font.
					if (box.lines.some(({ constraint: other, source: from, targets: others }) => from === source && other.type === type && other.refType === refType && other.operator === 'none' && other.factor < factor && others.includes(target))) target.values.set(type, value);
					continue;
				}
				bounds.get(type)!.set(line, value);
			} else {
				target.values.set(type, value);
				target.owners.set(type, box);
				if (target === box && !refType) target.plain.add(type);
				else target.plain.delete(type);
				if (source === box && target.parent === box && (refType === 'w' || refType === 'h')) target.tied.add(type);
				else target.tied.delete(type);
			}
			if (target === box && (type === 'w' || type === 'h')) keepRatio(box);
		}
	}
}
