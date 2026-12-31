/**
 * The algorithms of layout definitions (ECMA-376 part 1, 21.4.7.2): each one
 * places the children of a box, and makes texts and boxes fit by the rules.
 *
 * @module ppt/diagram/arrange
 */

import type { Budget } from './data.js';
import { curveOf, endPoints, endsOf, isCurve, leave, linkOf, ringOf, type Spot } from './connect.js';
import { Unlaid, type Rule } from './definition.js';
import type { PresNode } from './expand.js';
import { containersOf, growTree, leavesOf } from './hierarchy.js';
import { Box, carryOut, evaluate, evaluateBelow, evaluateOwn, frameOf, leastFont, MM, targetsOf, uniteFonts, valueOf, zoomed } from './solve.js';
import { bulletIndent, heightOf, lineCount, textFrame, type Frame, type Paragraph } from './text-box.js';

export interface Settings {
	readonly face: string;
	readonly budget: Budget;
	readonly paragraphs: (node: PresNode) => Paragraph[];
}
const near = 1e-6;

/** Largest factor in steps of PowerPoint with which something fits: it halves until it does and comes back in nine steps. */
function shrink(fits: (factor: number) => boolean): number {
	if (fits(1)) return 1;
	let low = 0.5;
	for (let i = 0; !fits(low); i++) {
		low /= 2;
		if (i > 30) return low;
	}
	let high = low * 2;
	for (let i = 0; i < 9; i++) {
		const middle = (low + high) / 2;
		if (fits(middle)) low = middle;
		else high = middle;
	}
	return low;
}
/** Smallest factor up to a limit with which something fits, in five steps; the limit when nothing does. */
function grow(limit: number, fits: (factor: number) => boolean, nearly?: (factor: number) => boolean, from = 1, isPart = false): number {
	if (fits(from)) return from;
	let [low, high] = [from, limit];
	const growing = isPart ? from : 1;
	if (limit === Infinity) {
		for (high = growing * 2; !fits(high); high *= 2) {
			low = high;
			if (high <= 1e4) continue;
			if (!nearly) return high;
			if (nearly(from)) return from;
			return grow(limit, nearly, undefined, from);
		}
	} else if (limit <= from) return from;
	else if (!fits(limit)) {
		if (!nearly || nearly(from)) return nearly ? from : limit;
		if (!nearly(limit)) return limit;
		fits = nearly;
	}
	for (let i = 0; i < 5; i++) {
		const middle = (low + high) / 2;
		if (fits(middle)) high = middle;
		else low = middle;
	}
	return high;
}

/** Largest factor from a least one up to 1 with which something fits, in five steps; the least one when nothing does. */
function approach(least: number, fits: (factor: number) => boolean): number {
	let [low, high] = [least, 1];
	for (let i = 0; i < 5; i++) {
		const middle = (low + high) / 2;
		if (fits(middle)) low = middle;
		else high = middle;
	}
	return low;
}
/** Frame around boxes; undefined when none of them takes room up. */
const sized = (values: ReadonlyMap<string, number>, size: string, near: string, far: string): boolean => values.has(size) || (values.has(near) && values.has(far));
function around(boxes: readonly Box[]): Frame | undefined {
	const frames = boxes.filter((next) => (next.type === 'conn' ? next.w || next.h : next.w && next.h) && (next.type === 'sp' ? next.node.shape.type !== 'none' || next.children.length > 0 || sized(next.values, 'w', 'l', 'r') === sized(next.values, 'h', 't', 'b') : next.type !== 'composite' || next.extent)).map((next) => (next.extent ? { x: next.x + next.extent.x, y: next.y + next.extent.y, w: next.extent.w, h: next.extent.h } : next));
	if (!frames.length) return undefined;
	const [x, y] = [Math.min(...frames.map((item) => item.x)), Math.min(...frames.map((item) => item.y))];
	return { x, y, w: Math.max(...frames.map((item) => item.x + item.w)) - x, h: Math.max(...frames.map((item) => item.y + item.h)) - y };
}

/** How much further apart than its own rules say a circle can put boxes. */
const MAX_SPREAD = 100;
/** Whether a box makes its children smaller in both directions at once. */
const zooms = (box: Box): boolean => box.type === 'snake' || box.type === 'cycle' || (box.type === 'lin' && box.param('fallback', '1D') === '2D');
/** Whether the text of a box turns with its shape. */
export const turnsText = (box: Box): boolean => {
	const kind = box.param('autoTxRot', 'upr');
	return kind === 'none' || (kind === 'grav' && box.turn > 0 && box.turn < 360);
};
/** Whether a box is a head with a list below it that grow as far as their texts need. */
const isColumn = (box: Box): boolean => box.type === 'composite' && box.node.rules.some(({ type, value, target }) => type === 'h' && value === Infinity && target.relation === 'self');
/** Whether a box stands in a column, where its width takes no room from the others. */
const isStacked = ({ parent }: Box): boolean => parent?.type === 'lin' && /^from[TB]$/.test(parent.param('linDir', 'fromL'));
/** Size of a shape in a box of a size: what is turned is as large as the box can hold. */
function turnedSize({ turn, node: { shape } }: Box, w: number, h: number): readonly [number, number] {
	if (shape.rotation % 180 === 0 || shape.type === 'none') return [w, h];
	const [cos, sin] = [Math.abs(Math.cos((turn * Math.PI) / 180)), Math.abs(Math.sin((turn * Math.PI) / 180))];
	const less = Math.min(w, h) / 2;
	// In a long and narrow box it touches the long sides only.
	if (less * 2 <= 2 * sin * cos * Math.max(w, h) + near) return [less / (w >= h ? sin : cos), less / (w >= h ? cos : sin)];
	return [(w * cos - h * sin) / (cos * cos - sin * sin), (h * cos - w * sin) / (cos * cos - sin * sin)];
}
/** Size of the shape that the text of a box is in. A quarter turn is left to the text. */
function roomOf(box: Box, w: number, h: number): readonly [number, number] {
	if (box.node.shape.rotation % 90 === 0) return [w, h];
	const [wide, high] = turnedSize(box, w, h);
	return isSide(box.turn) && turnsText(box) ? [high, wide] : [wide, high];
}
/** Frame of the text in a box of a size, as the text sees it. */
export function textPlace(box: Box, w: number, h: number): Frame {
	const { shape } = box.node;
	const turn = box.turn;
	// A box that a circle leans keeps its text frame when the text leans with it.
	const side = isSide(turn) && (box.rotation % 90 === 0 || !turnsText(box));
	const frame = side ? textFrame(shape.type, h, w, box.adjustments) : textFrame(shape.type, w, h, box.adjustments);
	if (turnsText(box) || !turn) return frame;
	if (!side) return turn > 90 && turn < 270 ? { ...frame, x: w - frame.x - frame.w, y: h - frame.y - frame.h } : frame;
	// The text stands upright in a shape that lies on its side.
	return turn < 180 ? { x: w - frame.y - frame.h, y: frame.x, w: frame.h, h: frame.w } : { x: frame.y, y: h - frame.x - frame.w, w: frame.h, h: frame.w };
}
export const isSide = (turn: number): boolean => (turn >= 45 && turn < 135) || (turn >= 225 && turn < 315);

export class Arranger {
	/** Set when a font became smaller, so that all has to be placed again. */
	#again = false;
	/** Set when a box took others with it that have to be as large. */
	#grew = false;
	/** Growth of widths that made a row too long; `free` when the row had room for it. */
	readonly #widths = new Map<Map<string, number>, { by: number; free: boolean; after: number }>();
	constructor(readonly root: Box, readonly width: number, readonly height: number, readonly settings: Settings) {
		for (const box of root.order) if (box.type === 'tx') box.paragraphs = settings.paragraphs(box.node);
		uniteFonts(root);
	}
	run(): void {
		for (let i = 0; i < 200; i++) {
			this.#again = false;
			for (const box of this.root.order) {
				box.grown.clear();
				box.slot = undefined;
				box.spread = 1;
				box.zoom = box.fitX = box.fitY = box.ownX = box.ownY = box.crossX = box.crossY = box.tightX = box.tightY = 1;
				box.extent = undefined;
				box.shares.clear();
				for (const { group } of box.lines) {
					group.grown.clear();
					group.before = undefined;
				}
			}
			evaluate(this.root, this.width, this.height, this.settings.budget);
			this.#size(this.root);
			this.place(this.root, 1);
			if (!this.#again) this.#connect();
			if (this.#again) continue;
			// Columns that just fill the room at the least font can be too long for PowerPoint already.
			for (const box of this.root.order) if (isColumn(box) && box.parent?.type === 'lin' && box.children[1] && (around(box.children)?.h ?? 0) > box.parent.h * 0.995 && box.children.every((item) => valueOf(item, 'primFontSz')! <= leastFont(item))) throw new Unlaid('Text is too long for the columns of the graphic');
			return;
		}
		throw new Unlaid('Layout does not come to rest');
	}
	/** Draw the connectors between the shapes, and fit their texts. */
	#connect(): void {
		const conns = this.root.order.filter((box) => box.type === 'conn');
		if (!conns.length) return;
		const spots = new Map<Box, Spot>(spotsOf(this.root).map(({ box, ...spot }) => {
			// A list counts for an arrow as what is in it.
			const { type, extent, zoom } = box;
			return [box, extent && type === 'lin' ? { x: spot.x + extent.x * spot.scale * zoom, y: spot.y + extent.y * spot.scale * zoom, w: extent.w * spot.scale * zoom, h: extent.h * spot.scale * zoom, scale: spot.scale } : spot];
		}));
		// Curves around a cycle follow the circle that its shapes are on.
		for (const cycle of new Set(conns.filter(isCurve).map((conn) => conn.parent))) {
			if (cycle?.type !== 'cycle') continue;
			this.settings.budget.spend(cycle.children.length + 10);
			const ring = ringOf(cycle, spots);
			if (ring) carryOut(cycle, 'diam', (ring.radius * 2) / spots.get(cycle)!.scale, this.settings.budget);
		}
		/** The least distance of connectors that the layout makes equally long. */
		const equal = new Map<unknown, number>();
		const lengthOf = ({ points: [[x, y], [toX, toY]] }: ReturnType<typeof endPoints>): number => Math.hypot(toX - x, toY - y);
		for (const conn of conns) {
			this.settings.budget.spend(5);
			const group = conn.groups.get('connDist');
			const ends = group && !isCurve(conn) ? endsOf(conn) : undefined;
			if (ends) equal.set(group, Math.min(equal.get(group) ?? Infinity, lengthOf(endPoints(conn, ends, spots))));
		}
		for (const conn of conns) {
			this.settings.budget.spend(10);
			conn.link = undefined;
			const ends = endsOf(conn);
			if (!ends) continue;
			const { scale } = spots.get(conn)!;
			const run = endPoints(conn, ends, spots);
			const { points } = run;
			const whole = lengthOf(run);
			const length = equal.get(conn.groups.get('connDist')) ?? whole;
			conn.values.set('connDist', length / scale);
			evaluateOwn(conn, this.root, this.settings.budget);
			conn.values.set('connDist', length / scale);
			evaluateOwn(conn, this.root, this.settings.budget);
			const of = (type: string, share = 0): number => (conn.values.get(type) ?? (length / scale) * share) * scale;
			const arrow = conn.param('dim', '2D') === '2D';
			const pads = [of('begPad', arrow ? 0.22 : 0) + (whole - length) / 2, of('endPad', arrow ? 0.25 : 0) + (whole - length) / 2] as const;
			if (isCurve(conn)) {
				const size = (type: string, share: number): number => (conn.values.get(type) ?? (valueOf(conn, 'h', conn) ?? 0) * share) * scale;
				if (!conn.values.has('diam')) throw new Unlaid('Layout has a curved connector without a diameter');
				conn.link = curveOf(conn, run, pads, { diameter: of('diam'), stem: size('stemThick', 0.6), headLength: size('wArH', 0.5), headHeight: size('hArH', 1) });
			} else conn.link = linkOf(conn, run, pads, this.#thickness(conn, points) * scale, conn.values.has('bendDist') ? of('bendDist') * (conn.parent?.spread ?? 1) : undefined);
			for (const text of conn.children) {
				text.w = conn.link.w / scale;
				text.h = conn.link.h / scale;
				if (text.type === 'tx') this.#text(text, scale, false);
				if (this.#again) return;
			}
		}
	}
	/** Height of an arrow, or of the bar when it has no heads. */
	#thickness(conn: Box, [[x, y], [toX, toY]]: readonly [readonly [number, number], readonly [number, number]]): number {
		if (conn.param('begSty', 'noArr') === 'noArr' && conn.param('endSty', 'arr') === 'noArr' && conn.param('dim', '2D') === '2D') return conn.values.get('stemThick') ?? valueOf(conn, 'h', conn)! * 0.6;
		const type = conn.parent?.type === 'lin' && Math.abs(toY - y) > Math.abs(toX - x) ? 'w' : 'h';
		if (conn.param('dim', '2D') === '1D' && conn.param('connRout', 'stra') === 'stra' && !conn.values.has(type)) return 0;
		return conn.values.get('hArH') ?? valueOf(conn, type, conn)! * (conn.plain.has(type) ? conn.parent?.spread ?? 1 : 1);
	}
	/** Remember all fonts, to have them again after an attempt that lowered some. */
	#keepFonts(): () => void {
		const { order } = this.root;
		this.settings.budget.spend(order.length);
		const caps = order.filter((box) => box.type === 'tx').map((box) => ({ box, own: [...box.caps], shared: [...box.fonts.values()].map((font) => ({ font, most: font.most })) }));
		return () => {
			for (const { box, own, shared } of caps) {
				box.caps.clear();
				for (const [type, value] of own) box.caps.set(type, value);
				for (const { font, most } of shared) font.most = most;
			}
			this.#again = false;
		};
	}
	/** Lower a font; everything is placed again after that. */
	#cap(box: Box, type: string, value: number): void {
		const shared = box.fonts.get(type);
		if (shared) shared.most = value;
		else box.caps.set(type, value);
		this.#again = true;
	}
	/** Whether the contents of a box fit it. `scale` is the zoom of all boxes around it. */
	place(box: Box, scale: number): boolean {
		this.settings.budget.spend(5);
		const good = this.#arrange(box, scale);
		// A box without a limit is as large as what it holds.
		if (box.extent && box.w === Infinity) box.w = box.extent.w;
		if (box.extent && box.h === Infinity) box.h = box.extent.h;
		return good;
	}
	#arrange(box: Box, scale: number): boolean {
		switch (box.type) {
			case 'tx':
				return this.#text(box, scale);
			case 'conn':
				return true;
			case 'sp':
				return !box.children.length || this.#composite(box, scale);
			case 'lin':
				return this.#line(box, scale);
			case 'snake':
				return this.#snake(box, scale);
			case 'cycle':
				return this.#cycle(box, scale);
			case 'pyra':
				return this.#pyramid(box, scale);
			case 'hierChild':
			case 'hierRoot':
				return this.#tree(box, scale);
			case 'composite':
				return this.#composite(box, scale);
			default:
				throw new Unlaid(`Layout uses the algorithm ${box.type}`);
		}
	}
	#size(box: Box): void {
		box.w = valueOf(box, 'w', box)!;
		box.h = valueOf(box, 'h', box)!;
	}
	#textFits(box: Box, scale: number, breaks = false): boolean {
		this.settings.budget.spend(box.paragraphs.reduce((sum, { text }) => sum + 1 + text.length / 8, 1));
		if (box.paragraphs.every(({ text }) => !text)) return true;
		const frame = textPlace(box, ...roomOf(box, box.w * scale * MM, box.h * scale * MM));
		const of = (type: string): number => valueOf(box, type)!;
		const params = box.node.algorithm.params;
		const share = (name: string, standard: number): number => Number(params.get(name) ?? standard) / 100;
		const height = heightOf(box.paragraphs, { first: of('primFontSz'), below: of('secFontSz') }, frame.w - of('lMarg') - of('rMarg'), {
			face: this.settings.face, lineShare: share('lnSpPar', 90), childShare: share('lnSpCh', 90), after: share('lnSpAfParP', 35), afterChild: share('lnSpAfChP', 15), breaks: breaks && box.parent && isColumn(box.parent) ? 'known' : breaks,
		});
		return height <= frame.h - of('tMarg') - of('bMarg') - 0.015;
	}
	/** Whether every paragraph of a box has room for it on one line, however high they are together. */
	#linesFit(box: Box, scale: number): boolean {
		const frame = textPlace(box, ...roomOf(box, box.w * scale * MM, box.h * scale * MM));
		const room = frame.w - valueOf(box, 'lMarg')! - valueOf(box, 'rMarg')!;
		return box.paragraphs.every(({ text, level, bold, size: own }) => {
			const size = own ?? valueOf(box, level ? 'secFontSz' : 'primFontSz')!;
			return lineCount(text, room - level * (level ? bulletIndent(size) : 0), size, bold, this.settings.face) === 1;
		});
	}
	#text(box: Box, scale: number, size = true): boolean {
		const holder = box.groups.get('w')?.grown ?? box.grown;
		const kept = size ? this.#widths.get(holder) : undefined;
		// Once the row is made smaller, a box with a list takes no more room than it wants by itself.
		const zoom = zoomed(box, 'w');
		if (kept) holder.set('w', kept.free && zoom < 1 && kept.by * zoom > 1 ? Math.min(kept.after, kept.by * zoom) / zoom : kept.free ? kept.after : kept.by);
		if (size) this.#size(box);
		if (this.#textFits(box, scale)) return true;
		for (const rule of box.node.rules) {
			if (this.#rule(box, rule, scale)) return true;
			if (this.#again) return false;
		}
		return false;
	}
	/** Carry a rule for the text of a box out. Says whether the text fits then. */
	#rule(box: Box, { type, value, factor }: Rule, scale: number): boolean {
		if (type === 'primFontSz' || type === 'secFontSz') {
			for (let size = Math.floor(valueOf(box, type)!); size > value; ) {
				this.#cap(box, type, --size);
				evaluateOwn(box, this.root, this.settings.budget);
				this.#size(box);
				if (this.#textFits(box, scale)) return true;
				// A box that can be of any width tries every font with that.
				if (box.node.rules.some((rule) => rule.type === 'w' && rule.value === Infinity)) return false;
			}
			return false;
		}
		if (type === 'w' || type === 'h' || type === 'diam') {
			// Once its containers are smaller, a box does not grow any more.
			const holder = box.groups.get(type)?.grown ?? box.grown;
			const zoom = type === 'diam' ? 1 : zoomed(box, type);
			const wide = type === 'w' && zoom < 1 ? this.#widths.get(holder) : undefined;
			if (zoom < 1 && !(wide?.free && wide.by * zoom > 1)) return false;
			const before = holder.get(type) ?? 1;
			const base = valueOf(box, type)! / before;
			if (!(base > 0) || base === Infinity) return false;
			const limit = Math.min(Math.min(box.ceilings.get(type) ?? Infinity, ...(box.most.get(type)?.values() ?? [])) / base, value === Infinity ? Infinity : Number.isNaN(factor) ? value / (box.values.get(type) ?? base) : factor / (box.factors.get(type) ?? 1));
			// No height helps a word that is too long for a line, so that it is broken once the font is as small as it can be.
			const tall = type === 'h' && value === Infinity && !(valueOf(box, 'primFontSz')! > leastFont(box));
			const attempt = (by: number): boolean => {
				holder.set(type, by);
				evaluateOwn(box, this.root, this.settings.budget);
				this.#size(box);
				return this.#textFits(box, scale, tall);
			};
			// When the whole text fits at no width, that is enough at which each of its paragraphs would fit on a line of its own.
			const nearly = type === 'w' && (value === Infinity || !isStacked(box) || !(valueOf(box, 'primFontSz')! > leastFont(box))) ? (by: number): boolean => {
				attempt(by);
				return this.#linesFit(box, scale);
			} : undefined;
			if (wide) {
				wide.after = grow(limit, (by) => attempt(by / zoom), (by) => nearly!(by / zoom), wide.after);
				attempt(Math.min(wide.after, wide.by * zoom) / zoom);
				if (holder.get(type) !== before && holder !== box.grown) this.#grew = true;
				return true;
			}
			const kept = this.#widths.get(holder);
			// A width that is enough for a text stays when the font becomes smaller later.
			const by = !(before < limit) ? before : grow(limit, attempt, nearly, before, type === 'h');
			if (type === 'w' && value === Infinity && by > before && by * base > (box.parent?.w ?? Infinity) + near && valueOf(box, 'primFontSz')! > leastFont(box)) {
				// It takes the whole width of what it is in when that is enough.
				if (attempt(box.parent!.w / base)) return true;
				attempt(before);
				return false;
			}
			const fits = attempt(by);
			if (nearly && value !== Infinity && !isStacked(box) && by > before) {
				const after = fits || by < limit ? by : kept?.after ?? 1;
				if (!kept) this.#widths.set(holder, { by, after, free: false });
				else if (kept.free) kept.after = by;
				else [kept.by, kept.after] = [by, after];
			}
			if (by !== before && holder !== box.grown) this.#grew = true;
			return fits;
		}
		return false;
	}
	/**
	 * Fit the children of a box: by the rules of the box, one after the other, and when
	 * these are used up by making the children smaller. `needs` says how much of the
	 * room along and across the children take up.
	 */
	#settle(box: Box, scale: number, needs: (zoom: number) => { readonly w: number; readonly h: number }, shape: 'both' | 'each'): boolean {
		const { children } = box;
		const { rules } = box.node;
		const { budget } = this.settings;
		const inside = (): boolean => {
			let good = true;
			let grew = this.#grew;
			for (let turn = 0; turn < 3; turn++) {
				good = true;
				this.#grew = false;
				for (const next of children) {
					this.#size(next);
					next.extent = undefined;
					good = this.place(next, scale * box.zoom) && good;
					if (this.#again) return false;
				}
				// Boxes can go by the size of others, which has changed now.
				const sizes = children.map((next) => [valueOf(next, 'w', next)!, valueOf(next, 'h', next)!]);
				evaluateBelow(box, this.root, budget);
				grew ||= this.#grew;
				if (!this.#grew && children.every((next, i) => valueOf(next, 'w', next)! === sizes[i]![0] && valueOf(next, 'h', next)! === sizes[i]![1])) break;
			}
			// Boxes that are kept equal can be in other containers too.
			this.#grew = grew;
			return good;
		};
		const fits = (type?: 'w' | 'h', by = 1): boolean => {
			const need = needs(by);
			return (type === 'h' || need.w <= box.w + near) && (type === 'w' || need.h <= box.h + near);
		};
		const release = (): void => {
			if (children.every((next) => next.fitX === 1 && next.fitY === 1)) return;
			for (const next of children) {
				next.fitX = next.fitY = next.ownX = next.ownY = next.crossX = next.crossY = 1;
				next.slot = undefined;
			}
			evaluateBelow(box, this.root, budget);
		};
		release();
		/** Rules that name a size, once they were carried out. */
		const aimed = new Set<Rule>();
		/** Widths that grew stay so only when that made the row too long. */
		const finish = (good: boolean): boolean => {
			const wide = children.map((next) => this.#widths.get(next.groups.get('w')?.grown ?? next.grown)).filter((item) => item && !item.free);
			if (!wide.length) return good;
			const zoom = zoomed(children[0]!, 'w');
			if (zoom < 1 ? !wide.some((item) => item!.by * zoom > 1) : wide.length > 1) return good;
			for (const item of wide) {
				item!.free = true;
				item!.after = 1;
			}
			for (const next of children) (next.groups.get('w')?.grown ?? next.grown).delete('w');
			evaluateBelow(box, this.root, budget);
			return inside() && !this.#again;
		};
		box.zoom = 1;
		for (let i = 0; i < 6; i++) {
			budget.spend(children.length + 1);
			let good = inside();
			if (this.#again) return false;
			// A container that may grow takes the size of what it holds.
			for (const { type, target, value } of rules) {
				if ((type !== 'w' && type !== 'h') || value !== Infinity || target.relation !== 'self' || fits(type)) continue;
				const need = needs(1)[type];
				box.grown.set(type, (box.grown.get(type) ?? 1) * (need / box[type]));
				box[type] = need;
			}
			if (good && fits(undefined, box.zoom)) return finish(true);
			for (const rule of rules) {
				const { type, target, value, factor } = rule;
				const boxes = targetsOf(box, target);
				if (type === 'primFontSz' || type === 'secFontSz') {
					const now = Math.max(...boxes.map((item) => valueOf(item, type)!));
					if (now > value && !(good && fits())) {
						for (const item of boxes) if (valueOf(item, type)! === now) this.#cap(item, type, now - 1);
						return false;
					}
				} else if ((type === 'w' || type === 'h') && target.relation !== 'self' && boxes.length && (value === 0 ? !fits(type) : (!Number.isNaN(factor) || (value > 0 && value < Infinity)) && (!fits() || (!good && value > 0 && !aimed.has(rule))))) {
					if (value > 0 && !good && !aimed.has(rule)) release();
					const size = valueOf(boxes[0]!, type)!;
					const least = value === 0 ? 0 : value > 0 ? value / size : factor / (boxes[0]!.factors.get(type) ?? 1);
					// Texts that do not fit make their boxes at once as large as the rule lets them be.
					const grows = value > 0 && least > 1 && !good;
					if (!grows && (!(least < 1) || (Number.isNaN(value) && fits()))) continue;
					aimed.add(rule);
					// Others can go by the size, so that the constraints are carried out again.
					const attempt = (by: number): void => {
						for (const item of boxes) item.shares.set(type, by);
						evaluate(this.root, this.width, this.height, budget);
						for (const next of children) {
							next.extent = undefined;
							this.#size(next);
						}
					};
					attempt(grows ? least : value !== 0 ? approach(least, (by) => {
						if (this.#again) return false;
						attempt(by);
						if (Number.isNaN(factor)) {
							inside();
							return !this.#again && fits();
						}
						// Fonts are found once the size is.
						const undo = this.#keepFonts();
						inside();
						if (this.#again) undo();
						return fits();
					}) : shrink((by) => {
						attempt(by);
						return fits(type);
					}));
					// Columns that have become narrower grow from the start again.
					if (value === 0) for (const next of children) if (isColumn(next) || next.type === 'lin') for (const item of next.children) if (item.type === 'tx' && zoomed(item, 'h') === 1) (item.groups.get('h')?.grown ?? item.grown).delete('h');
					good = inside();
					if (this.#again) return false;
				}
			}
			if (fits(undefined, box.zoom)) return finish(good);
			// What is too large in a container that zooms, within one that does so too, is left to the outer one.
			if (shape === 'both' && box.parent && zooms(box.parent)) return good;
			// So is what is too long in a list within a list, when nothing sets how long it is.
			if (shape === 'each' && box.type === 'lin' && box.parent?.type === 'lin' && !box.values.has(/^from[LR]$/.test(box.param('linDir', 'fromL')) ? 'w' : 'h')) return good;
			{
				const first = box.param('linDir', 'fromL') === 'fromL' || box.param('linDir', 'fromL') === 'fromR' ? 'w' : 'h';
				const main = shrink((by) => fits(first, by));
				const other = main === 1 ? shrink((by) => fits(first === 'w' ? 'h' : 'w', by)) : 1;
				const [x, y] = shape === 'both' ? (() => { const by = shrink((zoom) => fits(undefined, zoom)); return [by, by]; })() : first === 'w' ? [main, other] : [other, main];
				const slots = new Map<string, { w: number; h: number }>();
				for (const next of children) {
					const slot = slots.get(next.node.name) ?? { w: 0, h: 0 };
					slot.w = Math.max(slot.w, (next.extent?.w ?? next.w) * x);
					slot.h = Math.max(slot.h, (next.extent?.h ?? next.h) * y);
					slots.set(next.node.name, slot);
					next.slot = slot;
				}
				for (const next of children) {
					// What counts is how much room the contents take up.
					const rooms = { w: frameOf(next, 'w', next)!, h: frameOf(next, 'h', next)! };
					for (const [type, all] of [['w', x], ['h', y]] as const) {
						if (all === 1) continue;
						const [fit, side] = type === 'w' ? (['fitX', 'fitY'] as const) : (['fitY', 'fitX'] as const);
						const across = shape === 'each' && type !== first;
						// An arrow stays as thick as it is, but not thicker than the row.
						const by = across && next.type === 'conn' ? (next[type] > box[type] ? box[type] / next[type] : 1) : all;
						// A side that goes by the other one has become smaller with that already.
						if (across && next.owners.get(type) === next && !next.plain.has(type)) next[fit] = Math.min(next[fit], next[side]);
						// A size that nothing sets stays that of the room, but what is inside becomes smaller.
						if (shape === 'both' && !next.inner && !next.values.has(type)) {
							next[fit] *= by;
							next[type === 'w' ? 'ownX' : 'ownY'] /= by;
							continue;
						}
						const room = rooms[type];
						const used = Math.max(next.inner?.[type] ?? 0, next.extent?.[type] ?? next[type]);
						if (shape === 'each' && !next.inner && next.type === 'composite' && used > room * 1.001 && room !== Infinity) {
							// PowerPoint lets the head of such a box cover its list then, by sizes that are not known.
							if (type === 'h' && isColumn(next)) throw new Unlaid('Text is too long for the columns of the graphic');
							next[type === 'w' ? 'crossX' : 'crossY'] *= by;
						} else if (used && room && room !== Infinity && (shape === 'each' || next.inner || used > room)) next[type === 'w' ? 'ownX' : 'ownY'] *= used / room;
						next[fit] *= by;
					}
				}
				evaluateBelow(box, this.root, budget);
			}
		}
		return false;
	}
	#line(box: Box, scale: number): boolean {
		const direction = box.param('linDir', 'fromL');
		const flat = direction === 'fromL' || direction === 'fromR';
		const { children } = box;
		const finite = (size: number): number => (size === Infinity ? 0 : size);
		const length = (next: Box, type: 'w' | 'h'): number => (next.type === 'sp' && next.node.shape.type === 'none' && !next.values.has(type) ? 0 : finite(next.extent?.[type] ?? next[type]));
		const along = (next: Box): number => length(next, flat ? 'w' : 'h');
		const thick = (next: Box): number => length(next, flat ? 'h' : 'w');
		/** From the first start to the last end, as spaces can go back. */
		const reach = (): { from: number; to: number } => {
			let [at, from, to] = [0, 0, 0];
			for (const next of children) {
				at += along(next);
				from = Math.min(from, at);
				to = Math.max(to, at);
			}
			return { from, to };
		};
		const most = (): number => children.reduce((all, next) => Math.max(all, thick(next)), 0);
		const good = this.#settle(box, scale, (zoom) => {
			const { from, to } = reach();
			const [long, thick] = [(to - from) * zoom, most() * zoom];
			return flat ? { w: long, h: thick } : { w: thick, h: long };
		}, box.param('fallback', '1D') === '2D' ? 'both' : 'each');
		if (this.#again) return false;
		const [room, side] = flat ? [box.w, box.h] : [box.h, box.w];
		const place = (name: string, rest: number): number => (name === 'l' || name === 't' ? 0 : name === 'r' || name === 'b' ? finite(rest) : finite(rest) / 2);
		const { from, to } = reach();
		const all = (to - from) * box.zoom;
		const first = place(box.param(flat ? 'horzAlign' : 'vertAlign', 'ctr'), room - all);
		let at = first - from * box.zoom;
		const deep = most() * box.zoom;
		const start = place(box.param(flat ? 'vertAlign' : 'horzAlign', 'ctr'), side - deep);
		const within = box.param(flat ? 'nodeVertAlign' : 'nodeHorzAlign', 'ctr');
		for (const next of direction === 'fromR' || direction === 'fromB' ? [...children].reverse() : children) {
			const other = start + place(within, deep - thick(next) * box.zoom);
			[next.x, next.y] = flat ? [at, other] : [other, at];
			if (next.extent) {
				next.x -= next.extent.x * box.zoom;
				next.y -= next.extent.y * box.zoom;
			}
			at += along(next) * box.zoom;
		}
		box.extent = flat ? { x: first, y: start, w: all, h: deep } : { x: start, y: first, w: deep, h: all };
		return good;
	}
	/** Room between boxes. Boxes that were made smaller are closer to each other too. */
	#space(box: Box, name: string): number {
		const { source, constraint } = [...box.lines].reverse().find((line) => line.constraint.type === name && line.targets[0] === box && line.constraint.refType && line.source?.parent === box && line.constraint.operator !== 'lte' && line.constraint.operator !== 'gte') ?? {};
		const type = constraint?.refType;
		const most = Math.min(...(box.most.get(name)?.values() ?? [])) * (box.children[0]?.fitY ?? 1);
		if (source?.slot && (type === 'w' || type === 'h')) return Math.min(most, source.slot[type] * constraint!.factor);
		return (valueOf(box, name) ?? 0) * (box.children[0]?.fitY ?? 1);
	}
	/** Rows of boxes, each of which starts where the last one is full. */
	#snake(box: Box, scale: number): boolean {
		const flat = box.param('flowDir', 'row') === 'row';
		const [long, deep] = flat ? (['w', 'h'] as const) : (['h', 'w'] as const);
		const isGap = ({ node }: Box): boolean => node.point.type === 'sibTrans' || node.content[0]?.type === 'sibTrans';
		const size = (next: Box, type: 'w' | 'h'): number => {
			const value = next.type === 'sp' && next.node.shape.type === 'none' && !next.values.has(type) ? 0 : next.extent?.[type] ?? next[type];
			return value === Infinity ? 0 : value;
		};
		const items: { readonly box: Box; gap: number }[] = [];
		const measure = (): void => {
			items.length = 0;
			let gap = 0;
			for (const next of box.children) {
				if (isGap(next)) gap += size(next, long);
				else {
					items.push({ box: next, gap });
					gap = 0;
				}
			}
		};
		const kind = box.param('bkpt', 'endCnv');
		const fixed = kind === 'fixed' ? Math.max(1, Number(box.param('bkPtFixedVal', '2'))) : 0;
		const spacing = (): number => this.#space(box, 'sp');
		const shift = Number(box.values.get('alignOff') ?? 0);
		/** Boxes in each row of a balanced list. */
		let balanced = 0;
		interface Row { readonly items: readonly { readonly box: Box; readonly gap: number }[]; readonly long: number; readonly deep: number; readonly next: number }
		const rowsAt = (zoom: number): Row[] => {
			this.settings.budget.spend(items.length + 1);
			const split = (most: number, by = zoom): Row[] => {
				const rows: { box: Box; gap: number }[][] = [];
				let used = 0;
				for (const item of items) {
					const row = rows.at(-1);
					const more = item.gap + size(item.box, long);
					if (row && row.length < most && (fixed || (used + more) * by <= box[long] + near)) {
						row.push(item);
						used += more;
					} else {
						rows.push([item]);
						used = size(item.box, long);
					}
				}
				let first = 0;
				return rows.map((row) => {
					first += row.length;
					return { items: row, long: row.reduce((sum, item, i) => sum + (i ? item.gap : 0) + size(item.box, long), 0), deep: Math.max(...row.map((item) => size(item.box, deep))), next: items[first]?.gap ?? 0 };
				});
			};
			if (kind !== 'bal') return split(fixed || Infinity);
			// Balanced rows stay as they are when their boxes become smaller.
			if (!balanced || items.every(({ box: next }) => next.fitX === 1 && next.fitY === 1)) balanced = Math.ceil(items.length / split(Infinity, 1).length);
			return split(balanced, 0);
		};
		/** Starts of the rows, along and across, without the zoom. */
		const starts = (rows: readonly Row[]): { readonly along: number; readonly down: number }[] => {
			let [along, down] = [0, 0];
			return rows.map((row) => {
				const at = { along, down };
				along += shift * (size(row.items[0]!.box, long) + (row.items[1]?.gap ?? row.next));
				down += row.deep + spacing();
				return at;
			});
		};
		const reach = (rows: readonly Row[]): { readonly from: number; readonly long: number; readonly top: number; readonly deep: number } => {
			const at = starts(rows);
			const [from, top] = [Math.min(...at.map(({ along }) => along)), Math.min(...at.map(({ down }) => down))];
			return { from, top, long: Math.max(...rows.map((row, i) => at[i]!.along + row.long)) - from, deep: Math.max(...rows.map((row, i) => at[i]!.down + row.deep)) - top };
		};
		const good = this.#settle(box, scale, (zoom) => {
			measure();
			if (!items.length) return { w: 0, h: 0 };
			const all = reach(rowsAt(zoom));
			return flat ? { w: all.long * zoom, h: all.deep * zoom } : { w: all.deep * zoom, h: all.long * zoom };
		}, 'both');
		if (this.#again) return false;
		measure();
		if (!items.length) return good;
		const { zoom } = box;
		const rows = rowsAt(zoom);
		const all = reach(rows);
		const at = starts(rows);
		const place = (name: string, rest: number): number => (rest === Infinity ? 0 : name === 'l' || name === 't' ? 0 : name === 'r' || name === 'b' ? rest : rest / 2);
		const left = place(box.param('horzAlign', 'ctr'), box.w - (flat ? all.long : all.deep) * zoom);
		const top = place(box.param('vertAlign', 'ctr'), box.h - (flat ? all.deep : all.long) * zoom);
		const corner = box.param('grDir', 'tL');
		const [fromRight, fromBottom] = [/R/.test(corner), /b/.test(corner)];
		const back = box.param('contDir', 'sameDir') === 'revDir';
		const centred = box.param('off', 'off') === 'ctr';
		rows.forEach((row, i) => {
			let along = at[i]!.along - all.from + (centred ? (all.long - row.long) / 2 : 0);
			row.items.forEach(({ box: next, gap }, k) => {
				if (k) along += gap;
				let [x, y] = [along, at[i]!.down - all.top + (row.deep - size(next, deep)) / 2];
				const length = size(next, long);
				if (back && i % 2) x = all.long - x - length;
				along += length;
				if (!flat) [x, y] = [y, x];
				const [w, h] = [size(next, 'w'), size(next, 'h')];
				if (fromRight) x = (flat ? all.long : all.deep) - x - w;
				if (fromBottom) y = (flat ? all.deep : all.long) - y - h;
				next.x = left + (x - (next.extent?.x ?? 0)) * zoom;
				next.y = top + (y - (next.extent?.y ?? 0)) * zoom;
			});
		});
		box.extent = { x: left, y: top, w: (flat ? all.long : all.deep) * zoom, h: (flat ? all.deep : all.long) * zoom };
		return good;
	}
	/** A tree: its outermost box places all shapes in it. */
	#tree(box: Box, scale: number): boolean {
		const { budget } = this.settings;
		const leaves = leavesOf(box);
		const containers = containersOf(box);
		const frame = (zoom: number, spread: number): Frame & { readonly items: ReturnType<typeof growTree> } => {
			const items = growTree(box, zoom, spread, budget);
			if (!items.length) return { x: 0, y: 0, w: 0, h: 0, items };
			let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
			for (const { x, y, w, h } of items) {
				left = Math.min(left, x);
				top = Math.min(top, y);
				right = Math.max(right, x + w);
				bottom = Math.max(bottom, y + h);
			}
			return { x: left, y: top, w: right - left, h: bottom - top, items };
		};
		let good = true;
		const inside = (): void => {
			good = true;
			for (const next of leaves) {
				this.#size(next);
				next.extent = undefined;
				good = this.place(next, scale) && good;
				if (this.#again) return;
			}
		};
		for (const next of containers) if (next !== box) next.fitX = next.fitY = next.ownX = next.ownY = 1;
		evaluateBelow(box, this.root, budget);
		for (const next of leaves) {
			next.extent = undefined;
			this.#size(next);
		}
		// Within a container that zooms, that one makes the whole tree smaller.
		const outer = box.parent && zooms(box.parent) ? box.fitX : undefined;
		const zoom = outer !== undefined ? 1 : shrink((by) => {
			const { w, h } = frame(by, by);
			return w <= box.w + near && h <= box.h + near;
		});
		if (zoom !== 1) {
			for (const next of box.children) next.fitX = next.fitY = zoom;
			evaluateBelow(box, this.root, budget);
		}
		const spread = outer ?? zoom;
		for (const next of containers) next.spread = spread;
		inside();
		if (this.#again) return false;
		const all = frame(1, spread);
		const place = (name: string, rest: number): number => (rest === Infinity || name === 'l' || name === 't' ? 0 : name === 'r' || name === 'b' ? rest : rest / 2);
		const [x, y] = [place(box.param('horzAlign', 'ctr'), box.w - all.w), place(box.param('vertAlign', 'ctr'), box.h - all.h)];
		for (const next of containers) if (next !== box) next.x = next.y = 0;
		for (const item of all.items) {
			item.box.x = item.x - all.x + x - (item.box.extent?.x ?? 0);
			item.box.y = item.y - all.y + y - (item.box.extent?.y ?? 0);
		}
		box.extent = { x, y, w: all.w, h: all.h };
		return good;
	}
	/** Boxes around a circle, with one in its middle if the layout says so. */
	#cycle(box: Box, scale: number): boolean {
		const isLink = ({ node, type }: Box): boolean => type === 'conn' || /Trans$/.test((node.content[0] ?? node.point).type);
		const items = box.children.filter((next) => !isLink(next));
		const links = box.children.flatMap((link, i) => {
			const from = box.children[i - 1];
			return link.type === 'conn' && from && items.includes(from) ? [{ from, link }] : [];
		});
		const middle = box.param('ctrShpMap', 'none') === 'fNode' ? items.shift() : undefined;
		const start = Number(box.param('stAng', '0'));
		const span = Number(box.param('spanAng', '360'));
		const along = box.param('rotPath', 'none') === 'alongPath';
		const step = items.length < 2 ? 0 : Math.abs(span) >= 360 ? span / items.length : span / (items.length - 1);
		const angles = items.map((_, i) => ((start + step * i) * Math.PI) / 180);
		if (along) items.forEach((next, i) => { next.rotation = start + step * i; });
		const isRound = ({ node }: Box): string => node.shape.type;
		/** How far a box reaches from its middle in a direction. */
		const reach = (next: Box, dx: number, dy: number): number => {
			const [x, y] = leave({ x: -next.w / 2, y: -next.h / 2, w: next.w, h: next.h }, isRound(next), [dx, dy]);
			return Math.hypot(x, y);
		};
		const radius = (): number => {
			const wanted = this.#space(box, 'sibSp');
			const found = radiusWith(wanted);
			// Boxes that turn with the circle and would reach its middle stand side by side.
			return along && wanted < 0 && items.some((next) => found < Math.min(next.w, next.h) / 2) ? radiusWith(0) : found;
		};
		// A diameter that a node around the circle gives it is the least one.
		const given = valueOf(box, 'diam') ?? 0;
		const wide = box.owners.get('diam') !== box && Number.isFinite(given) && given > 0 ? given : 0;
		const radiusWith = (between: number): number => {
			const inner = this.#space(box, 'sp');
			let most = wide / 2;
			items.forEach((next, i) => {
				const [dx, dy] = [Math.sin(angles[i]!), -Math.cos(angles[i]!)];
				if (middle) most = Math.max(most, reach(middle, dx, dy) + inner + reach(next, -dx, -dy));
				const k = i + 1 < items.length ? i + 1 : Math.abs(span) >= 360 && items.length > 1 ? 0 : -1;
				if (k < 0) return;
				const [tx, ty] = [Math.sin(angles[k]!) - dx, -Math.cos(angles[k]!) - dy];
				const chord = Math.hypot(tx, ty);
				if (chord > near) most = Math.max(most, (reach(next, tx, ty) + between + reach(items[k]!, -tx, -ty)) / chord);
			});
			return most;
		};
		/** Places around the middle of the circle, and the frame around them. */
		const places = (long = radius()): Frame => {
			items.forEach((next, i) => {
				next.x = Math.sin(angles[i]!) * long - next.w / 2;
				next.y = -Math.cos(angles[i]!) * long - next.h / 2;
			});
			if (middle) [middle.x, middle.y] = [-middle.w / 2, -middle.h / 2];
			const all = middle ? [middle, ...items] : items;
			if (!all.length) return { x: 0, y: 0, w: 0, h: 0 };
			const [x, y] = [Math.min(...all.map((next) => next.x)), Math.min(...all.map((next) => next.y))];
			// A link starts where the box before it does, and can be the larger one of both.
			const right = ({ from, link }: { from: Box; link: Box }): number => from.x + (link.values.has('w') ? link.w : 0);
			const bottom = ({ from, link }: { from: Box; link: Box }): number => from.y + (link.values.has('h') ? link.h : 0);
			return {
				x, y,
				w: Math.max(...all.map((next) => next.x + next.w), ...links.map(right)) - x,
				h: Math.max(...all.map((next) => next.y + next.h), ...links.map(bottom)) - y,
			};
		};
		this.settings.budget.spend(items.length * 4);
		const good = this.#settle(box, scale, (zoom) => {
			const { w, h } = places();
			return { w: w * zoom, h: h * zoom };
		}, 'both');
		if (this.#again) return false;
		// Boxes that the frame made smaller in one direction move apart until the circle fills it in the other.
		const close = radius();
		const inside = (long: number): boolean => {
			const { w, h } = places(long);
			return w <= box.w + near && h <= box.h + near;
		};
		let long = close;
		if (!wide && close > near && inside(close)) {
			while (long < close * MAX_SPREAD && inside(long * 2)) long *= 2;
			for (let step = long / 2; step > close / 1000; step /= 2) if (inside(long + step)) long += step;
		}
		const frame = places(long);
		const place = (name: string, rest: number): number => (rest === Infinity || name === 'l' || name === 't' ? 0 : name === 'r' || name === 'b' ? rest : rest / 2);
		const [x, y] = [place(box.param('horzAlign', 'ctr'), box.w - frame.w), place(box.param('vertAlign', 'ctr'), box.h - frame.h)];
		for (const next of middle ? [middle, ...items] : items) {
			next.x += x - frame.x;
			next.y += y - frame.y;
		}
		box.extent = { x, y, w: frame.w, h: frame.h };
		return good;
	}
	/** Whether a box is the whole graphic: the outermost one, or one that fills it. */
	#isWhole(box: Box): boolean {
		for (let item = box; item.parent; item = item.parent) {
			if (item.parent.type !== 'composite' || Math.abs(item.w - this.width) > near || Math.abs(item.h - this.height) > near) return false;
		}
		return true;
	}
	/** Levels of a pyramid from its first child down, each with a list beside it that begins on its slope. */
	#pyramid(box: Box, scale: number): boolean {
		const levels = box.children.filter(({ node }) => (node.content[0] ?? node.point).type !== 'sibTrans');
		if (!levels.length) return true;
		if (box.param('pyraAcctPos', 'aft') !== 'aft' || box.param('txDir', 'fromT') !== 'fromT' || !/^from[BT]$/.test(box.param('linDir', 'fromB'))) throw new Unlaid('Layout has a pyramid of another kind');
		if (!(box.w < Infinity) || !(box.h < Infinity)) throw new Unlaid('Layout has a pyramid without a size');
		this.settings.budget.spend(levels.length * 20);
		const named = (from: Box, name: string): Box | undefined => from.children.find((next) => name && next.node.name === box.param(name, ''));
		const beside = Math.min(1, Math.max(0, valueOf(box, 'pyraAcctRatio') ?? 0));
		const stands = box.param('linDir', 'fromB') === 'fromB';
		const wide = box.w * (1 - beside);
		const slope = wide / 2 / levels.length;
		const deep = box.h / levels.length;
		let good = true;
		levels.forEach((next, i) => {
			const long = stands ? i + 1 : levels.length - i;
			[next.x, next.y, next.w, next.h] = [0, deep * i, box.w, deep];
			next.extent = undefined;
			const give = (item: Box | undefined, x: number, w: number): void => {
				if (!item) return;
				for (const [type, value] of [['w', w], ['h', deep], ['ctrX', x + w / 2], ['ctrY', deep / 2]] as const) carryOut(item, type, value, this.settings.budget, next);
				const bend = slope / Math.min(w, deep);
				item.bent = new Map(item.node.shape.type === 'trapezoid' ? [[1, bend]] : stands ? [[1, 0], [2, bend]] : [[1, bend], [2, 0]]);
				if (stands ? item.node.shape.type !== 'trapezoid' : item.node.shape.type === 'trapezoid') item.rotation = 180;
			};
			const left = (wide - slope * 2 * long) / 2;
			const right = left + slope * 2 * long;
			give(named(next, 'pyraLvlNode'), left, slope * 2 * long);
			for (const name of ['pyraAcctBkgdNode', 'pyraAcctTxNode']) give(named(next, name), right - slope, box.w - right + slope);
			for (const item of next.children) {
				this.#size(item);
				[item.x, item.y] = [valueOf(item, 'ctrX', item)! - item.w / 2, valueOf(item, 'ctrY', item)! - item.h / 2];
				if (item.type === 'tx') good = this.#text(item, scale) && good;
				else if (item.type !== 'sp') throw new Unlaid('Layout has a pyramid of another kind');
				if (this.#again) return;
			}
		});
		return good && !this.#again;
	}
	/** Make children of a composite smaller by its rules when all together are too large for it. */
	#lessen(box: Box): void {
		for (const { type, target, value, factor } of box.node.rules) {
			if ((type !== 'w' && type !== 'h') || target.relation === 'self' || !Number.isNaN(value) || !(factor > 0)) continue;
			const boxes = targetsOf(box, target);
			const least = boxes.length ? factor / (boxes[0]!.factors.get(type) ?? 1) : 1;
			if (!(least < 1)) continue;
			const fits = (by: number): boolean => {
				this.settings.budget.spend(box.children.length + 1);
				for (const item of boxes) item.shares.set(type, by);
				evaluateBelow(box, this.root, this.settings.budget);
				const [start, end] = type === 'w' ? ['l', 'r'] : ['t', 'b'];
				const ends = box.children.map((next) => [valueOf(next, start!)!, valueOf(next, end!)!] as const);
				return Math.max(...ends.map(([, to]) => to)) - Math.min(...ends.map(([from]) => from)) <= frameOf(box, type, box)! + near;
			};
			if (!fits(boxes[0]!.shares.get(type) ?? 1)) fits(approach(least, fits));
		}
	}
	/** Height that boxes kept equal can have: that of the first one, which they grow with. */
	#mostHeight(box: Box): number {
		const group = box.groups.get('h');
		if (!group || zoomed(box, 'h') === 1 || !box.node.rules.some(({ type, target, value }) => type === 'h' && value === Infinity && target.relation === 'self')) return Infinity;
		const first = box.parent?.children.find((next) => next.groups.get('h') === group);
		return !first?.extent || first === box ? Infinity : Math.max(first.h, first.extent.h);
	}
	#composite(box: Box, scale: number, turn = 0): boolean {
		if (!turn && box.node.rules.length) this.#lessen(box);
		let good = true;
		let before: Box | undefined;
		for (const next of box.children) {
			if (before?.children.length) {
				// What was placed before can have become smaller, and others go by it.
				for (let up: Box | undefined = box; up; up = up.parent) evaluateOwn(up, this.root, this.settings.budget);
				evaluateBelow(next, this.root, this.settings.budget);
			}
			before = next;
			this.#size(next);
			good = this.place(next, scale) && good;
			if (this.#again) return false;
			[next.x, next.y] = [valueOf(next, 'l')!, valueOf(next, 't')!];
		}
		if (box.type === 'sp') return good;
		let extent = around(box.children);
		if (!extent) return good;
		if (box.slot && (box.inner || box.parent?.type === 'snake')) {
			// PowerPoint places the children again in the room that they take up, but does not size them again.
			const size = box.inner ?? box;
			const [wide, high] = [Math.min(1, box.slot.w / size.w), Math.min(1, box.slot.h / size.h)];
			const [byX, byY] = box.inner ? [Math.min(wide, high), Math.min(wide, high)] : [wide, high];
			if (Math.min(byX, byY) < 1 - near) {
				for (const next of box.children) {
					const at = (type: string): number => valueOf(next, type)! * (next.tied.has(type) ? (/[lrX]$/.test(type) ? byX : byY) : 1);
					next.x = next.values.has('l') ? at('l') : next.values.has('r') ? at('r') - next.w : next.values.has('ctrX') ? at('ctrX') - next.w / 2 : 0;
					next.y = next.values.has('t') ? at('t') : next.values.has('b') ? at('b') - next.h : next.values.has('ctrY') ? at('ctrY') - next.h / 2 : 0;
				}
				extent = around(box.children)!;
			}
		}
		if (turn < 4 && this.#isWhole(box)) {
			// What stands out of the graphic is made smaller in that direction only.
			let [x, y] = [this.width / extent.w, this.height / extent.h];
			// A graphic that keeps its proportions becomes smaller as a whole.
			if (Number(box.param('ar', '0'))) x = y = Math.min(x, y);
			if (x < 0.999 || y < 0.999) {
				if (x < 0.999) for (const name of ['crossX', 'tightX'] as const) box[name] *= x;
				if (y < 0.999) for (const name of ['crossY', 'tightY'] as const) box[name] *= y;
				evaluateBelow(box, this.root, this.settings.budget);
				return this.#composite(box, scale, turn + 1);
			}
		}
		const most = this.#mostHeight(box);
		if (extent.h > most * 1.001) {
			const by = most / extent.h;
			for (const next of box.children) {
				next.y = extent.y + (next.y - extent.y) * by;
				next.h *= by;
			}
			extent = { ...extent, h: most };
		}
		// What the children take up stands in the middle of the frame, if the layout does not say otherwise.
		const shift = (name: string, size: 'w' | 'h', from: number): number => {
			const at = box.param(name, 'ctr');
			const rest = frameOf(box, size, box)! - extent[size];
			return rest === Infinity || at === 'none' ? 0 : (at === 'l' || at === 't' ? 0 : at === 'r' || at === 'b' ? rest : rest / 2) - from;
		};
		const [x, y] = [shift('horzAlign', 'w', extent.x), shift('vertAlign', 'h', extent.y)];
		for (const next of box.children) {
			next.x += x;
			next.y += y;
		}
		box.extent = { x: extent.x + x, y: extent.y + y, w: extent.w, h: extent.h };
		return good;
	}
}

/** Boxes with their frames in the graphic as they are seen. */
function spotsOf(root: Box): (Spot & { readonly box: Box })[] {
	const list: (Spot & { readonly box: Box })[] = [];
	const walk = (box: Box, x: number, y: number, scale: number): void => {
		list.push({ box, x, y, w: box.w * scale, h: box.h * scale, scale });
		for (const next of box.children) walk(next, x + next.x * scale, y + next.y * scale, scale * box.zoom);
	};
	walk(root, 0, 0, 1);
	return list;
}
export interface Placed {
	readonly box: Box;
	readonly x: number;
	readonly y: number;
	readonly w: number;
	readonly h: number;
	readonly rotation: number;
	/** Frame that the turned shape fills. */
	readonly seen: Frame;
}
/** All boxes with their places in the graphic, in millimetres. */
export function placed(root: Box): Placed[] {
	return spotsOf(root).map(({ box, x, y, w, h }) => {
		const link = box.link ?? (box.parent?.type === 'conn' ? box.parent.link : undefined);
		if (link) return { box, x: link.x, y: link.y, w: link.w, h: link.h, rotation: link.rotation, seen: link };
		const rotation = box.turn;
		const seen = { x, y, w, h };
		if (box.node.shape.rotation % 180 === 0 || box.node.shape.type === 'none') return { box, x, y, w, h, rotation, seen };
		const [width, height] = turnedSize(box, w, h);
		if (width < -near || height < -near) throw new Unlaid('Layout turns a shape that does not fit its frame');
		return { box, x: x + (w - width) / 2, y: y + (h - height) / 2, w: width, h: height, rotation, seen };
	});
}
