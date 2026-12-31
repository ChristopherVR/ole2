/**
 * The part of an area inside another one, for formats that only limit a
 * drawing to rectangles. One of the two has to be a single convex form: the
 * other is cut along each of its sides.
 *
 * @module utils/clip-figures
 */

export interface ClipPoint {
	readonly x: number;
	readonly y: number;
}
export interface ClipArea {
	readonly figures: readonly (readonly ClipPoint[])[];
	/** Whether a place counts as inside by the direction of the outlines around it, or by their number. */
	readonly winding: boolean;
}
/** How much smaller than its hull a form may be that still counts as convex: places are whole numbers in most files. */
const NEAR = 0.005;

const turn = (a: ClipPoint, b: ClipPoint, c: ClipPoint): number => (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
const areaOf = (points: readonly ClipPoint[]): number =>
	points.reduce((sum, { x, y }, i) => sum + x * points[(i + 1) % points.length]!.y - points[(i + 1) % points.length]!.x * y, 0) / 2;

/** How often an outline goes around: a star that crosses itself does so more than once, and can still have the area of its hull. */
function roundsOf(points: readonly ClipPoint[]): number {
	const steps = points.map((point, i) => ({ x: points[(i + 1) % points.length]!.x - point.x, y: points[(i + 1) % points.length]!.y - point.y })).filter(({ x, y }) => x || y);
	const turned = steps.reduce((sum, { x, y }, i) => {
		const next = steps[(i + 1) % steps.length]!;
		return sum + Math.atan2(x * next.y - y * next.x, x * next.x + y * next.y);
	}, 0);
	return Math.round(Math.abs(turned) / (2 * Math.PI));
}

/** The outline of a convex form without places that lie on its sides, or `undefined` for any other form. */
export function convexOutline(points: readonly ClipPoint[]): ClipPoint[] | undefined {
	const sorted = [...points].sort((a, b) => a.x - b.x || a.y - b.y);
	const chain = (list: readonly ClipPoint[]): ClipPoint[] => {
		const hull: ClipPoint[] = [];
		for (const point of list) {
			while (hull.length > 1 && turn(hull.at(-2)!, hull.at(-1)!, point) <= 0) hull.pop();
			hull.push(point);
		}
		return hull.slice(0, -1);
	};
	const hull = [...chain(sorted), ...chain(sorted.reverse())];
	const area = areaOf(hull);
	return hull.length > 2 && Math.abs(areaOf(points)) >= area * (1 - NEAR) && roundsOf(points) === 1 ? hull : undefined;
}

/** What lies on the inner side of a line. Every piece gets an outline of its own, so that nothing is left between them. */
function half(area: ClipArea, from: ClipPoint, to: ClipPoint): ClipArea {
	const whole: (readonly ClipPoint[])[] = [];
	const chains: ClipPoint[][] = [];
	/** Where outlines cross the line: chains in pairs of start and end. */
	const crossings: { readonly place: number; readonly inward: boolean; partner: number }[] = [];
	const along = ({ x, y }: ClipPoint): number => (x - from.x) * (to.x - from.x) + (y - from.y) * (to.y - from.y);
	for (const points of area.figures) {
		const sides = points.map((point) => turn(from, to, point));
		const first = sides.findIndex((side, i) => side >= 0 && sides.at(i - 1)! < 0);
		if (first < 0) {
			if (sides.every((side) => side >= 0)) whole.push(points);
			continue;
		}
		// The walk starts where the outline comes in, so it ends outside and every chain has an end.
		for (let step = 0; step < points.length; step++) {
			const i = (first + step) % points.length, before = i ? i - 1 : points.length - 1;
			const [point, last, side, old] = [points[i]!, points[before]!, sides[i]!, sides[before]!];
			if (side < 0 !== old < 0) {
				const share = old / (old - side), cross = { x: last.x + (point.x - last.x) * share, y: last.y + (point.y - last.y) * share };
				if (side >= 0) chains.push([cross]);
				else chains.at(-1)!.push(cross);
				crossings.push({ place: along(cross), inward: side >= 0, partner: -1 });
			}
			if (side >= 0) chains.at(-1)!.push(point);
		}
	}
	const open: number[] = [];
	for (const at of crossings.map((_, i) => i).sort((a, b) => crossings[a]!.place - crossings[b]!.place)) {
		const other = open.at(-1);
		if (other !== undefined && (!area.winding || crossings[other]!.inward !== crossings[at]!.inward)) {
			[crossings[other]!.partner, crossings[at]!.partner] = [at, other];
			open.pop();
		} else open.push(at);
	}
	const used = new Set<number>();
	for (let i = 0; i < chains.length; i++) {
		const piece: ClipPoint[] = [];
		for (let at = i * 2; at >= 0 && !used.has(at >> 1); at = crossings[at ^ 1]!.partner) {
			used.add(at >> 1);
			const chain = chains[at >> 1]!;
			for (let k = 0; k < chain.length; k++) piece.push(chain[at % 2 ? chain.length - 1 - k : k]!);
		}
		if (piece.length > 2) whole.push(piece);
	}
	return { figures: whole, winding: area.winding };
}

/** What two areas share, or `undefined` if neither is one convex form. */
export function sharedArea(a: ClipArea, b: ClipArea): ClipArea | undefined {
	for (const [form, other] of [[a, b], [b, a]] as const) {
		const hull = form.figures.length === 1 ? convexOutline(form.figures[0]!) : undefined;
		if (hull) return hull.reduce((rest, from, i) => half(rest, from, hull[(i + 1) % hull.length]!), other);
	}
	return undefined;
}
