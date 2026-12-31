/** Right-angled path of a dynamic connector between two boxes with nothing in between.
 *
 * The rules come from about 3,000 connectors that Visio 16 drew between close, touching and
 * overlapping rectangles, 700 of them on pages with another spacing and 600 with connection points.
 * A third of the samples was kept back until the rules were final. */

export interface VsdBox {
	readonly left: number;
	readonly right: number;
	readonly bottom: number;
	readonly top: number;
}

export interface VsdRoutePoint {
	readonly x: number;
	readonly y: number;
}
type Point = VsdRoutePoint;

/** Spacing cells of a page, in inches on the page. */
export interface VsdRouteSpacing {
	readonly lineToNode: Point;
	readonly blockSize: Point;
	readonly avenueSize: Point;
}

export const VSD_USUAL_SPACING: VsdRouteSpacing = {
	lineToNode: { x: 0.125, y: 0.125 },
	blockSize: { x: 0.25, y: 0.25 },
	avenueSize: { x: 0.375, y: 0.375 },
};

export function isUsualVsdSpacing(spacing: VsdRouteSpacing): boolean {
	return (['lineToNode', 'blockSize', 'avenueSize'] as const).every((name) =>
		(['x', 'y'] as const).every((axis) => Math.abs(spacing[name][axis] - VSD_USUAL_SPACING[name][axis]) < 1e-6),
	);
}

export interface VsdBoxRoute {
	readonly path: readonly Point[];
	/** False where the samples show no rule for the choice between two paths. */
	readonly known: boolean;
}

type Side = 'up' | 'down' | 'left' | 'right';
type Turn = { readonly path: readonly Point[]; readonly length: number };

const EPSILON = 1e-9;
/** Share of the shorter side of each box that two boxes face each other with at least. */
const FACING = 0.1;
/** Added to the length of a path that starts against the direction to the other shape. */
const PENALTY = 0.25;
/** Between paths around both boxes whose lengths differ by less than this, but not nothing, rounding decides. Of
 * equal ones Visio takes the first of top, bottom, left and right. */
const CLOSE = 1e-3;
/** Centres that are nearer to each other than this along an axis are not surely on the side where they seem to be:
 * Visio chose as if they lay on the other one at up to 0.07 inch. */
const LEVEL = 0.125;
const OPPOSITE: Readonly<Record<Side, Side>> = { up: 'down', down: 'up', left: 'right', right: 'left' };

const mean = (a: number, b: number): number => (a + b) / 2;
const isUpright = (side: Side): boolean => side === 'up' || side === 'down';

function lengthOf(path: readonly Point[]): number {
	return path.slice(1).reduce((sum, to, i) => {
		const from = path[i]!;
		return sum + Math.abs(to.x - from.x) + Math.abs(to.y - from.y);
	}, 0);
}

/** How far to the right and up the corner of a path with one bend lies. */
const endOf = ({ path }: Turn): number => path[1]!.x + path[1]!.y;

/** Middle of the part of a side that the other box leaves free, on the side `towards`. */
function freeMiddle(box: VsdBox, other: VsdBox, side: Side, towards: Side): number {
	const upright = isUpright(side);
	const [low, high] = upright ? [box.left, box.right] : [box.bottom, box.top];
	const [from, to] = upright ? [other.left, other.right] : [other.bottom, other.top];
	const covered = {
		up: other.top > box.top + EPSILON,
		down: other.bottom < box.bottom - EPSILON,
		left: other.left < box.left - EPSILON,
		right: other.right > box.right + EPSILON,
	}[side];
	if (!covered || to <= low || from >= high) return mean(low, high);
	return towards === 'left' || towards === 'down' ? mean(low, from) : mean(to, high);
}

/** Path that leaves both boxes at the same side; the shortest of the four. */
function around(a: VsdBox, b: VsdBox, spacing: VsdRouteSpacing, dx: number, dy: number): VsdBoxRoute {
	const offset = (axis: 'x' | 'y'): number => Math.min(spacing.avenueSize[axis] / 3, spacing.lineToNode[axis]);
	const [ax, bx] = [mean(a.left, a.right), mean(b.left, b.right)];
	const [ay, by] = [mean(a.bottom, a.top), mean(b.bottom, b.top)];
	const upright = (y: number, from: number, to: number): Point[] => [
		{ x: ax, y: from }, { x: ax, y }, { x: bx, y }, { x: bx, y: to },
	];
	const level = (x: number, from: number, to: number): Point[] => [
		{ x: from, y: ay }, { x, y: ay }, { x, y: by }, { x: to, y: by },
	];
	const paths = [
		upright(Math.max(a.top, b.top) + offset('y'), a.top, b.top),
		upright(Math.min(a.bottom, b.bottom) - offset('y'), a.bottom, b.bottom),
		level(Math.min(a.left, b.left) - offset('x'), a.left, b.left),
		level(Math.max(a.right, b.right) + offset('x'), a.right, b.right),
	];
	const lengths = paths.map(lengthOf);
	const choose = (x: number, y: number) => {
		const costs = lengths.map((length, i) => {
			const against = i < 2 ? x < EPSILON && y > EPSILON : x > EPSILON && y < EPSILON;
			return length + (against ? PENALTY : 0);
		});
		const least = Math.min(...costs);
		return { best: costs.findIndex((cost) => cost < least + 1e-6), isAlone: costs.every((cost) => cost < least + 1e-6 || cost > least + CLOSE) };
	};
	const { best, isAlone } = choose(dx, dy);
	// `dx` and `dy` are double the distances of the centres.
	const signs = (d: number): number[] => (Math.abs(d) < EPSILON ? [0] : Math.abs(d) < 2 * LEVEL ? [-1, 1] : [d]);
	const isSure = signs(dx).every((x) => signs(dy).every((y) => choose(x, y).best === best));
	return { path: paths[best]!, known: isAlone && isSure };
}

/** Which of two shapes have a connection point in the middle of each side, where lines then end. */
export interface VsdPinnedEnds {
	readonly from: boolean;
	readonly to: boolean;
}

/** Where a line that crosses two sides runs: through the middle of what they share, or through the
 * connection point of one of them if the other side reaches as far. */
function through(low: number, high: number, a: number | undefined, b: number | undefined): number | undefined {
	if (a !== undefined && b !== undefined && Math.abs(a - b) > EPSILON) return undefined;
	const at = a ?? b ?? mean(low, high);
	return at >= low - EPSILON && at <= high + EPSILON ? at : undefined;
}

/** How far two ranges reach over each other: how much lies side by side, but for one inside the other how far it
 * reaches from the nearer end; negative for the gap between them. */
export function sharedLength(a: readonly [number, number], b: readonly [number, number]): number {
	return Math.min(a[1] - b[0], b[1] - a[0]);
}

/** An end that is not glued and lies in the other shape, close to a side: straight to that side. */
function toNearSide(end: VsdBox, box: VsdBox, isFirst: boolean, facing: number): VsdBoxRoute {
	const [x, y] = [end.left, end.bottom];
	const sides = [
		{ gap: x - box.left, at: { x: box.left, y } }, { gap: box.right - x, at: { x: box.right, y } },
		{ gap: y - box.bottom, at: { x, y: box.bottom } }, { gap: box.top - y, at: { x, y: box.top } },
	].sort((p, q) => p.gap - q.gap);
	const [near, next] = sides as [(typeof sides)[0], (typeof sides)[0]];
	return { path: isFirst ? [{ x, y }, near.at] : [near.at, { x, y }], known: next.gap >= facing + EPSILON };
}

/** Advantage of a way through the top or bottom over one through a side at which Visio changes to it, and the
 * range around it in which the samples show no rule. */
const INSIDE_LIMIT = { up: -0.25, down: 0.19, usual: 0 } as const;
const INSIDE_UNSURE = 0.1;

/** An end that is not glued and lies well inside the other shape: out of the shape and around to it. */
function fromInside(end: VsdBox, box: VsdBox, isFirst: boolean, spacing: VsdRouteSpacing): VsdBoxRoute {
	const [x, y] = [end.left, end.bottom];
	const [cx, cy] = [mean(box.left, box.right), mean(box.bottom, box.top)];
	const out = (axis: 'x' | 'y'): number => Math.min(spacing.avenueSize[axis] / 3, spacing.lineToNode[axis]);
	const upright = ([box.top + out('y'), box.bottom - out('y')] as const).map((line, i): Point[] =>
		[{ x: cx, y: i ? box.bottom : box.top }, { x: cx, y: line }, { x, y: line }, { x, y }]);
	const level = ([box.right + out('x'), box.left - out('x')] as const).map((line, i): Point[] =>
		[{ x: i ? box.left : box.right, y: cy }, { x: line, y: cy }, { x: line, y }, { x, y }]);
	const ordered = (paths: readonly Point[][]): readonly [Turn, Turn] => {
		const [first, second] = paths.map((path): Turn => ({ path, length: lengthOf(path) })) as [Turn, Turn];
		return first.length <= second.length ? [first, second] : [second, first];
	};
	const [[tall, tall2], [flat, flat2]] = [ordered(upright), ordered(level)];
	const limit = x < cx - EPSILON && y > cy + EPSILON ? INSIDE_LIMIT.up : x > cx + EPSILON && y < cy - EPSILON ? INSIDE_LIMIT.down : INSIDE_LIMIT.usual;
	const lead = tall.length - flat.length - limit;
	const [best, second] = lead < 0 ? [tall, tall2] : [flat, flat2];
	const known = Math.abs(lead) > INSIDE_UNSURE && second.length - best.length > 1e-6;
	return { path: isFirst ? [...best.path].reverse() : best.path, known };
}

/** Path between two boxes; undefined where they touch or overlap so that no side is free enough. */
export function vsdBoxRoute(
	a: VsdBox,
	b: VsdBox,
	spacing = VSD_USUAL_SPACING,
	pinned: VsdPinnedEnds = { from: false, to: false },
): VsdBoxRoute | undefined {
	const anyPinned = pinned.from || pinned.to;
	const [ax, ay] = [mean(a.left, a.right), mean(a.bottom, a.top)];
	const [bx, by] = [mean(b.left, b.right), mean(b.bottom, b.top)];
	const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
	const facing = FACING * (shorter(a) + shorter(b));
	const sharedX = sharedLength([a.left, a.right], [b.left, b.right]);
	const sharedY = sharedLength([a.bottom, a.top], [b.bottom, b.top]);
	// Double the distance between the centres.
	const dx = b.left + b.right - a.left - a.right;
	const dy = b.bottom + b.top - a.bottom - a.top;
	const right = dx > -EPSILON;
	const up = dy > -EPSILON;
	const facesX = sharedX >= facing - EPSILON;
	const facesY = sharedY >= facing - EPSILON;
	const inner = [a, b].find(({ left, right, bottom, top }) => right - left < EPSILON && top - bottom < EPSILON);
	if (inner && sharedX > EPSILON && sharedY > EPSILON) {
		if (!facesX || !facesY) return toNearSide(inner, inner === a ? b : a, inner === a, facing);
		return fromInside(inner, inner === a ? b : a, inner === a, spacing);
	}
	if (facesX && facesY) {
		const route = around(a, b, spacing, dx, dy);
		// With connection points the choice between two sides was only seen where neither has a penalty.
		return anyPinned && dx * dy < -EPSILON ? { ...route, known: false } : route;
	}
	const [fromX, fromY] = pinned.from ? [ax, ay] : [];
	const [toX, toY] = pinned.to ? [bx, by] : [];
	if (facesY && sharedX < -EPSILON) {
		const y = through(Math.max(a.bottom, b.bottom), Math.min(a.top, b.top), fromY, toY);
		if (y !== undefined) {
			return { path: [{ x: right ? a.right : a.left, y }, { x: right ? b.left : b.right, y }], known: true };
		}
	}
	if (facesX && sharedY < -EPSILON) {
		const x = through(Math.max(a.left, b.left), Math.min(a.right, b.right), fromX, toX);
		if (x !== undefined) {
			return { path: [{ x, y: up ? a.top : a.bottom }, { x, y: up ? b.bottom : b.top }], known: true };
		}
	}

	/** Two bends between sides that face each other, the first of them near the first shape. */
	const detour = (): VsdBoxRoute | undefined => {
		const jog = { x: spacing.avenueSize.x / 2, y: spacing.avenueSize.y / 2 };
		if (facesX) {
			const [from, to] = [up ? a.top : a.bottom, up ? b.bottom : b.top];
			const y = from + (up ? jog.y : -jog.y);
			const known = -sharedY >= jog.y + spacing.lineToNode.y - EPSILON;
			return { path: [{ x: ax, y: from }, { x: ax, y }, { x: bx, y }, { x: bx, y: to }], known };
		}
		if (!facesY) return undefined;
		const [from, to] = [right ? a.right : a.left, right ? b.left : b.right];
		const x = from + (right ? jog.x : -jog.x);
		const known = -sharedX >= jog.x + spacing.lineToNode.x - EPSILON;
		return { path: [{ x: from, y: ay }, { x, y: ay }, { x, y: by }, { x: to, y: by }], known };
	};
	// One bend, with room for both lines.
	const clear = {
		x: Math.min(spacing.avenueSize.x / 3, spacing.lineToNode.x) - EPSILON,
		y: Math.min(spacing.avenueSize.y / 3, spacing.lineToNode.y) - EPSILON,
	};
	const upright: Turn[] = [];
	const level: Turn[] = [];
	for (const v of ['up', 'down'] as const) {
		for (const h of ['left', 'right'] as const) {
			const signY = v === 'up' ? 1 : -1;
			const signX = h === 'right' ? 1 : -1;
			const add = (turns: Turn[], path: readonly [Point, Point, Point]): void => {
				const [from, , to] = path;
				if ((to.x - from.x) * signX < clear.x || (to.y - from.y) * signY < clear.y) return;
				turns.push({ path, length: lengthOf(path) });
			};
			const x = fromX ?? freeMiddle(a, b, v, OPPOSITE[h]);
			const y = toY ?? freeMiddle(b, a, OPPOSITE[h], v);
			add(upright, [{ x, y: v === 'up' ? a.top : a.bottom }, { x, y }, { x: h === 'right' ? b.left : b.right, y }]);
			const beside = fromY ?? freeMiddle(a, b, h, OPPOSITE[v]);
			const over = toX ?? freeMiddle(b, a, OPPOSITE[v], h);
			add(level, [
				{ x: h === 'right' ? a.right : a.left, y: beside },
				{ x: over, y: beside },
				{ x: over, y: v === 'up' ? b.bottom : b.top },
			]);
		}
	}
	// Where one of two shapes that overlap reaches past both ends of the other, the part to the right or at the top
	// is taken, however small it is.
	const isOver = sharedX > -EPSILON && sharedY > -EPSILON;
	const best = (turns: Turn[]): Turn | undefined => turns.sort((p, q) => (isOver ? endOf(q) - endOf(p) : p.length - q.length))[0];
	const [first, second] = [best(upright), best(level)];
	if (!first && !second) return anyPinned ? detour() : undefined;
	const [apartX, apartY] = [facing - sharedX, facing - sharedY];
	const limitX = spacing.avenueSize.x + spacing.blockSize.x;
	const limitY = spacing.avenueSize.y + spacing.blockSize.y;
	const faces = apartX <= 0 || apartY <= 0;
	const prefersUpright = faces ? dx < 0 && dy > 0 : apartX < limitX - EPSILON || apartY >= limitY - EPSILON;
	const chosen = prefersUpright ? (first ?? second!) : (second ?? first!);
	// Rounding decides at the very limit.
	const edge = !faces && !!first && !!second && (Math.abs(apartX - limitX) < 1e-6 || Math.abs(apartY - limitY) < 1e-6);
	return { path: chosen.path, known: !edge };
}
