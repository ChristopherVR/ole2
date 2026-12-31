/**
 * Outlines of the preset shapes of DrawingML (ECMA-376 part 1, 20.1.9.18) as
 * lines, for the shapes that occur most in drawings and SmartArt graphics.
 *
 * @module ppt/render/outlines
 */

export type Point = readonly [x: number, y: number];
export interface Outline {
	readonly points: readonly Point[];
	readonly closed: boolean;
	/** Left out for the lines inside a shape, which have no area. */
	readonly filled?: boolean;
	/** Left out for areas without a border. */
	readonly stroked?: boolean;
	/** Part of the fill's brightness, for the faces of solid bodies. */
	readonly shade?: number;
}

/** Steps along a curve. One more close to each end gives its corners the direction of the curve there. */
const places = (steps: number, near = 0.002): number[] => [near, ...Array.from({ length: steps - 1 }, (_, i) => i + 1), steps - near, steps];
/** PowerPoint draws an arc with short lines; the last one, in radians, is where dashes of a closed outline start. */
const LAST_LINE = 0.1036;

/** Builds paths the way the standard describes them. Angles count clockwise in 60000ths of a degree. */
export class Pen {
	readonly #list: { points: Point[]; closed: boolean }[] = [];
	#now: Point[] = [];
	to(x: number, y: number): this {
		this.#now.push([x, y]);
		return this;
	}
	/** Arc of an ellipse that starts at the current point. */
	arc(rx: number, ry: number, start: number, sweep: number): this {
		const [x, y] = this.#now[this.#now.length - 1]!;
		// The angle is that of the ray from the centre, not the parameter of the ellipse.
		const at = (angle: number): number => {
			const turn = (angle / 10800000) * Math.PI;
			const [sin, cos] = [Math.sin(turn), Math.cos(turn)];
			const off = Math.atan2(rx * sin, ry * cos) - Math.atan2(sin, cos);
			return turn + off - Math.round(off / (2 * Math.PI)) * 2 * Math.PI;
		};
		const from = at(start);
		const by = at(start + sweep) - from;
		const [cx, cy] = [x - rx * Math.cos(from), y - ry * Math.sin(from)];
		const steps = Math.max(2, Math.min(96, Math.ceil(Math.abs(by) / (Math.PI / 24))));
		const last = steps - (LAST_LINE * steps) / Math.abs(by);
		const stops = [...places(steps, 0.00002), ...(last > 0 ? [last] : [])].sort((a, b) => a - b);
		for (const i of stops) this.#now.push([cx + rx * Math.cos(from + (by * i) / steps), cy + ry * Math.sin(from + (by * i) / steps)]);
		return this;
	}
	curve(x1: number, y1: number, x2: number, y2: number, x: number, y: number): this {
		const [x0, y0] = this.#now[this.#now.length - 1]!;
		for (const i of places(20)) {
			const t = i / 20;
			const u = 1 - t;
			this.#now.push([u ** 3 * x0 + 3 * u * u * t * x1 + 3 * u * t * t * x2 + t ** 3 * x, u ** 3 * y0 + 3 * u * u * t * y1 + 3 * u * t * t * y2 + t ** 3 * y]);
		}
		return this;
	}
	end(closed = true): this {
		if (this.#now.length > 1) this.#list.push({ points: this.#now, closed });
		this.#now = [];
		return this;
	}
	get last(): [number, number] {
		const [x, y] = this.#now[this.#now.length - 1]!;
		return [x, y];
	}
	/** The parts; the last one is closed. */
	get closed(): Outline[] {
		return this.end().all;
	}
	get all(): Outline[] {
		this.end(false);
		return this.#list.map((item) => ({ ...item, filled: item.closed, stroked: true }));
	}
}

/** `a` gives an adjustment by name, or its default. */
type Shape = (w: number, h: number, a: (name: string, standard: number) => number) => Outline[];
const Q = 5400000;
const clamp = (low: number, value: number, high: number): number => Math.max(low, Math.min(high, value));
const polygon = (...points: Point[]): Outline[] => [{ points, closed: true, filled: true, stroked: true }];
/** Rectangle whose four corners, clockwise from the top left, are cut or rounded by a radius. */
function corners(w: number, h: number, sizes: readonly number[], cut: readonly boolean[] = [false, false, false, false]): Outline[] {
	const pen = new Pen();
	const [a, b, c, d] = sizes as [number, number, number, number];
	const turn = (index: number, radius: number, x: number, y: number): void => {
		if (!radius) return;
		if (cut[index]) pen.to(x, y);
		else pen.arc(radius, radius, (index + 2) * Q, Q);
	};
	pen.to(0, a);
	turn(0, a, a, 0);
	pen.to(w - b, 0);
	turn(1, b, w, b);
	pen.to(w, h - c);
	turn(2, c, w - c, h);
	pen.to(d, h);
	turn(3, d, 0, h - d);
	return pen.closed;
}
/** Star or regular polygon with corners on ellipses, one of them at the top. The path starts with the one at the left, where dashes depend on it. */
function spokes(w: number, h: number, count: number, inner?: number, start = -Math.PI / 2, rx = w / 2, ry = h / 2, cy = h / 2): Outline[] {
	const total = inner === undefined ? count : count * 2;
	const first = (count % 4 ? count - 1 : (count * 3) / 4) * (total / count);
	return polygon(
		...Array.from({ length: total }, (_, k): Point => {
			const i = k + first;
			const angle = start + (i / total) * 2 * Math.PI;
			const by = inner !== undefined && i % 2 ? inner : 1;
			return [w / 2 + Math.cos(angle) * rx * by, cy + Math.sin(angle) * ry * by];
		}),
	);
}
const star = (count: number, standard: number): Shape => (w, h, a) => spokes(w, h, count, clamp(0, a('adj', standard), 50000) / 50000);
const turned = (shape: Shape, way: 'mirror' | 'down' | 'up'): Shape => (w, h, a) =>
	(way === 'mirror' ? shape(w, h, a) : shape(h, w, a)).map((item) => ({ ...item, points: item.points.map(([x, y]): Point => (way === 'mirror' ? [w - x, y] : way === 'down' ? [w - y, x] : [y, h - x])) }));
const flipped = (shape: Shape): Shape => (w, h, a) => shape(w, h, a).map((item) => ({ ...item, points: item.points.map(([x, y]): Point => [x, h - y]) }));

const ellipse: Shape = (w, h) => new Pen().to(0, h / 2).arc(w / 2, h / 2, 2 * Q, 4 * Q).closed;
const rightArrow: Shape = (w, h, a) => {
	const s = Math.min(w, h);
	const dx = (s * clamp(0, a('adj2', 50000), (100000 * w) / s)) / 100000;
	const dy = (h * clamp(0, a('adj1', 50000), 100000)) / 200000;
	return polygon([0, h / 2 - dy], [w - dx, h / 2 - dy], [w - dx, 0], [w, h / 2], [w - dx, h], [w - dx, h / 2 + dy], [0, h / 2 + dy]);
};
const leftRightArrow: Shape = (w, h, a) => {
	const s = Math.min(w, h);
	const dx = (s * clamp(0, a('adj2', 50000), (50000 * w) / s)) / 100000;
	const dy = (h * clamp(0, a('adj1', 50000), 100000)) / 200000;
	return polygon([0, h / 2], [dx, 0], [dx, h / 2 - dy], [w - dx, h / 2 - dy], [w - dx, 0], [w, h / 2], [w - dx, h], [w - dx, h / 2 + dy], [dx, h / 2 + dy], [dx, h]);
};
const round = (names: readonly (string | undefined)[], standards: readonly number[], cut?: readonly boolean[]): Shape => (w, h, a) => {
	const s = Math.min(w, h);
	return corners(w, h, names.map((name, i) => (name ? (s * clamp(0, a(name, standards[i]!), 50000)) / 100000 : 0)), cut);
};
const upCallout: Shape = (w, h, a) => {
	// Arrow at the bottom, box at the top.
	const s = Math.min(w, h);
	const a2 = clamp(0, a('adj2', 25000), (50000 * w) / s);
	const a1 = clamp(0, a('adj1', 25000), a2 * 2);
	const a3 = clamp(0, a('adj3', 25000), (100000 * h) / s);
	const q2 = (a3 * s) / h;
	const a4 = clamp(0, a('adj4', 64977), 100000 - q2);
	const [wide, thin, head, box] = [(s * a2) / 100000, (s * a1) / 200000, (s * a3) / 100000, (h * a4) / 100000];
	const m = w / 2;
	return polygon([0, 0], [w, 0], [w, box], [m + thin, box], [m + thin, h - head], [m + wide, h - head], [m, h], [m - wide, h - head], [m - thin, h - head], [m - thin, box], [0, box]);
};
/** Curved arrow around a circle. `way` is 1 for clockwise. */
const circularArrow = (way: 1 | -1): Shape => (w, h, a) => {
	const s = Math.min(w, h);
	const a5 = clamp(0, a('adj5', 12500), 25000);
	const a1 = clamp(0, a('adj1', 12500), a5 * 2);
	const tip = clamp(1, way > 0 ? a('adj3', 20457681) : a('adj3', 1142319), 21599999);
	const start = clamp(0, a('adj4', 10800000), 21599999);
	const [thick, head] = [(s * a1) / 100000, (s * a5) / 100000];
	const [rw, rh] = [w / 2 - head, h / 2 - head];
	if (rw <= 0 || rh <= 0) return [];
	const [ow, oh, iw, ih] = [rw + thick / 2, rh + thick / 2, rw - thick / 2, rh - thick / 2];
	const ray = (rx: number, ry: number, angle: number): Point => {
		const turn = (angle / 10800000) * Math.PI;
		const t = Math.atan2(rx * Math.sin(turn), ry * Math.cos(turn));
		return [w / 2 + rx * Math.cos(t), h / 2 + ry * Math.sin(t)];
	};
	const [bx, by] = ray(rw, rh, tip);
	// The point may not reach further than where the head would touch the inner circle.
	const small = Math.min(iw, ih);
	const [u, v] = [bx - w / 2, by - h / 2];
	const reach = u * u - small * small;
	const root = Math.sqrt(1 - (reach * (v * v - small * small)) / (u * u) / (v * v));
	const touch = Math.atan2((1 + root) / (reach / u / v), 1);
	const full = 2 * Math.PI;
	let most = (((((touch < 0 ? touch + full : touch) - (tip / 10800000) * Math.PI) % full) + full) % full);
	if (most > Math.PI) most -= full;
	const limit = clamp(0, Math.abs(a('adj2', 1142319)), Number.isNaN(most) ? 21600000 : (Math.abs(most) / Math.PI) * 10800000);
	const point = ray(rw, rh, tip + way * limit);
	const turn = ((tip + way * limit) / 10800000) * Math.PI;
	const [dx, dy] = [Math.cos(turn), Math.sin(turn)];
	const [outer, inner] = [[bx + dx * head, by + dy * head] as Point, [bx - dx * head, by - dy * head] as Point];
	/** Where the line through both points of the head meets an ellipse, on the side of `near`. */
	const meet = (rx: number, ry: number, [nx, ny]: Point): Point => {
		const [px, py] = [(bx - w / 2) / rx, (by - h / 2) / ry];
		const [ux, uy] = [dx / rx, dy / ry];
		const [A, B, C] = [ux * ux + uy * uy, 2 * (px * ux + py * uy), px * px + py * py - 1];
		const root = Math.sqrt(Math.max(0, B * B - 4 * A * C));
		const options = [(-B + root) / (2 * A), (-B - root) / (2 * A)].map((t): Point => [bx + dx * t, by + dy * t]);
		return options.sort((p, q) => Math.hypot(p[0] - nx, p[1] - ny) - Math.hypot(q[0] - nx, q[1] - ny))[0]!;
	};
	const [eo, ei] = [meet(ow, oh, outer), meet(iw, ih, inner)];
	const angleOf = ([x, y]: Point): number => (Math.atan2(y - h / 2, x - w / 2) / Math.PI) * 10800000;
	const sweep = (from: number, to: number): number => {
		const by_ = (((to - from) * way) % 21600000 + 21600000) % 21600000;
		return by_ * way;
	};
	const first = ray(ow, oh, start);
	const last = ray(iw, ih, start);
	const pen = new Pen().to(...first).arc(ow, oh, start, sweep(start, angleOf(eo)));
	pen.to(...outer).to(...point).to(...inner).to(...ei).arc(iw, ih, angleOf(ei), -sweep(start, angleOf(ei)));
	return pen.to(...last).closed;
};
const parallelogram: Shape = (w, h, a) => {
	const s = Math.min(w, h);
	const x = (s * clamp(0, a('adj', 25000), (100000 * w) / s)) / 100000;
	return polygon([0, h], [x, 0], [w, 0], [w - x, h]);
};
const chevron: Shape = (w, h, a) => {
	const s = Math.min(w, h);
	const x = (s * clamp(0, a('adj', 50000), (100000 * w) / s)) / 100000;
	return polygon([0, 0], [w - x, 0], [w, h / 2], [w - x, h], [0, h], [x, h / 2]);
};
const wedge = (box: (w: number, h: number) => Outline[], sides: boolean): Shape => (w, h, a) => {
	const [x, y] = [w / 2 + (w * a('adj1', -20833)) / 100000, h / 2 + (h * a('adj2', 62500)) / 100000];
	const [dx, dy] = [x - w / 2, y - h / 2];
	if (!sides) {
		// The point leaves an ellipse 11 degrees to each side of its direction.
		const angle = (Math.atan2(dy * w, dx * h) / Math.PI) * 180;
		const at = (degrees: number): Point => [w / 2 + (w / 2) * Math.cos((degrees * Math.PI) / 180), h / 2 + (h / 2) * Math.sin((degrees * Math.PI) / 180)];
		return polygon(...Array.from({ length: 81 }, (_, i): Point => at(angle + 11 + (338 * i) / 80)), [x, y]);
	}
	const flat = Math.abs(dy / h) < Math.abs(dx / w);
	const points = [...box(w, h)[0]!.points];
	const [first, second] = [flat ? (dy > 0 ? h * 7 / 12 : h / 6) : (dx > 0 ? w * 7 / 12 : w / 6), flat ? (dy > 0 ? h * 5 / 6 : h * 5 / 12) : (dx > 0 ? w * 5 / 6 : w * 5 / 12)];
	const [p, q]: [Point, Point] = flat ? (dx > 0 ? [[w, first], [w, second]] : [[0, second], [0, first]]) : dy > 0 ? [[second, h], [first, h]] : [[first, 0], [second, 0]];
	const on = (u: Point, v: Point): boolean => (flat ? Math.abs(u[0] - p[0]) < 1e-6 && Math.abs(v[0] - p[0]) < 1e-6 : Math.abs(u[1] - p[1]) < 1e-6 && Math.abs(v[1] - p[1]) < 1e-6);
	const at = points.findIndex((point, i) => on(point, points[(i + 1) % points.length]!));
	points.splice(at + 1, 0, p, [x, y], q);
	return polygon(...points);
};

const SHAPES: Readonly<Record<string, Shape>> = {
	rect: (w, h) => polygon([0, 0], [w, 0], [w, h], [0, h]),
	line: (w, h) => [{ points: [[0, 0], [w, h]], closed: false, stroked: true }],
	ellipse,
	roundRect: round(['adj', 'adj', 'adj', 'adj'], [16667, 16667, 16667, 16667]),
	round1Rect: round([undefined, 'adj', undefined, undefined], [0, 16667, 0, 0]),
	round2SameRect: round(['adj1', 'adj1', 'adj2', 'adj2'], [16667, 16667, 0, 0]),
	round2DiagRect: round(['adj1', 'adj2', 'adj1', 'adj2'], [16667, 0, 16667, 0]),
	snip1Rect: round([undefined, 'adj', undefined, undefined], [0, 16667, 0, 0], [true, true, true, true]),
	snip2SameRect: round(['adj1', 'adj1', 'adj2', 'adj2'], [16667, 16667, 0, 0], [true, true, true, true]),
	snip2DiagRect: round(['adj1', 'adj2', 'adj1', 'adj2'], [0, 16667, 0, 16667], [true, true, true, true]),
	snipRoundRect: round(['adj1', 'adj2', undefined, undefined], [16667, 16667, 0, 0], [false, true, false, false]),
	triangle: (w, h, a) => polygon([0, h], [(w * clamp(0, a('adj', 50000), 100000)) / 100000, 0], [w, h]),
	rtTriangle: (w, h) => polygon([0, h], [0, 0], [w, h]),
	diamond: (w, h) => polygon([0, h / 2], [w / 2, 0], [w, h / 2], [w / 2, h]),
	parallelogram,
	trapezoid: (w, h, a) => {
		const s = Math.min(w, h);
		const x = (s * clamp(0, a('adj', 25000), (50000 * w) / s)) / 100000;
		return polygon([0, h], [x, 0], [w - x, 0], [w, h]);
	},
	nonIsoscelesTrapezoid: (w, h, a) => {
		const s = Math.min(w, h);
		const x = (name: string): number => (s * clamp(0, a(name, 25000), (50000 * w) / s)) / 100000;
		return polygon([0, h], [x('adj1'), 0], [w - x('adj2'), 0], [w, h]);
	},
	pentagon: (w, h, a) => {
		const [rx, ry] = [((w / 2) * a('hf', 105146)) / 100000, ((h / 2) * a('vf', 110557)) / 100000];
		return spokes(w, h, 5, undefined, -Math.PI / 2, rx, ry, ((h / 2) * a('vf', 110557)) / 100000);
	},
	hexagon: (w, h, a) => {
		const s = Math.min(w, h);
		const x = (s * clamp(0, a('adj', 25000), (50000 * w) / s)) / 100000;
		const y = ((h / 2) * a('vf', 115470) * Math.sin(Math.PI / 3)) / 100000;
		return polygon([0, h / 2], [x, h / 2 - y], [w - x, h / 2 - y], [w, h / 2], [w - x, h / 2 + y], [x, h / 2 + y]);
	},
	octagon: round(['adj', 'adj', 'adj', 'adj'], [29289, 29289, 29289, 29289], [true, true, true, true]),
	plus: (w, h, a) => {
		const x = (Math.min(w, h) * clamp(0, a('adj', 25000), 50000)) / 100000;
		return polygon([0, x], [x, x], [x, 0], [w - x, 0], [w - x, x], [w, x], [w, h - x], [w - x, h - x], [w - x, h], [x, h], [x, h - x], [0, h - x]);
	},
	homePlate: (w, h, a) => {
		const s = Math.min(w, h);
		const x = w - (s * clamp(0, a('adj', 50000), (100000 * w) / s)) / 100000;
		return polygon([0, 0], [x, 0], [w, h / 2], [x, h], [0, h]);
	},
	chevron,
	star4: star(4, 12500),
	star5: (w, h, a) => {
		const vertical = a('vf', 110557) / 100000;
		return spokes(w, h, 5, clamp(0, a('adj', 19098), 50000) / 50000, -Math.PI / 2, ((w / 2) * a('hf', 105146)) / 100000, (h / 2) * vertical, (h / 2) * vertical);
	},
	star6: (w, h, a) => spokes(w, h, 6, clamp(0, a('adj', 28868), 50000) / 50000, -Math.PI / 2, ((w / 2) * a('hf', 115470)) / 100000),
	star8: star(8, 37500),
	star12: star(12, 37500),
	star16: star(16, 37500),
	star24: star(24, 37500),
	star32: star(32, 37500),
	rightArrow,
	leftArrow: turned(rightArrow, 'mirror'),
	downArrow: turned(rightArrow, 'down'),
	upArrow: turned(rightArrow, 'up'),
	leftRightArrow,
	upDownArrow: turned((w, h, a) => leftRightArrow(w, h, (name, standard) => a(name, standard)), 'down'),
	notchedRightArrow: (w, h, a) => {
		const s = Math.min(w, h);
		const dx = (s * clamp(0, a('adj2', 50000), (100000 * w) / s)) / 100000;
		const dy = (h * clamp(0, a('adj1', 50000), 100000)) / 200000;
		return polygon([0, h / 2 - dy], [w - dx, h / 2 - dy], [w - dx, 0], [w, h / 2], [w - dx, h], [w - dx, h / 2 + dy], [0, h / 2 + dy], [(dy * dx) / (h / 2), h / 2]);
	},
	downArrowCallout: upCallout,
	upArrowCallout: flipped(upCallout),
	rightArrowCallout: turned((w, h, a) => flipped(upCallout)(w, h, a), 'down'),
	leftArrowCallout: turned(upCallout, 'down'),
	circularArrow: circularArrow(1),
	leftCircularArrow: circularArrow(-1),
	pieWedge: (w, h) => new Pen().to(0, h).arc(w, h, 2 * Q, Q).to(w, h).closed,
	pie: (w, h, a) => {
		const [start, end] = [clamp(0, a('adj1', 0), 21599999), clamp(0, a('adj2', 16200000), 21599999)];
		const turn = (start / 10800000) * Math.PI;
		const t = Math.atan2((w / 2) * Math.sin(turn), (h / 2) * Math.cos(turn));
		return new Pen().to(w / 2 + (w / 2) * Math.cos(t), h / 2 + (h / 2) * Math.sin(t)).arc(w / 2, h / 2, start, end > start ? end - start : end - start + 21600000).to(w / 2, h / 2).closed;
	},
	donut: (w, h, a) => {
		const d = (Math.min(w, h) * clamp(0, a('adj', 25000), 50000)) / 100000;
		const hole = new Pen().to(d, h / 2).arc(w / 2 - d, h / 2 - d, 2 * Q, -4 * Q).closed;
		return [...ellipse(w, h, a), ...hole];
	},
	frame: (w, h, a) => {
		const d = (Math.min(w, h) * clamp(0, a('adj1', 12500), 50000)) / 100000;
		return [...polygon([0, 0], [w, 0], [w, h], [0, h]), ...polygon([d, d], [d, h - d], [w - d, h - d], [w - d, d])];
	},
	corner: (w, h, a) => {
		const s = Math.min(w, h);
		const y = h - (s * clamp(0, a('adj1', 50000), (100000 * h) / s)) / 100000;
		const x = (s * clamp(0, a('adj2', 50000), (100000 * w) / s)) / 100000;
		return polygon([0, 0], [x, 0], [x, y], [w, y], [w, h], [0, h]);
	},
	teardrop: (w, h, a) => {
		const r = (Math.SQRT2 * clamp(0, a('adj', 100000), 200000)) / 100000;
		const [x, y] = [w / 2 + (w / 2) * r * Math.SQRT1_2, h / 2 - (h / 2) * r * Math.SQRT1_2];
		const quad = (pen: Pen, x0: number, y0: number, cx: number, cy: number, x1: number, y1: number): Pen => pen.curve(x0 + ((cx - x0) * 2) / 3, y0 + ((cy - y0) * 2) / 3, x1 + ((cx - x1) * 2) / 3, y1 + ((cy - y1) * 2) / 3, x1, y1);
		const pen = new Pen().to(0, h / 2).arc(w / 2, h / 2, 2 * Q, Q);
		quad(pen, w / 2, 0, (w / 2 + x) / 2, 0, x, y);
		quad(pen, x, y, w, (h / 2 + y) / 2, w, h / 2);
		return pen.arc(w / 2, h / 2, 0, Q).arc(w / 2, h / 2, Q, Q).closed;
	},
	blockArc: (w, h, a) => {
		const [start, end] = [clamp(0, a('adj1', 10800000), 21599999), clamp(0, a('adj2', 0), 21599999)];
		const d = (Math.min(w, h) * clamp(0, a('adj3', 25000), 50000)) / 100000;
		const sweep = end > start ? end - start : end - start + 21600000;
		const ray = (rx: number, ry: number, angle: number): Point => {
			const turn = (angle / 10800000) * Math.PI;
			const t = Math.atan2(rx * Math.sin(turn), ry * Math.cos(turn));
			return [w / 2 + rx * Math.cos(t), h / 2 + ry * Math.sin(t)];
		};
		const [rx, ry] = [w / 2 - d, h / 2 - d];
		const pen = new Pen().to(...ray(w / 2, h / 2, start)).arc(w / 2, h / 2, start, sweep).to(...ray(rx, ry, end));
		return (rx > 0 && ry > 0 ? pen.arc(rx, ry, end, -sweep) : pen).closed;
	},
	can: (w, h, a) => {
		const s = Math.min(w, h);
		const y = (s * clamp(0, a('adj', 25000), (50000 * h) / s)) / 200000;
		const [body] = new Pen().to(0, y).arc(w / 2, y, 2 * Q, -2 * Q).to(w, h - y).arc(w / 2, y, 0, 2 * Q).closed;
		const [lid] = new Pen().to(0, y).arc(w / 2, y, 2 * Q, 4 * Q).closed;
		return [body!, { ...lid!, shade: 1.4 }];
	},
	wedgeRectCallout: wedge((w, h) => corners(w, h, [0, 0, 0, 0]), true),
	wedgeRoundRectCallout: (w, h, a) => wedge((x, y) => corners(x, y, Array.from({ length: 4 }, () => (Math.min(x, y) * a('adj3', 16667)) / 100000)), true)(w, h, a),
	wedgeEllipseCallout: wedge(() => [], false),
	flowChartDecision: (w, h) => polygon([0, h / 2], [w / 2, 0], [w, h / 2], [w / 2, h]),
	flowChartInputOutput: (w, h) => polygon([0, h], [w / 5, 0], [w, 0], [(w * 4) / 5, h]),
	flowChartTerminator: (w, h) => {
		const [rx, ry] = [(w * 3475) / 21600, h / 2];
		return new Pen().to(rx, 0).to(w - rx, 0).arc(rx, ry, 3 * Q, 2 * Q).to(rx, h).arc(rx, ry, Q, 2 * Q).closed;
	},
	flowChartPreparation: (w, h) => polygon([0, h / 2], [w / 5, 0], [(w * 4) / 5, 0], [w, h / 2], [(w * 4) / 5, h], [w / 5, h]),
	flowChartManualOperation: (w, h) => polygon([0, 0], [w, 0], [(w * 4) / 5, h], [w / 5, h]),
	flowChartMerge: (w, h) => polygon([0, 0], [w, 0], [w / 2, h]),
	flowChartOffpageConnector: (w, h) => polygon([0, 0], [w, 0], [w, (h * 4) / 5], [w / 2, h], [0, (h * 4) / 5]),
	flowChartDelay: (w, h) => new Pen().to(0, 0).to(w / 2, 0).arc(w / 2, h / 2, 3 * Q, 2 * Q).to(0, h).closed,
};
const SAME: Readonly<Record<string, string>> = {
	flowChartProcess: 'rect', flowChartConnector: 'ellipse', flowChartExtract: 'triangle', straightConnector1: 'line', textBox: 'rect', actionButtonBlank: 'rect',
};
/** Outline of a preset in the units of `width` and `height`; undefined for a preset that is not known here. */
export function presetOutline(name: string, adjustments: ReadonlyMap<string, number>, width: number, height: number): Outline[] | undefined {
	const shape = Object.hasOwn(SHAPES, name) ? SHAPES[name] : Object.hasOwn(SAME, name) ? SHAPES[SAME[name]!] : undefined;
	if (!shape) return undefined;
	if (shape === SHAPES.line) return shape(width, height, () => 0);
	return width > 0 && height > 0 ? shape(width, height, (key, standard) => adjustments.get(key) ?? standard) : [];
}
export const outlinedPresets: readonly string[] = Object.freeze([...Object.keys(SHAPES), ...Object.keys(SAME)]);
