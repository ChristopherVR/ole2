/** Lengths, points and directions along the path of a geometry section.
 *
 * Visio adds up the length of a curve in small steps, so its results differ from these after about
 * eight digits. */
import type { VsdGeometryRow } from './vsd-reader.js';

interface Point {
	readonly x: number;
	readonly y: number;
}

/** A smooth stretch of a curve over a parameter from 0 to 1. */
interface Piece {
	at(t: number): Point;
	/** Derivative by the parameter. */
	speed(t: number): Point;
	readonly straight?: true;
}

interface Measured extends Piece {
	readonly length: number;
}

interface Segment {
	readonly pieces: readonly Measured[];
	readonly length: number;
	/** Last line of a polyline. Visio leaves it out of the length, and has only its end. */
	readonly last?: Measured;
}

/** Places and weights of Gauss-Legendre integration with eight points, for one half. */
const GAUSS = [
	[0.1834346424956498, 0.362683783378362],
	[0.525532409916329, 0.3137066458778873],
	[0.7966664774136267, 0.2223810344533745],
	[0.9602898564975363, 0.1012285362903763],
] as const;
const MAX_DEPTH = 24;
const MAX_CONTROLS = 10_000;
const SAMPLES = 48;
const EPSILON = 1e-12;

const minus = (a: Point, b: Point): Point => ({ x: a.x - b.x, y: a.y - b.y });
const size = ({ x, y }: Point): number => Math.hypot(x, y);

function line(from: Point, to: Point): Piece {
	const way = minus(to, from);
	return {
		at: (t) => ({ x: from.x + way.x * t, y: from.y + way.y * t }),
		speed: () => way,
		straight: true,
	};
}

/** Part of an ellipse: `centre + cos(angle) * u + sin(angle) * v`, from `start` on. */
export interface VsdArc {
	readonly centre: Point;
	readonly u: Point;
	readonly v: Point;
	readonly start: number;
	readonly sweep: number;
}

function ellipse({ centre, u, v, start, sweep }: VsdArc): Piece {
	return {
		at: (t) => {
			const [cos, sin] = [Math.cos(start + sweep * t), Math.sin(start + sweep * t)];
			return { x: centre.x + cos * u.x + sin * v.x, y: centre.y + cos * u.y + sin * v.y };
		},
		speed: (t) => {
			const [cos, sin] = [Math.cos(start + sweep * t), Math.sin(start + sweep * t)];
			return { x: sweep * (cos * v.x - sin * u.x), y: sweep * (cos * v.y - sin * u.y) };
		},
	};
}

const turn = (value: number): number => {
	const full = 2 * Math.PI;
	return ((value % full) + full) % full;
};

/** Part of an ellipse through three points whose long axis has a direction and a share; undefined
 * where they are on one line. */
export function vsdArcThrough(from: Point, by: Point, to: Point, angle: number, ratio: number): VsdArc | undefined {
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	// Turned and squeezed, the ellipse is a circle.
	const flat = ({ x, y }: Point): Point => ({ x: x * cos + y * sin, y: (y * cos - x * sin) * ratio });
	const [a, b, c] = [flat(from), flat(by), flat(to)];
	const double = 2 * (a.x * (b.y - c.y) + b.x * (c.y - a.y) + c.x * (a.y - b.y));
	if (!(Math.abs(double) > EPSILON) || !ratio) return undefined;
	const [sa, sb, sc] = [a, b, c].map(({ x, y }) => x * x + y * y) as [number, number, number];
	const centre = {
		x: (sa * (b.y - c.y) + sb * (c.y - a.y) + sc * (a.y - b.y)) / double,
		y: (sa * (c.x - b.x) + sb * (a.x - c.x) + sc * (b.x - a.x)) / double,
	};
	const radius = size(minus(a, centre));
	const back = (x: number, y: number): Point => ({ x: x * cos - (y / ratio) * sin, y: x * sin + (y / ratio) * cos });
	const place = (point: Point): number => Math.atan2(point.y - centre.y, point.x - centre.x);
	const start = place(a);
	const [half, end] = [turn(place(b) - start), turn(place(c) - start)];
	const sweep = half <= end ? end : end - 2 * Math.PI;
	return { centre: back(centre.x, centre.y), u: back(radius, 0), v: back(0, radius), start, sweep };
}

/** Part of a circle whose middle is `bow` away from the line between its ends. */
export function vsdBowArc(from: Point, to: Point, bow: number): VsdArc | undefined {
	const chord = minus(to, from);
	const length = size(chord);
	if (!length || Math.abs(bow) < EPSILON) return undefined;
	// A positive bow lies to the right of the way from the first point to the second.
	const by = {
		x: (from.x + to.x) / 2 + (chord.y / length) * bow,
		y: (from.y + to.y) / 2 - (chord.x / length) * bow,
	};
	return vsdArcThrough(from, by, to, 0, 1);
}

const arcOrLine = (arc: VsdArc | undefined, from: Point, to: Point): Piece => (arc ? ellipse(arc) : line(from, to));

interface Control extends Point {
	readonly weight: number;
}

/** Stretches of a rational B-spline between its knots; undefined where it does not start and end at
 * its first and last point. */
function spline(points: readonly Control[], given: readonly number[], degree: number): Piece[] | undefined {
	const knots = [...given];
	while (knots.length < points.length + degree + 1) knots.push(knots.at(-1)!);
	const last = points.length;
	if (degree < 1 || degree > 25 || last <= degree || last > MAX_CONTROLS || knots.length !== last + degree + 1) return undefined;
	if (knots.some((knot, i) => i > 0 && knot < knots[i - 1]!)) return undefined;
	if (knots[0] !== knots[degree] || points.some(({ weight }) => !(weight > 0))) return undefined;
	type Four = [number, number, number];
	const evaluate = (span: number, u: number): { value: Four; slope: Four } => {
		const work = Array.from({ length: degree + 1 }, (_, i): Four => {
			const { x, y, weight } = points[span - degree + i]!;
			return [x * weight, y * weight, weight];
		});
		let slope: Four = [0, 0, 0];
		for (let r = 1; r <= degree; r++) {
			if (r === degree) {
				const width = knots[span + 1]! - knots[span]!;
				slope = [0, 1, 2].map((k) => (degree * (work[degree]![k]! - work[degree - 1]![k]!)) / width) as Four;
			}
			for (let i = degree; i >= r; i--) {
				const low = knots[span - degree + i]!;
				const high = knots[span + 1 + i - r]!;
				const share = high === low ? 0 : (u - low) / (high - low);
				work[i] = [0, 1, 2].map((k) => (1 - share) * work[i - 1]![k]! + share * work[i]![k]!) as Four;
			}
		}
		return { value: work[degree]!, slope };
	};
	const pieces: Piece[] = [];
	for (let span = degree; span < last; span++) {
		const [low, high] = [knots[span]!, knots[span + 1]!];
		if (!(high > low)) continue;
		const at = (t: number) => evaluate(span, low + (high - low) * t);
		pieces.push({
			at: (t) => {
				const [x, y, weight] = at(t).value;
				return { x: x / weight, y: y / weight };
			},
			speed: (t) => {
				const { value: [x, y, weight], slope } = at(t);
				const scale = (high - low) / (weight * weight);
				return { x: (slope[0] * weight - x * slope[2]) * scale, y: (slope[1] * weight - y * slope[2]) * scale };
			},
		});
	}
	return pieces;
}

function gauss(piece: Piece, from: number, to: number): number {
	const [middle, half] = [(from + to) / 2, (to - from) / 2];
	let sum = 0;
	for (const [place, weight] of GAUSS) {
		sum += weight * (size(piece.speed(middle - half * place)) + size(piece.speed(middle + half * place)));
	}
	return sum * half;
}

function lengthBetween(piece: Piece, from: number, to: number, depth = 0): number {
	if (piece.straight) return size(piece.speed(0)) * (to - from);
	const whole = gauss(piece, from, to);
	const middle = (from + to) / 2;
	const halves = gauss(piece, from, middle) + gauss(piece, middle, to);
	if (depth >= MAX_DEPTH || Math.abs(halves - whole) <= 1e-13 * Math.max(1, halves)) return halves;
	return lengthBetween(piece, from, middle, depth + 1) + lengthBetween(piece, middle, to, depth + 1);
}

/** Parameter at a distance from the start of a piece. */
function parameterAt(piece: Measured, distance: number): number {
	if (!piece.length) return 0;
	if (piece.straight) return distance / piece.length;
	let [low, high] = [0, 1];
	let t = distance / piece.length;
	for (let i = 0; i < 60; i++) {
		const off = lengthBetween(piece, 0, t) - distance;
		if (Math.abs(off) < 1e-13 * piece.length) break;
		if (off > 0) high = t;
		else low = t;
		const step = off / size(piece.speed(t));
		const next = t - step;
		t = next > low && next < high ? next : (low + high) / 2;
	}
	return t;
}

/** A place on the path: the piece, its parameter and the distance to it from the start. */
interface Place {
	readonly piece: Measured;
	readonly t: number;
}

export interface VsdPathSize {
	readonly width: number;
	readonly height: number;
	/** Whether the outline is filled, so that Visio closes it. */
	readonly filled?: boolean;
}

/** Place on the last line of a polyline, or just before it, for the end of its share of the length.
 *
 * The length of a polyline is that of all its lines but the last. Visio reaches the last line only for the last
 * part of that length, with the numbers of steps below, which were measured. */
function beyondCorner({ pieces, last, length }: Segment, share: number): Place | undefined {
	const end = size(last!.speed(0));
	const lines = pieces.length + 1;
	if (!end || share < 1 - end / (lines * end + 24 * length)) return undefined;
	const t = 1 - (1 - share) * (lines + (25 * length) / end);
	return t < 0 ? { piece: pieces.at(-1)!, t: 1 + t } : { piece: last!, t };
}

/** Whether Visio may name a wrong place for a length along a polyline. It looks for the place by going on from
 * a guess with the speed of the line it is on. When that leaps over the line that is looked for, it often stops
 * there. */
function losesWay(lines: readonly Measured[], target: number): boolean {
	let start = 0;
	const starts = lines.map(({ length }) => (start += length) - length);
	let right = lines.length - 1;
	while (right > 0 && target < starts[right]!) right--;
	for (let at = 0; at < right;) {
		const { length } = lines[at]!;
		const next = length ? at + (target - starts[at]!) / length : Infinity;
		if (next >= right + 1) return true;
		at = Math.max(at + 1, Math.floor(next));
	}
	return false;
}

/** The path of one geometry section. */
export class VsdPath {
	readonly #segments: readonly Segment[];
	readonly length: number;

	private constructor(
		segments: readonly Segment[],
		/** A line without ends, along which nothing can be measured. */
		readonly endless = false,
	) {
		this.#segments = segments;
		this.length = segments.reduce((sum, item) => sum + item.length, 0);
	}

	/** Undefined for rows whose path is not known to this library. */
	static from(rows: readonly VsdGeometryRow[], { width, height, filled }: VsdPathSize): VsdPath | undefined {
		const segments: Segment[] = [];
		let last: Point | undefined;
		let first: Point | undefined;
		const add = (pieces: readonly Piece[], jump = false, end?: Piece): void => {
			const measured = pieces.map((piece): Measured => ({
				at: piece.at,
				speed: piece.speed,
				...(piece.straight ? { straight: true as const } : {}),
				length: jump ? 0 : lengthBetween(piece, 0, 1),
			}));
			const length = measured.reduce((sum, item) => sum + item.length, 0);
			segments.push({ pieces: measured, length, ...(end ? { last: { at: end.at, speed: end.speed, straight: true, length: 0 } } : {}) });
		};
		for (let i = 0; i < rows.length; i++) {
			const row = rows[i]!;
			if (row.kind === 'ellipse') {
				const centre = { x: row.centerX, y: row.centerY };
				const u = minus({ x: row.leftX, y: row.leftY }, centre);
				const v = minus({ x: row.topX, y: row.topY }, centre);
				const quarter = Math.PI / 2;
				add([0, 1, 2, 3].map((part) => ellipse({ centre, u, v, start: part * quarter, sweep: quarter })));
				continue;
			}
			if (row.kind === 'infiniteLine') return rows.length === 1 ? new VsdPath([{ pieces: [], length: 0 }], true) : undefined;
			const to: Point = { x: row.x, y: row.y };
			if (row.kind === 'moveTo') {
				// A later start counts as a segment of its own without a length.
				if (last) add([line(last, to)], true);
				last = to;
				first ??= to;
				continue;
			}
			if (!last) return undefined;
			switch (row.kind) {
				case 'lineTo':
					add([line(last, to)]);
					break;
				case 'arcTo':
					add([arcOrLine(vsdBowArc(last, to, row.bow), last, to)]);
					break;
				case 'ellipticalArcTo':
					add([
						arcOrLine(
							vsdArcThrough(last, { x: row.controlX, y: row.controlY }, to, row.axisAngle, row.axisRatio),
							last,
							to,
						),
					]);
					break;
				case 'polylineTo': {
					const corners = row.points.map(({ x, y }) => ({
						x: row.relativeX ? x * width : x,
						y: row.relativeY ? y * height : y,
					}));
					const all = [last, ...corners, to];
					const lines = all.slice(1).map((corner, at) => line(all[at]!, corner));
					add(lines.slice(0, -1), false, lines.at(-1));
					break;
				}
				case 'nurbsTo': {
					const inner = row.points.map(({ x, y, weight }) => ({
						x: row.relativeX ? x * width : x,
						y: row.relativeY ? y * height : y,
						weight,
					}));
					const pieces = spline(
						[{ ...last, weight: row.firstWeight }, ...inner, { ...to, weight: row.weight }],
						[row.firstKnot, ...row.points.map(({ knot }) => knot), row.knot, row.lastKnot],
						row.degree,
					);
					if (!pieces) return undefined;
					add(pieces);
					break;
				}
				case 'splineStart': {
					const points: Control[] = [{ ...last, weight: 1 }, { ...to, weight: 1 }];
					const knots = [row.firstKnot, row.secondKnot];
					let end = to;
					for (let next = rows[i + 1]; next?.kind === 'splineKnot'; next = rows[++i + 1]) {
						end = { x: next.x, y: next.y };
						points.push({ ...end, weight: 1 });
						knots.push(next.knot);
					}
					const pieces = spline(points, [...knots, row.lastKnot], row.degree);
					if (!pieces) return undefined;
					add(pieces);
					last = end;
					continue;
				}
				default:
					return undefined;
			}
			last = to;
		}
		// The way back that closes a filled outline is a segment without a length.
		if (filled && first && last && size(minus(first, last)) > EPSILON) add([line(last, first)], true);
		return segments.length ? new VsdPath(segments) : undefined;
	}

	get count(): number {
		return this.#segments.length;
	}

	/** Smallest and largest values of `x * a + y * b` along the path. */
	range(a: number, b: number): readonly [number, number] {
		let [low, high] = [Infinity, -Infinity];
		for (const piece of this.#segments.flatMap(({ pieces, last }) => (last ? [...pieces, last] : pieces))) {
			const add = (t: number): void => {
				const { x, y } = piece.at(t);
				low = Math.min(low, x * a + y * b);
				high = Math.max(high, x * a + y * b);
			};
			const slope = (t: number): number => {
				const { x, y } = piece.speed(t);
				return x * a + y * b;
			};
			add(0);
			add(1);
			if (piece.straight) continue;
			// A curve is farthest out where it turns back.
			for (let i = 0; i < SAMPLES; i++) {
				let [from, to] = [i / SAMPLES, (i + 1) / SAMPLES];
				const first = slope(from);
				if (first * slope(to) > 0) continue;
				for (let step = 0; step < MAX_DEPTH * 2; step++) {
					const middle = (from + to) / 2;
					if (first * slope(middle) > 0) from = middle;
					else to = middle;
				}
				add((from + to) / 2);
			}
		}
		return [low, high];
	}

	/** Length of a segment, counted from 1; undefined for one that is not there. */
	segmentLength(number: number): number | undefined {
		return this.#segments[number - 1]?.length;
	}

	/** Segment that a share of the length ends in, counted from 1. */
	segmentAt(share: number): number {
		if (share <= 0) return 1;
		return share >= 1 ? this.count : this.#find(share * this.length).segment + 1;
	}

	#find(distance: number): { segment: number; rest: number } {
		const slack = EPSILON * Math.max(1, this.length);
		let rest = distance;
		for (let i = 0; i < this.#segments.length; i++) {
			const { length } = this.#segments[i]!;
			if ((length && rest <= length + slack) || i === this.#segments.length - 1) return { segment: i, rest };
			rest -= length;
		}
		return { segment: 0, rest: 0 };
	}

	#place(share: number, number?: number): Place | undefined {
		const among = number ? this.#segments.slice(number - 1, number) : this.#segments;
		const length = number ? among[0]!.length : this.length;
		const end = among.at(-1)!;
		if (share >= 1) return { piece: end.last ?? end.pieces.at(-1)!, t: 1 };
		let rest = Math.max(0, share) * length;
		const slack = EPSILON * Math.max(1, length);
		const start = among[0]!;
		if (!rest) return { piece: start.pieces[0] ?? start.last!, t: 0 };
		for (const segment of among) {
			if (!segment.length) continue;
			if (segment.last && rest <= segment.length + slack) {
				const beyond = beyondCorner(segment, rest / segment.length);
				if (beyond) return beyond;
				if (losesWay(segment.pieces, rest)) return undefined;
			}
			for (const piece of segment.pieces) {
				if (!piece.length) continue;
				if (rest <= piece.length + slack) return { piece, t: Math.min(1, parameterAt(piece, Math.min(rest, piece.length))) };
				rest -= piece.length;
			}
		}
		const pieces = among.flatMap((segment) => segment.pieces);
		return { piece: pieces.at(-1)!, t: 1 };
	}

	/** Point at a share of the length of the path or of one segment, `offset` to the left of it. Beyond
	 * the ends the path goes on straight, by an inch for each whole. */
	point(share: number, offset = 0, number?: number): Point | undefined {
		const place = this.#place(share, number);
		if (!place) return undefined;
		const { piece, t } = place;
		const at = piece.at(t);
		const speed = piece.speed(t);
		const length = size(speed);
		if (!length) return at;
		const beyond = share < 0 ? share : share > 1 ? share - 1 : 0;
		const [x, y] = [speed.x / length, speed.y / length];
		return { x: at.x + x * beyond - y * offset, y: at.y + y * beyond + x * offset };
	}

	/** Direction at a share of the length. */
	angle(share: number, number?: number): number | undefined {
		const place = this.#place(share, number);
		if (!place) return undefined;
		const speed = place.piece.speed(place.t);
		return Math.atan2(speed.y, speed.x);
	}

	/** Share of the length at which the path is nearest to a point; `null` along a polyline, where Visio has
	 * none except at the start of the path. Undefined where rounding decides between two places. */
	nearest(point: Point): number | null | undefined {
		let best = Infinity;
		let share: number | null = 0;
		let unsure = false;
		let passed = 0;
		const distance = (piece: Piece, t: number): number => size(minus(piece.at(t), point));
		const pieces = this.#segments.flatMap(({ pieces, last }) =>
			last ? [...pieces, last].map((piece) => ({ piece, known: false })) : pieces.map((piece) => ({ piece, known: true })));
		for (const { piece, known } of pieces) {
			let t = 0;
			if (known && !piece.length) t = 1;
			else if (piece.straight) {
				const [from, way] = [piece.at(0), piece.speed(0)];
				const square = way.x ** 2 + way.y ** 2;
				const along = square ? ((point.x - from.x) * way.x + (point.y - from.y) * way.y) / square : 0;
				t = Math.max(0, Math.min(1, along));
			} else {
				for (let i = 1; i <= SAMPLES; i++) if (distance(piece, i / SAMPLES) < distance(piece, t)) t = i / SAMPLES;
				let [low, high] = [Math.max(0, t - 1 / SAMPLES), Math.min(1, t + 1 / SAMPLES)];
				// Where the way to the point is at right angles to the path.
				const slope = (at: number): number => {
					const [away, speed] = [minus(piece.at(at), point), piece.speed(at)];
					return away.x * speed.x + away.y * speed.y;
				};
				if (slope(low) < 0 && slope(high) > 0) {
					for (let i = 0; i < 60; i++) {
						t = (low + high) / 2;
						if (slope(t) > 0) high = t;
						else low = t;
					}
				} else if (slope(low) >= 0 && low === 0) t = 0;
				else if (slope(high) <= 0 && high === 1) t = 1;
			}
			const away = distance(piece, t);
			const found: number | null = known ? passed + (piece.length && lengthBetween(piece, 0, t)) : passed || t ? null : 0;
			if (away < best - EPSILON) [best, share, unsure] = [away, found, false];
			else if (away < best + EPSILON && Math.abs((found ?? -1) - (share ?? -1)) > EPSILON) {
				// Of two lines the first one counts, also where a closed path ends at its start.
				const start = !!pieces[0]!.piece.straight && piece.straight;
				unsure ||= found === null || share === null || (share ? away !== best : !start);
			}
			passed += piece.length;
		}
		// A path without a length has one place only.
		if (!this.length) return 0;
		if (unsure) return undefined;
		return share && share / this.length;
	}
}
