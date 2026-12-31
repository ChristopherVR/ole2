/**
 * A small rasteriser: areas and strokes with smooth edges on a canvas of
 * premultiplied colours, and the blurring that soft effects need.
 *
 * @module ppt/render/raster
 */

import type { Color } from './theme.js';
import type { Point } from './outlines.js';

/** Rows sampled per pixel; along a row the coverage is exact. */
const ROWS = 5;

/** Coverage of a set of closed outlines, from 0 to 1 for each pixel. Outlines of the other direction cut holes. */
export function coverage(outlines: readonly (readonly Point[])[], width: number, height: number, evenOdd = false): Float32Array {
	const mask = new Float32Array(width * height);
	const edges: Array<{ top: number; bottom: number; x: number; slope: number; way: number }> = [];
	for (const points of outlines)
		points.forEach(([x0, y0], i) => {
			const [x1, y1] = points[(i + 1) % points.length]!;
			if (y0 === y1 || ![x0, y0, x1, y1].every(Number.isFinite)) return;
			const down = y1 > y0;
			const slope = (x1 - x0) / (y1 - y0);
			edges.push({ top: down ? y0 : y1, bottom: down ? y1 : y0, x: (down ? x0 : x1) - slope * (down ? y0 : y1), slope, way: down ? 1 : -1 });
		});
	edges.sort((a, b) => a.top - b.top);
	let next = 0;
	let active: typeof edges = [];
	for (let row = 0; row < height * ROWS; row++) {
		const y = (row + 0.5) / ROWS;
		while (next < edges.length && edges[next]!.top <= y) active.push(edges[next++]!);
		active = active.filter((edge) => edge.bottom > y);
		if (!active.length) continue;
		const cuts = active.map(({ x, slope, way }) => ({ x: x + slope * y, way })).sort((a, b) => a.x - b.x);
		const line = Math.floor(row / ROWS) * width;
		let wind = 0;
		for (let i = 0; i + 1 < cuts.length; i++) {
			wind += cuts[i]!.way;
			if (evenOdd ? i % 2 : !wind) continue;
			const [from, to] = [Math.max(0, cuts[i]!.x), Math.min(width, cuts[i + 1]!.x)];
			if (to <= from) continue;
			const [first, last] = [Math.floor(from), Math.min(width - 1, Math.floor(to))];
			if (first === last) mask[line + first]! += (to - from) / ROWS;
			else {
				mask[line + first]! += (first + 1 - from) / ROWS;
				for (let x = first + 1; x < last; x++) mask[line + x]! += 1 / ROWS;
				mask[line + last]! += (to - last) / ROWS;
			}
		}
	}
	for (let i = 0; i < mask.length; i++) if (mask[i]! > 1) mask[i] = 1;
	return mask;
}

/** Closed outlines that cover a line of some width, with pointed or round corners. */
export function strokeOutlines(points: readonly Point[], closed: boolean, width: number, round: boolean): Point[][] {
	const half = width / 2;
	const parts: Point[][] = [];
	const list = points.filter(([x, y], i) => !i || Math.hypot(x - points[i - 1]![0], y - points[i - 1]![1]) > 1e-6);
	if (closed && list.length > 1 && Math.hypot(list[0]![0] - list[list.length - 1]![0], list[0]![1] - list[list.length - 1]![1]) < 1e-6) list.pop();
	const count = closed ? list.length : list.length - 1;
	const normal = (i: number): Point => {
		const [a, b] = [list[i % list.length]!, list[(i + 1) % list.length]!];
		const length = Math.hypot(b[0] - a[0], b[1] - a[1]);
		return [(-(b[1] - a[1]) / length) * half, ((b[0] - a[0]) / length) * half];
	};
	/** All parts run the same way, so that overlaps do not cancel each other. */
	const add = (part: Point[]): void => {
		const area = part.reduce((sum, [x, y], i) => sum + x * part[(i + 1) % part.length]![1] - y * part[(i + 1) % part.length]![0], 0);
		parts.push(area < 0 ? part.reverse() : part);
	};
	for (let i = 0; i < count; i++) {
		const [a, b, n] = [list[i]!, list[(i + 1) % list.length]!, normal(i)];
		add([[a[0] + n[0], a[1] + n[1]], [b[0] + n[0], b[1] + n[1]], [b[0] - n[0], b[1] - n[1]], [a[0] - n[0], a[1] - n[1]]]);
		if (!closed && i === count - 1) continue;
		const m = normal(i + 1);
		const turn = n[0] * m[1] - n[1] * m[0];
		// In a curve there is nothing to round, and at the end of a dash it would show.
		if (round && n[0] * m[0] + n[1] * m[1] < 0.97 * half * half) {
			add(Array.from({ length: 16 }, (_, k): Point => [b[0] + half * Math.cos((k * Math.PI) / 8), b[1] + half * Math.sin((k * Math.PI) / 8)]));
			continue;
		}
		const side = turn > 0 ? -1 : 1;
		const [p, q]: [Point, Point] = [[b[0] + side * n[0], b[1] + side * n[1]], [b[0] + side * m[0], b[1] + side * m[1]]];
		// Directions into the corner and out of it, and the way that the point of the corner looks.
		const [u, v]: [Point, Point] = [[n[1] / half, -n[0] / half], [m[1] / half, -m[0] / half]];
		const size = Math.hypot(u[0] - v[0], u[1] - v[1]);
		const tip: Point[] = [];
		if (size > 1e-6) {
			const [dx, dy] = [(u[0] - v[0]) / size, (u[1] - v[1]) / size];
			const near = side * (n[0] * dx + n[1] * dy);
			const slope = u[0] * dx + u[1] * dy;
			// A point that reaches further than eight times the width is cut there, as Office does.
			const whole = (half * half) / Math.max(near, 1e-9);
			const long = (Math.min(whole, 8 * half) - near) / slope;
			// A line that turns right back has no point.
			if (whole < 100 * half) tip.push([p[0] + u[0] * long, p[1] + u[1] * long]);
			if (whole > 8 * half && whole < 100 * half) tip.push([q[0] - v[0] * long, q[1] - v[1] * long]);
		}
		add([b, p, ...tip, q]);
	}
	return parts;
}

/**
 * The lines that a compound line is made of. `bands` are shares of its width, counted
 * from the left of its direction.
 */
export function bandOutlines(points: readonly Point[], closed: boolean, width: number, round: boolean, bands: readonly (readonly [from: number, to: number])[]): Point[][] {
	const list = points.filter(([x, y], i) => !i || Math.hypot(x - points[i - 1]![0], y - points[i - 1]![1]) > 1e-6);
	if (closed && list.length > 1 && Math.hypot(list[0]![0] - list[list.length - 1]![0], list[0]![1] - list[list.length - 1]![1]) < 1e-6) list.pop();
	if (list.length < 2) return [];
	const count = closed ? list.length : list.length - 1;
	const ways = Array.from({ length: count }, (_, i): Point => {
		const [a, b] = [list[i]!, list[(i + 1) % list.length]!];
		const length = Math.hypot(b[0] - a[0], b[1] - a[1]);
		return [(b[0] - a[0]) / length, (b[1] - a[1]) / length];
	});
	/** The line moved to its left by a distance. */
	const moved = (by: number): Point[] => list.flatMap(([x, y], i): Point[] => {
		const [u, v] = [ways[closed ? (i + count - 1) % count : i - 1], ways[i]];
		const [a, b] = [u ?? v!, v ?? u!];
		const side = a[0] * b[1] - a[1] * b[0];
		const cos = a[0] * b[0] + a[1] * b[1];
		if (round && side * by > 0 && cos < 0.95) {
			const [from, turn] = [Math.atan2(-a[0] * by, a[1] * by), Math.atan2(side, cos)];
			const steps = Math.max(2, Math.ceil(Math.abs(turn) / 0.2));
			return Array.from({ length: steps + 1 }, (_, k): Point => [x + Math.abs(by) * Math.cos(from + (turn * k) / steps), y + Math.abs(by) * Math.sin(from + (turn * k) / steps)]);
		}
		const share = by / Math.max(1 + cos, 0.03);
		return [[x + (a[1] + b[1]) * share, y - (a[0] + b[0]) * share]];
	});
	return bands.flatMap(([from, to]) => {
		const [left, right] = [moved(width * (0.5 - from)), moved(width * (0.5 - to)).reverse()];
		return closed ? [left, right] : [[...left, ...right]];
	});
}

/** One pass of a moving average over rows or columns. */
function average(source: Float32Array, width: number, height: number, radius: number, across: boolean): Float32Array {
	const result = new Float32Array(source.length);
	const [lines, length, step, jump] = across ? [height, width, 1, width] : [width, height, width, 1];
	const whole = Math.floor(radius);
	const rest = radius - whole;
	const weight = 1 / (2 * radius + 1);
	for (let line = 0; line < lines; line++) {
		const start = line * jump;
		const at = (i: number): number => (i < 0 || i >= length ? 0 : source[start + i * step]!);
		let sum = 0;
		for (let i = -whole; i <= whole; i++) sum += at(i);
		for (let i = 0; i < length; i++) {
			result[start + i * step] = (sum + rest * (at(i - whole - 1) + at(i + whole + 1))) * weight;
			sum += at(i + whole + 1) - at(i - whole);
		}
	}
	return result;
}
/** Three averages come close to a Gaussian of the given deviation. */
export function blurred(mask: Float32Array, width: number, height: number, deviation: number): Float32Array {
	if (deviation <= 0.05) return mask;
	const radius = Math.min(Math.max(width, height), (Math.sqrt(4 * deviation * deviation + 1) - 1) / 2);
	let result = mask;
	for (let i = 0; i < 3; i++) result = average(average(result, width, height, radius, true), width, height, radius, false);
	return result;
}
/** Distance in pixels to the nearest covered pixel, by the two-pass method of Felzenszwalb and Huttenlocher. */
export function distance(mask: Float32Array, width: number, height: number, inside = false): Float32Array {
	const far = 1e12;
	const field = Float64Array.from(mask, (value) => {
		const part = inside ? 1 - value : value;
		// A partly covered pixel holds the edge.
		return part >= 0.999 ? 0 : part > 0 ? (1 - part) ** 2 : far;
	});
	const pass = (length: number, get: (i: number) => number, set: (i: number, value: number) => void): void => {
		const f = Float64Array.from({ length }, (_, i) => get(i));
		const v = new Int32Array(length);
		const z = new Float64Array(length + 1);
		let k = 0;
		z[0] = -Infinity;
		z[1] = Infinity;
		for (let q = 1; q < length; q++) {
			let s = 0;
			for (; ; k--) {
				const p = v[k]!;
				s = (f[q]! + q * q - (f[p]! + p * p)) / (2 * q - 2 * p);
				if (s > z[k]! || !k) break;
			}
			if (s <= z[k]!) s = -Infinity;
			else k++;
			v[k] = q;
			z[k] = s;
			z[k + 1] = Infinity;
		}
		k = 0;
		for (let q = 0; q < length; q++) {
			while (z[k + 1]! < q) k++;
			set(q, (q - v[k]!) ** 2 + f[v[k]!]!);
		}
	};
	for (let x = 0; x < width; x++) pass(height, (i) => field[i * width + x]!, (i, value) => (field[i * width + x] = value));
	for (let y = 0; y < height; y++) pass(width, (i) => field[y * width + i]!, (i, value) => (field[y * width + i] = value));
	return Float32Array.from(field, Math.sqrt);
}

export type Paint = Color | ((x: number, y: number) => Color);
/** Pixels with colours multiplied by their opacity. */
export class Canvas {
	readonly pixels: Float32Array;
	constructor(
		readonly width: number,
		readonly height: number,
	) {
		this.pixels = new Float32Array(width * height * 4);
	}
	paint(mask: Float32Array, paint: Paint): void {
		const { pixels, width } = this;
		for (let i = 0; i < mask.length; i++) {
			const cover = mask[i]!;
			if (cover <= 0) continue;
			const [r, g, b, a] = typeof paint === 'function' ? paint((i % width) + 0.5, Math.floor(i / width) + 0.5) : paint;
			const alpha = a * cover;
			const under = 1 - alpha;
			const at = i * 4;
			pixels[at] = pixels[at]! * under + r * alpha;
			pixels[at + 1] = pixels[at + 1]! * under + g * alpha;
			pixels[at + 2] = pixels[at + 2]! * under + b * alpha;
			pixels[at + 3] = pixels[at + 3]! * under + alpha;
		}
	}
	/** Put another canvas of the same size on top. */
	draw(other: Canvas): void {
		const { pixels } = this;
		for (let i = 0; i < pixels.length; i += 4) {
			const under = 1 - other.pixels[i + 3]!;
			for (let k = 0; k < 4; k++) pixels[i + k] = pixels[i + k]! * under + other.pixels[i + k]!;
		}
	}
	get opacity(): Float32Array {
		return Float32Array.from({ length: this.pixels.length / 4 }, (_, i) => this.pixels[i * 4 + 3]!);
	}
	/** Eight bits for each of red, green, blue and opacity, not multiplied. */
	toRgba(): Uint8Array {
		const out = new Uint8Array(this.pixels.length);
		for (let i = 0; i < out.length; i += 4) {
			const alpha = this.pixels[i + 3]!;
			out[i + 3] = Math.round(Math.min(1, alpha) * 255);
			if (out[i + 3]) for (let k = 0; k < 3; k++) out[i + k] = Math.round(Math.min(1, this.pixels[i + k]! / alpha) * 255);
		}
		return out;
	}
}
