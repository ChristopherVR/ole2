/**
 * Outlines of the basic shapes, dashes and the places of markers.
 *
 * @module svg/shapes
 */

import { flattened, type Outline, type Point, type Segment } from './geometry.js';
import { arc, numbers, pathData } from './values.js';

const ellipse = (cx: number, cy: number, rx: number, ry: number): Segment[] => [['M', cx + rx, cy], ...arc(cx + rx, cy, rx, ry, 0, false, true, cx - rx, cy), ...arc(cx - rx, cy, rx, ry, 0, false, true, cx + rx, cy), ['Z']];

/** `get` gives a length by name; `percent` says along which side of the view. */
export function shapeOf(name: string, text: (name: string) => string | undefined, get: (name: string, side: 0 | 1 | 2) => number | undefined): Outline | undefined {
	const [x, y] = [get('x', 0) ?? 0, get('y', 1) ?? 0];
	// A negative radius counts as none given.
	const radius = (key: string, side: 0 | 1): number | undefined => { const value = get(key, side); return value !== undefined && value >= 0 ? value : undefined; };
	switch (name) {
		case 'path': return pathData((text('d') ?? '').replace(/^\s*path\(\s*["']|["']\s*\)\s*$/g, ''));
		case 'line': return [['M', get('x1', 0) ?? 0, get('y1', 1) ?? 0], ['L', get('x2', 0) ?? 0, get('y2', 1) ?? 0]];
		case 'polyline':
		case 'polygon': {
			const list = numbers(text('points') ?? ''), out: Segment[] = [];
			for (let i = 0; i + 1 < list.length; i += 2) out.push([i ? 'L' : 'M', list[i]!, list[i + 1]!]);
			if (name === 'polygon' && out.length) out.push(['Z']);
			return out;
		}
		case 'circle': {
			const r = get('r', 2) ?? 0;
			return r > 0 ? ellipse(get('cx', 0) ?? 0, get('cy', 1) ?? 0, r, r) : [];
		}
		case 'ellipse': {
			const across = radius('rx', 0), down = radius('ry', 1), rx = across ?? down ?? 0, ry = down ?? across ?? 0;
			return rx > 0 && ry > 0 ? ellipse(get('cx', 0) ?? 0, get('cy', 1) ?? 0, rx, ry) : [];
		}
		case 'rect': {
			const w = get('width', 0) ?? 0, h = get('height', 1) ?? 0, across = radius('rx', 0), down = radius('ry', 1);
			if (!(w > 0 && h > 0)) return [];
			const rx = Math.min(across ?? down ?? 0, w / 2), ry = Math.min(down ?? across ?? 0, h / 2);
			if (!rx || !ry) return [['M', x, y], ['L', x + w, y], ['L', x + w, y + h], ['L', x, y + h], ['Z']];
			const corner = (fromX: number, fromY: number, toX: number, toY: number): Segment[] => [['L', fromX, fromY], ...arc(fromX, fromY, rx, ry, 0, false, true, toX, toY)];
			return [['M', x + rx, y], ...corner(x + w - rx, y, x + w, y + ry), ...corner(x + w, y + h - ry, x + w - rx, y + h), ...corner(x + rx, y + h, x, y + h - ry), ...corner(x, y + ry, x + rx, y), ['Z']];
		}
		default: return undefined;
	}
}

/** The dashes of an outline as lines of their own; undefined when there are too many. */
export function dashed(outline: Outline, pattern: readonly number[], offset: number, tolerance: number): Segment[] | undefined {
	const list = pattern.length % 2 ? [...pattern, ...pattern] : pattern, total = list.reduce((a, b) => a + b, 0), out: Segment[] = [];
	for (const { points, closed } of flattened(outline, tolerance)) {
		const all = closed ? [...points, points[0]!] : points;
		let index = 0, left = ((offset % total) + total) % total;
		// A dash of length 0 at the very start is a dot there.
		while (left > list[index]! || (left && left === list[index]!)) { left -= list[index]!; index = (index + 1) % list.length; }
		left = list[index]! - left;
		let on = index % 2 === 0;
		if (on) out.push(['M', ...all[0]!]);
		for (let i = 1; i < all.length; i++) {
			const [x0, y0] = all[i - 1]!, [x1, y1] = all[i]!, size = Math.hypot(x1 - x0, y1 - y0);
			let done = 0;
			while (size - done > left) {
				done += left;
				const x = x0 + ((x1 - x0) * done) / size, y = y0 + ((y1 - y0) * done) / size;
				// A dash without length still has its caps, which need a direction.
				if (on) out.push(['L', ...(left ? ([x, y] as const) : ([x + ((x1 - x0) / size) * tolerance, y + ((y1 - y0) / size) * tolerance] as const))]);
				else out.push(['M', x, y]);
				on = !on;
				index = (index + 1) % list.length;
				left = list[index]!;
				if (out.length > 200000) return undefined;
			}
			left -= size - done;
			if (on) out.push(['L', x1, y1]);
		}
	}
	return out;
}

export interface Vertex { readonly x: number; readonly y: number; readonly into?: Point; readonly out?: Point }
/** Points where markers can be, with the directions of the lines before and after them. */
export function verticesOf(outline: Outline): Vertex[] {
	const list: { x: number; y: number; into?: Point; out?: Point }[] = [];
	let start = -1;
	const direction = (from: Point, ...to: Point[]): Point | undefined => {
		for (const [x, y] of to) {
			const size = Math.hypot(x - from[0], y - from[1]);
			if (size > 1e-9) return [(x - from[0]) / size, (y - from[1]) / size];
		}
		return undefined;
	};
	const add = (x: number, y: number, into: Point | undefined, out: Point | undefined): void => {
		const last = list[list.length - 1];
		if (last && out) last.out = out;
		list.push({ x, y, ...(into && { into }) });
	};
	for (const part of outline) {
		const last = list[list.length - 1], from: Point = last ? [last.x, last.y] : [0, 0];
		if (part[0] === 'M') {
			start = list.length;
			list.push({ x: part[1], y: part[2] });
		} else if (part[0] === 'Z') {
			const first = list[start];
			if (!first) continue;
			const way = direction(from, [first.x, first.y]) ?? last?.into;
			add(first.x, first.y, way, way);
			if (way) first.into = way;
			if (first.out) list[list.length - 1]!.out = first.out;
		} else if (part[0] === 'C') {
			const [a, b, to]: [Point, Point, Point] = [[part[1], part[2]], [part[3], part[4]], [part[5], part[6]]], back = direction(to, b, a, from);
			add(...to, back && [-back[0], -back[1]], direction(from, a, b, to));
		} else {
			const way = direction(from, [part[1], part[2]]);
			add(part[1], part[2], way, way);
		}
	}
	return list;
}
/** Degrees in which a marker points. */
export function angleOf({ into, out }: Vertex): number {
	const x = (into?.[0] ?? 0) + (out?.[0] ?? 0), y = (into?.[1] ?? 0) + (out?.[1] ?? 0);
	const [dx, dy] = Math.hypot(x, y) > 1e-9 ? [x, y] : into ? [-into[1], into[0]] : [1, 0];
	return (Math.atan2(dy, dx) * 180) / Math.PI;
}
