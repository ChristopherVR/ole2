/**
 * The area that a pen covers along lines. Metafiles have a record for that,
 * but Office leaves it out when it makes a PDF file.
 *
 * @module svg/stroke
 */

import type { Pen } from './emf-writer.js';
import type { Point, Segment } from './geometry.js';

/**
 * The points of mitred corners, from the middle of the line on. PowerPoint cuts
 * these corners off when it draws a metafile that has no text.
 */
export function mitres(parts: readonly { readonly points: readonly Point[]; readonly closed: boolean }[], { width, join, miter }: Pen): Segment[] {
	const out: Segment[] = [], half = width / 2;
	if (join !== 'miter') return out;
	for (const { points: all, closed } of parts) {
		const points = all.filter(([x, y], i) => { const last = all[i - 1]; return !last || Math.hypot(x - last[0], y - last[1]) > 1e-9; });
		if (closed && points.length > 1 && Math.hypot(points[0]![0] - points[points.length - 1]![0], points[0]![1] - points[points.length - 1]![1]) <= 1e-9) points.pop();
		for (let i = closed ? 0 : 1; i < points.length - (closed ? 0 : 1) && points.length > 2; i++) {
			const [p, at, q] = [points[(i + points.length - 1) % points.length]!, points[i]!, points[(i + 1) % points.length]!];
			const before = Math.atan2(at[1] - p[1], at[0] - p[0]), way = Math.atan2(q[1] - at[1], q[0] - at[0]) - before, turn = Math.atan2(Math.sin(way), Math.cos(way)), reach = 1 / Math.cos(turn / 2);
			// Between the pieces of a curve there is nothing to see.
			if (Math.abs(turn) <= 0.3 || !(reach > 0 && reach <= miter)) continue;
			const from = before + (turn > 0 ? -Math.PI / 2 : Math.PI / 2);
			const away = (angle: number, by: number): Point => [at[0] + Math.cos(angle) * by, at[1] + Math.sin(angle) * by];
			const corner = [at, away(from, half), away(from + turn / 2, half * reach), away(from + turn, half)];
			corner.forEach(([x, y], k) => out.push([k ? 'L' : 'M', x, y]));
			out.push(['Z']);
		}
	}
	return out;
}

/** Polygons that all run in the same sense, so that together they are one area. */
export function strokeArea(parts: readonly { readonly points: readonly Point[]; readonly closed: boolean }[], { width, cap, join, miter }: Pen, tolerance: number): Segment[] {
	const out: Segment[] = [], half = width / 2, step = Math.max(0.05, Math.min(Math.PI / 4, 2 * Math.acos(Math.max(0, 1 - tolerance / half)) || 0));
	const add = (list: readonly Point[]): void => {
		const area = list.reduce((sum, [x, y], i) => { const [a, b] = list[(i + 1) % list.length]!; return sum + x * b - a * y; }, 0);
		if (area) (area > 0 ? list : [...list].reverse()).forEach(([x, y], i) => out.push([i ? 'L' : 'M', x, y]));
		if (area) out.push(['Z']);
	};
	/** A slice of the round pen at a point. */
	const slice = ([x, y]: Point, from: number, turn: number): void => {
		const count = Math.max(1, Math.ceil(Math.abs(turn) / step));
		add([[x, y], ...Array.from({ length: count + 1 }, (_, i): Point => { const angle = from + (turn * i) / count; return [x + Math.cos(angle) * half, y + Math.sin(angle) * half]; })]);
	};
	for (const part of parts) {
		const points = part.points.filter(([x, y], i) => { const last = part.points[i - 1]; return !last || Math.hypot(x - last[0], y - last[1]) > 1e-9; });
		if (part.closed && points.length > 2) { const [a, b] = [points[0]!, points[points.length - 1]!]; if (Math.hypot(a[0] - b[0], a[1] - b[1]) <= 1e-9) points.pop(); }
		const closed = part.closed && points.length > 1, ways: [number, number][] = [];
		for (let i = 0; i + (closed ? 0 : 1) < points.length; i++) {
			const [p, q] = [points[i]!, points[(i + 1) % points.length]!], size = Math.hypot(q[0] - p[0], q[1] - p[1]), [dx, dy] = [(q[0] - p[0]) / size, (q[1] - p[1]) / size];
			ways.push([dx, dy]);
			const before = cap === 'square' && !closed && !i ? half : 0, after = cap === 'square' && !closed && i === points.length - 2 ? half : 0, [nx, ny] = [-dy * half, dx * half];
			const [ax, ay, bx, by] = [p[0] - dx * before, p[1] - dy * before, q[0] + dx * after, q[1] + dy * after];
			add([[ax + nx, ay + ny], [ax - nx, ay - ny], [bx - nx, by - ny], [bx + nx, by + ny]]);
		}
		ways.forEach(([dx, dy], i) => {
			const next = ways[i + 1] ?? (closed ? ways[0] : undefined), at = points[(i + 1) % points.length]!;
			if (!next) return;
			const cross = dx * next[1] - dy * next[0], turn = Math.atan2(cross, dx * next[0] + dy * next[1]), side = turn > 0 ? -1 : 1;
			if (Math.abs(turn) < 1e-6) return;
			// The gap is on the outer side of the turn.
			const from = Math.atan2(dx * side, -dy * side);
			if (join === 'round' && Math.abs(turn) > 0.3) return slice(at, from, turn);
			const [a, b]: [Point, Point] = [[at[0] + Math.cos(from) * half, at[1] + Math.sin(from) * half], [at[0] + Math.cos(from + turn) * half, at[1] + Math.sin(from + turn) * half]], reach = 1 / Math.cos(turn / 2);
			// Between the pieces of a curve the kind of corner makes no difference.
			const pointed = reach > 0 && (Math.abs(turn) <= 0.3 || (join === 'miter' && reach <= miter));
			add([at, a, ...(pointed ? [[at[0] + Math.cos(from + turn / 2) * half * reach, at[1] + Math.sin(from + turn / 2) * half * reach] as const] : []), b]);
		});
		if (closed || cap !== 'round' || !ways.length) continue;
		const [first, last] = [ways[0]!, ways[ways.length - 1]!];
		slice(points[0]!, Math.atan2(first[1], first[0]) + Math.PI / 2, Math.PI);
		slice(points[points.length - 1]!, Math.atan2(last[1], last[0]) - Math.PI / 2, Math.PI);
	}
	return out;
}
