/**
 * Lines as areas, and the parts of lines inside an area, for formats that only
 * limit a drawing to rectangles.
 *
 * @module utils/line-area
 */

import type { WorkLimit } from './area-combine.js';
import type { ClipArea, ClipPoint } from './clip-figures.js';

export interface Line {
	readonly points: readonly ClipPoint[];
	readonly closed: boolean;
}
/** Sides of a round corner, and the turn from which on a corner is round and not just filled. */
const [ROUND, SHARP] = [16, Math.PI / 12];

const withoutRepeats = (points: readonly ClipPoint[]): ClipPoint[] => points.filter(({ x, y }, i) => !i || Math.hypot(x - points[i - 1]!.x, y - points[i - 1]!.y) > 1e-6);
/** The area that lines with round ends and corners cover. Every outline runs the same way, so together they are one area. */
export function areaOfLines(lines: readonly Line[], width: number): ClipArea {
	const half = width / 2;
	const figures: ClipPoint[][] = [];
	const circle = ({ x, y }: ClipPoint): void => void figures.push(Array.from({ length: ROUND }, (_, i) => ({ x: x + half * Math.cos((2 * Math.PI * i) / ROUND), y: y + half * Math.sin((2 * Math.PI * i) / ROUND) })));
	for (const { points: all, closed } of lines) {
		const points = withoutRepeats(closed && all.length ? [...all, all[0]!] : all);
		if (points.length < 2) {
			if (points.length) circle(points[0]!);
			continue;
		}
		const angles = points.slice(1).map((to, i) => Math.atan2(to.y - points[i]!.y, to.x - points[i]!.x));
		const at = ({ x, y }: ClipPoint, angle: number, side: 1 | -1): ClipPoint => ({ x: x + side * half * Math.sin(angle), y: y - side * half * Math.cos(angle) });
		angles.forEach((angle, i) => {
			const [from, to] = [points[i]!, points[i + 1]!];
			figures.push([at(from, angle, 1), at(to, angle, 1), at(to, angle, -1), at(from, angle, -1)]);
			const next = angles[i + 1] ?? (closed ? angles[0]! : undefined);
			if (next === undefined) return;
			const turn = Math.atan2(Math.sin(next - angle), Math.cos(next - angle));
			if (Math.abs(turn) >= SHARP) circle(to);
			else if (turn > 0) figures.push([to, at(to, angle, 1), at(to, next, 1)]);
			else if (turn < 0) figures.push([to, at(to, next, -1), at(to, angle, -1)]);
		});
		if (!closed) [points[0]!, points.at(-1)!].forEach(circle);
	}
	return { figures, winding: true };
}

function isInside({ figures, winding }: ClipArea, { x, y }: ClipPoint): boolean {
	let [rounds, passed] = [0, 0];
	for (const points of figures)
		points.forEach((from, i) => {
			const to = points[(i + 1) % points.length]!;
			if (from.y > y === to.y > y || x >= from.x + ((to.x - from.x) * (y - from.y)) / (to.y - from.y)) return;
			rounds += to.y > from.y ? 1 : -1;
			passed++;
		});
	return winding ? rounds !== 0 : passed % 2 === 1;
}
/** What of thin lines lies in an area. `undefined` when that is too much work. */
export function linesInside(lines: readonly Line[], area: ClipArea, limit: WorkLimit): Line[] | undefined {
	const size = area.figures.reduce((sum, { length }) => sum + length, 0);
	const kept: ClipPoint[][] = [];
	for (const { points: all, closed } of lines) {
		const points = closed && all.length ? [...all, all[0]!] : all;
		let open: ClipPoint[] | undefined;
		for (let i = 0; i + 1 < points.length; i++) {
			const [from, to] = [points[i]!, points[i + 1]!];
			const [dx, dy] = [to.x - from.x, to.y - from.y];
			const shares = [0, 1];
			for (const figure of area.figures)
				figure.forEach((a, k) => {
					const b = figure[(k + 1) % figure.length]!;
					const [ex, ey] = [b.x - a.x, b.y - a.y];
					const cross = dx * ey - dy * ex;
					if (!cross) return;
					const [share, other] = [((a.x - from.x) * ey - (a.y - from.y) * ex) / cross, ((a.x - from.x) * dy - (a.y - from.y) * dx) / cross];
					if (share > 0 && share < 1 && other >= 0 && other <= 1) shares.push(share);
				});
			if (!limit.take(size * shares.length)) return undefined;
			shares.sort((a, b) => a - b);
			for (let k = 0; k + 1 < shares.length; k++) {
				const [start, end] = [shares[k]!, shares[k + 1]!].map((share) => ({ x: from.x + dx * share, y: from.y + dy * share })) as [ClipPoint, ClipPoint];
				if (!isInside(area, { x: (start.x + end.x) / 2, y: (start.y + end.y) / 2 })) open = undefined;
				else if (open) open.push(end);
				else kept.push((open = [start, end]));
			}
		}
	}
	return kept.map((points) => ({ points, closed: false }));
}
