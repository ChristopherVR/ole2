/**
 * Arrowheads of open lines (ECMA-376 part 1, 20.1.8.38 and 20.1.8.57), with the
 * sizes that PowerPoint gives them.
 *
 * @module ppt/render/arrowheads
 */

import type { Point } from './outlines.js';
import { strokeOutlines } from './raster.js';

export type ArrowSize = 'sm' | 'med' | 'lg';
export interface Arrowhead {
	readonly kind: 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
	readonly width: ArrowSize;
	readonly length: ArrowSize;
}

/** Sizes in line widths. */
const SIZES: Readonly<Record<ArrowSize, number>> = { sm: 2, med: 3, lg: 5 };
/** Where the arms of an open head end, without their round ends. */
const ARM_WIDTHS: Readonly<Record<ArrowSize, number>> = { sm: 2.5, med: 3.5, lg: 5 };
const ARM_LENGTHS: Readonly<Record<ArrowSize, number>> = { sm: 2, med: 3, lg: 4.5 };
/** Room that PowerPoint keeps around the end of a line for an open head, in sizes of the head and in line widths: by width, then by length. */
const ARM_ROOM: Readonly<Record<ArrowSize, Readonly<Record<ArrowSize, readonly [head: number, line: number]>>>> = {
	sm: { sm: [1.26, 2.54], med: [1.54, 3.7], lg: [2.2, 5.37] },
	med: { sm: [1.15, 2.3], med: [1.62, 2.85], lg: [2.07, 4.16] },
	lg: { sm: [1.15, 2.2], med: [1.75, 2.35], lg: [2.6, 2.86] },
};
/** Heads of thinner lines are as large as those of a line of 2 points, here in pixels. */
const SMALLEST = (2 * 150) / 72;
/** Where the back of a swept head meets the line. */
const NOTCH = 0.6;

/** Pixels around the end of a line that its picture has for a head. The head does not fill them. */
export function arrowRoom({ kind, width, length }: Arrowhead, stroke: number): number {
	const unit = Math.max(stroke, SMALLEST);
	if (kind === 'arrow') return ARM_ROOM[width][length][0] * unit + ARM_ROOM[width][length][1] * stroke;
	return kind === 'diamond' || kind === 'oval' ? (Math.max(SIZES[width], SIZES[length]) * unit) / 2 : Math.hypot(SIZES[length], SIZES[width] / 2) * 0.907 * unit;
}
/**
 * The areas of the head at the end of a line, and the line that is left to draw.
 * The line is given in its direction towards the head.
 */
export function arrowhead(points: readonly Point[], { kind, width, length }: Arrowhead, stroke: number): { areas: Point[][]; rest: Point[] } {
	const unit = Math.max(stroke, SMALLEST);
	const [long, half] = kind === 'arrow' ? [ARM_LENGTHS[length] * unit, (ARM_WIDTHS[width] * unit) / 2] : [SIZES[length] * unit, (SIZES[width] * unit) / 2];
	const tip = points[points.length - 1]!;
	const setback = (stroke * Math.hypot(long, half)) / (2 * half);
	// The head looks along the line that it covers.
	const back = before(points, { triangle: long, stealth: long * NOTCH, diamond: long / 2, oval: long / 2, arrow: setback }[kind]).point;
	const size = Math.hypot(tip[0] - back[0], tip[1] - back[1]) || 1;
	const [ux, uy] = [(tip[0] - back[0]) / size, (tip[1] - back[1]) / size];
	/** A place by its distance behind the tip and beside the line. */
	const at = (behind: number, beside: number): Point => [tip[0] - ux * behind - uy * beside, tip[1] - uy * behind + ux * beside];
	const cut = (behind: number): Point[] => {
		const { point, index } = before(points, behind);
		return [...points.slice(0, index), point];
	};
	switch (kind) {
		case 'triangle':
			return { areas: [[at(0, 0), at(long, half), at(long, -half)]], rest: cut(long * 0.9) };
		case 'stealth':
			return { areas: [[at(0, 0), at(long, half), at(long * NOTCH, 0), at(long, -half)]], rest: cut(long * NOTCH * 0.95) };
		case 'diamond':
			return { areas: [[at(-long / 2, 0), at(0, half), at(long / 2, 0), at(0, -half)]], rest: [...points] };
		case 'oval':
			return { areas: [Array.from({ length: 48 }, (_, i) => at((Math.cos((i * Math.PI) / 24) * long) / 2, -Math.sin((i * Math.PI) / 24) * half))], rest: [...points] };
		case 'arrow': {
			// The corner of the open head reaches the end of the line with its point.
			const arms: Point[] = [at(setback + long, half), at(setback, 0), at(setback + long, -half)];
			const caps = [arms[0]!, arms[2]!].map(([x, y]) => Array.from({ length: 24 }, (_, i): Point => [x + (Math.cos((i * Math.PI) / 12) * stroke) / 2, y + (Math.sin((i * Math.PI) / 12) * stroke) / 2]));
			return { areas: [...strokeOutlines(arms, false, stroke, false), ...caps], rest: cut(setback) };
		}
	}
}
/** The point of a line that lies a distance from its end, as the crow flies. */
function before(points: readonly Point[], distance: number): { point: Point; index: number } {
	const [tx, ty] = points[points.length - 1]!;
	for (let i = points.length - 1; i > 0; i--) {
		const [[ax, ay], [bx, by]] = [points[i - 1]!, points[i]!];
		if (Math.hypot(ax - tx, ay - ty) < distance) continue;
		let [low, high] = [0, 1];
		for (let k = 0; k < 40; k++) {
			const middle = (low + high) / 2;
			if (Math.hypot(ax + (bx - ax) * middle - tx, ay + (by - ay) * middle - ty) >= distance) low = middle;
			else high = middle;
		}
		return { point: [ax + (bx - ax) * low, ay + (by - ay) * low], index: i };
	}
	return { point: points[0]!, index: 1 };
}
