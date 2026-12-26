/**
 * Outlines of shapes as the polygons of Excel 5.0/95, which have straight sides only.
 *
 * @module legacy-excel-biff5-write-outlines
 */
import type { XlsShapePath } from './legacy-excel-shape-path.js';
import { ByteWriter } from './legacy-excel-stream-model.js';

type Point = readonly [x: number, y: number];

/** Points lie in a square of this size. */
const SQUARE = 0x4000;
/** As many as one record holds. */
const MAX_POINTS = 500;
const CURVE_PARTS = 8;

export interface Biff5Outline {
	/** `COORDLIST` data. */
	points: Uint8Array;
	count: number;
	closed: boolean;
	/** Whether further pieces of the outline were left out. */
	cut: boolean;
}

/** Shapes with straight sides, as fractions of their size. The first adjustment is `a`. */
const PRESETS: Readonly<Record<string, (a: number) => Point[]>> = {
	diamond: () => [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	flowchartDecision: () => [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	triangle: (a) => [[a, 0], [1, 1], [0, 1]],
	flowchartExtract: () => [[0.5, 0], [1, 1], [0, 1]],
	flowchartMerge: () => [[0, 0], [1, 0], [0.5, 1]],
	rightTriangle: () => [[0, 0], [1, 1], [0, 1]],
};
const CONNECTORS: Readonly<Record<string, (a: number) => Point[]>> = {
	elbowConnector2: () => [[0, 0], [1, 0], [1, 1]],
	elbowConnector3: (a) => [[0, 0], [a, 0], [a, 1], [1, 1]],
};

function outline(points: readonly Point[], closed: boolean, cut: boolean, flipH: boolean, flipV: boolean): Biff5Outline | undefined {
	if (points.length < 2 || points.length > MAX_POINTS) return undefined;
	const out = new ByteWriter();
	const coordinate = (value: number, flip: boolean): number => Math.max(0, Math.min(SQUARE, Math.round((flip ? 1 - value : value) * SQUARE)));
	for (const [x, y] of points) out.u16(coordinate(x, flipH)).u16(coordinate(y, flipV));
	return { points: out.done(), count: points.length, closed, cut };
}

/** The outline of a preset shape or a bent connector; `adjust` is its first adjustment, a fraction of its width. */
export function presetOutline(type: string | undefined, adjust: number, flipH: boolean, flipV: boolean): Biff5Outline | undefined {
	const shape = PRESETS[type ?? ''];
	const points = (shape ?? CONNECTORS[type ?? ''])?.(adjust);
	return points && outline(points, shape !== undefined, false, flipH, flipV);
}

/** The first piece of a freeform, with curves as short lines. */
export function freeformOutline({ width, height, steps }: XlsShapePath, flipH: boolean, flipV: boolean): Biff5Outline | undefined {
	const points: Point[] = [];
	const push = (x: number, y: number): void => void points.push([width ? x / width : 0, height ? y / height : 0]);
	let last: Point = [0, 0];
	let closed = false;
	let cut = false;
	for (const [at, step] of steps.entries()) {
		if ('move' in step) {
			if (at) {
				cut = true;
				break;
			}
			last = [step.move[0], step.move[1]];
			push(...last);
		} else if ('line' in step) {
			last = [step.line[0], step.line[1]];
			push(...last);
		} else if ('curve' in step) {
			const [x1, y1, x2, y2, x, y] = step.curve;
			for (let i = 1; i <= CURVE_PARTS; i++) {
				const t = i / CURVE_PARTS;
				const mix = (a: number, b: number, c: number, d: number): number =>
					(1 - t) ** 3 * a + 3 * (1 - t) ** 2 * t * b + 3 * (1 - t) * t ** 2 * c + t ** 3 * d;
				push(mix(last[0], x1, x2, x), mix(last[1], y1, y2, y));
			}
			last = [x, y];
		} else closed = true;
		if (points.length > MAX_POINTS) return undefined;
	}
	const [first, end] = [points[0], points.at(-1)];
	// Excel does not repeat the point where a closed outline starts, and stops when it is there.
	if (closed && points.length > 2 && first && end && first[0] === end[0] && first[1] === end[1]) points.pop();
	return outline(points, closed, cut, flipH, flipV);
}
