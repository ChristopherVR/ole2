/**
 * How Excel lights the bodies of 3-D charts, measured on its own pictures.
 * Their lights are fixed: the one a file names shows only in flat charts and in
 * legends. Materials change the brightness and what one can see through.
 *
 * @module chart-picture/bodies
 */

import type { XlsChartEffects } from '../legacy-excel-chart-effects.js';
import type { EmfCanvas, Point } from './emf-canvas.js';
import { reliefOf, type Rgb } from './lighting.js';
import { boundsOf, darker, isStyled, paler, plain, styled, type Fill, type PlainFill } from './paint.js';
import { blur, coverLine, coverPolygon } from './raster.js';

/** A direction in the picture: to the right, up and towards the viewer. */
export type Direction = readonly [right: number, up: number, towards: number];

/** Brightness and share of the colour of a face seen from the front, and of one seen from the side; the rest is white. */
const MATERIALS: Readonly<Record<string, readonly [front: number, steep: number, solid: number, thin: number]>> = {
	legacyMetal: [0.675, 0.675, 1, 1],
	metal: [1, 1, 1, 0.75],
	translucentPowder: [1, 1, 0.58, 0.11],
	powder: [1.12, 0.75, 0.42, 0.35],
	dkEdge: [1, 0.5, 1, 1],
	softEdge: [1, 1, 1, 0.71],
	clear: [1, 1, 0.18, 0.72],
	flat: [1, 1.17, 1, 1],
};
/** Materials whose rest is what lies behind them. */
const CLEAR = ['translucentPowder', 'clear'];
/** Whether only the edges of a body are drawn. */
export const isWire = (effects: XlsChartEffects | undefined): boolean => effects?.material === 'legacyWireframe';

/** Fill of a face as bright as `by`; `towards` is 1 when one looks straight at it. */
export function bodyFill(fill: Fill, effects: XlsChartEffects | undefined, by: number, towards: number): Fill | undefined {
	if (isWire(effects)) return undefined;
	const look = effects?.material !== undefined && Object.hasOwn(MATERIALS, effects.material) ? MATERIALS[effects.material]! : undefined;
	if (!look) return darker(fill, by);
	const share = Math.min(1.3, (1 - Math.max(0, Math.min(1, towards))) ** 2 / 0.45);
	const [front, steep, solid, thin] = look;
	const { base, opacity } = isStyled(fill) ? fill : { base: fill, opacity: 1 };
	const color = darker(base, by * (front + (steep - front) * share)) as PlainFill;
	const own = Math.max(0.05, Math.min(1, solid + (thin - solid) * share));
	return CLEAR.includes(effects!.material!) ? styled(color, opacity * own) : styled(paler(color, 1 - own), opacity);
}

/** Brightness of a rounded column, bar or cone where its surface looks into a direction. */
export const roundLight = ([, up, towards]: Direction): number => 0.31 + 0.76 * Math.sqrt(Math.max(0, towards) ** 2 + 0.3 * up ** 2);
/** The same for a 3-D pie, whose light comes from the left; `angle` runs clockwise from the back, `up` is the height of the direction. */
export const pieLight = (angle: number, up = 0): number => Math.min(1.15, 0.39 + 0.53 * Math.max(0, Math.cos(angle - 4.1) * Math.sqrt(1 - up ** 2) + up));

const direction = (parts: readonly number[]): Direction => {
	const length = Math.hypot(...parts) || 1;
	return parts.map((part) => part / length) as unknown as Direction;
};
/** One visible face of a block: its corners in the picture, its direction and that of the faces beyond its edges. */
export interface BlockFace {
	points: readonly Point[];
	normal: Direction;
	beyond: readonly Direction[];
}
/** Cut the corners of a polygon by a curve. */
function rounded(points: readonly Point[], by: number): Point[] {
	return points.flatMap((corner, i): Point[] => {
		const ends = [points.at(i - 1)!, points[(i + 1) % points.length]!].map((other): Point => {
			const length = Math.hypot(other[0] - corner[0], other[1] - corner[1]) || 1;
			const share = Math.min(0.5, by / length);
			return [corner[0] + (other[0] - corner[0]) * share, corner[1] + (other[1] - corner[1]) * share];
		}) as [Point, Point];
		return Array.from({ length: 5 }, (_, k): Point => {
			const t = k / 4;
			return [0, 1].map((axis) => ends[0][axis]! * (1 - t) ** 2 + corner[axis]! * 2 * t * (1 - t) + ends[1][axis]! * t ** 2) as unknown as Point;
		});
	});
}
/** The outline around some points. */
function hull(points: readonly Point[]): Point[] {
	const sorted = [...points].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
	const half = (list: readonly Point[]): Point[] => {
		const out: Point[] = [];
		for (const point of list) {
			while (out.length > 1) {
				const [a, b] = [out.at(-2)!, out.at(-1)!];
				if ((b[0] - a[0]) * (point[1] - a[1]) - (b[1] - a[1]) * (point[0] - a[0]) > 1e-9) break;
				out.pop();
			}
			out.push(point);
		}
		return out.slice(0, -1);
	};
	return [...half(sorted), ...half([...sorted].reverse())];
}
/** Draw a block whose edges are bevelled. Returns false when it is too large to be drawn point by point. */
export function drawBlock(canvas: EmfCanvas, faces: readonly BlockFace[], fill: Fill, effects: XlsChartEffects): boolean {
	const { bevel } = effects;
	if (!bevel || !faces.length) return false;
	const outline = rounded(hull(faces.flatMap(({ points }) => points)), Math.min(bevel.width, bevel.height) * 0.8);
	// Excel rounds the edges of blocks whatever the kind of the bevel.
	const relief = reliefOf({ ...bevel, type: 'circle' });
	const base = plain(fill);
	const parts = [0, 2, 4].map((at) => Number.parseInt(base.slice(at, at + 2), 16) / 255);
	const known = faces.map((face) => {
		const area = face.points.reduce((sum, [x, y], i) => sum + x * face.points[(i + 1) % face.points.length]![1] - face.points[(i + 1) % face.points.length]![0] * y, 0);
		return { ...face, lines: face.points.map(([x, y], i) => {
			const [bx, by] = face.points[(i + 1) % face.points.length]!;
			const length = (Math.hypot(bx - x, by - y) || 1) * Math.sign(area || 1);
			return [-(by - y) / length, (bx - x) / length, x, y] as const;
		}) };
	});
	return canvas.pixels(outline, ([x, y]): Rgb => {
		let best = known[0]!;
		let depth = -Infinity;
		let distances: number[] = [];
		for (const face of known) {
			const own = face.lines.map(([nx, ny, px, py]) => (x - px) * nx + (y - py) * ny);
			const least = Math.min(...own);
			if (least > depth) [best, depth, distances] = [face, least, own];
		}
		const normal = [...best.normal];
		distances.forEach((distance, i) => {
			const slope = Math.max(-1, Math.min(1, relief(Math.max(0, distance))));
			best.beyond[i]!.forEach((part, axis) => (normal[axis]! += part * slope));
		});
		const by = roundLight(direction(normal));
		return parts.map((part) => Math.min(1, part * by)) as unknown as Rgb;
	}, isStyled(fill) ? fill.opacity : 1);
}

/** Shadow of a body on the floor under it: Excel counts only its blur, and draws it around the foot. `squash` is how flat the floor looks. */
export function drawFloorShadow(canvas: EmfCanvas, foot: readonly Point[], effects: XlsChartEffects | undefined, squash: number): void {
	const shadow = effects?.shadow;
	if (!shadow || shadow.inner || !foot.length) return;
	const reach = Math.min(40, shadow.blur) * 1.2 + 0.5;
	const { x, y, w, h } = boundsOf(foot);
	canvas.cover({ x: x - reach * 1.5, y: y - reach * 1.5 * squash, w: w + reach * 3, h: h + reach * 3 * squash }, (mask) => {
		coverPolygon(mask, foot);
		coverLine(mask, [...foot, foot[0]!], reach * squash);
		blur(mask, reach / 3, (reach / 3) * squash);
	}, darker(shadow.rgb, 0.1) as string, 1 - shadow.transparency);
}
