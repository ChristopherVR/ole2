/**
 * How Excel shapes and lights the bodies of 3-D charts, measured on its own
 * pictures. One lamp is fixed to the chart: the lights a file names show only in
 * flat charts and in legends. Materials do the same as there.
 *
 * @module chart-picture/bodies
 */

import type { XlsChartBevel, XlsChartEffects } from '../legacy-excel-chart-effects.js';
import type { EmfCanvas, Point } from './emf-canvas.js';
import type { Surface } from './lighting.js';
import { boundsOf, darker, isStyled, recolored, styled, type Fill } from './paint.js';
import { blur, coverLine, coverPolygon } from './raster.js';

/** A direction in the picture: to the right, up and towards the viewer. */
export type Direction = readonly [right: number, up: number, towards: number];
export const direction = (parts: readonly number[]): Direction => {
	const length = Math.hypot(...parts) || 1;
	return parts.map((part) => part / length) as unknown as Direction;
};

/** Whether only the edges of a body are drawn. */
export const isWire = (effects: XlsChartEffects | undefined): boolean => effects?.material === 'legacyWireframe';

/** Fill of a face that looks into a direction. */
export function bodyFill(fill: Fill, effects: XlsChartEffects | undefined, surface: Surface, [right, up, towards]: Direction): Fill | undefined {
	if (isWire(effects)) return undefined;
	const { base, opacity } = isStyled(fill) ? fill : { base: fill, opacity: 1 };
	return styled(recolored(base, (color) => surface(color, right, up, towards, opacity)), surface([0, 0, 0], right, up, towards, opacity)[3]);
}
/** Where the lamp over a 3-D pie is, from wherever one looks at it. */
export const PIE_LAMP: Direction = [-1, 1, 1];

/** Part of the surface of a body: its corners and direction, across, along and behind. */
export interface Patch {
	points: readonly Direction[];
	normal: Direction;
	/** Narrow parts of a rounded edge take one colour of the fill. */
	small?: true;
}
/** How far a rounded edge reaches over the end of a body and down its sides. */
export interface Edge {
	inwards: number;
	down: number;
}
interface Rim {
	at: readonly [number, number];
	to: readonly [number, number];
}
/** The outline of a body across its length, moved inwards. */
function rimOf([a, b]: readonly [number, number], round: boolean, radius: number, inwards: number, steps: number): Rim[] {
	const ring = (count: number, map: (cos: number, sin: number) => Rim): Rim[] => Array.from({ length: count }, (_, i) => map(Math.cos((i / count) * 2 * Math.PI), Math.sin((i / count) * 2 * Math.PI)));
	if (round) return ring(64, (cos, sin) => ({ at: [cos * Math.max(0, a - inwards), sin * Math.max(0, b - inwards)], to: [cos, sin] }));
	const own = Math.max(0, radius - inwards);
	const middle = [a - Math.max(radius, inwards), b - Math.max(radius, inwards)] as const;
	return [0, 1, 2, 3].flatMap((corner) => {
		const [x, y] = ([[1, 1], [-1, 1], [-1, -1], [1, -1]] as const)[corner]!;
		return Array.from({ length: steps + 1 }, (_, i): Rim => {
			const angle = ((corner + i / steps) * Math.PI) / 2;
			const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
			return { at: [x * middle[0] + cos * own, y * middle[1] + sin * own], to: [cos, sin] };
		});
	});
}
/** A column of `half` its width and depth from `start` to `end`, whose long edges and whose top and foot can be rounded. */
export interface Body {
	half: readonly [number, number];
	start: number;
	end: number;
	round: boolean;
	radius: number;
	top: Edge | undefined;
	foot: Edge | undefined;
	/** Parts of a quarter of a circle. */
	steps: number;
}
export function bodyMesh({ half, start, end, round, radius, top, foot, steps }: Body): Patch[] {
	const way = end < start ? -1 : 1;
	const out: Patch[] = [];
	const rings: { rim: Rim[]; at: number; flat: number; up: number }[] = [];
	const edge = ({ inwards, down }: Edge, at: number, up: 1 | -1): typeof rings =>
		Array.from({ length: steps + 1 }, (_, i) => {
			const angle = (i / steps) * (Math.PI / 2);
			const [flat, high] = [Math.cos(angle) / Math.max(1e-9, inwards), Math.sin(angle) / Math.max(1e-9, down)];
			const length = Math.hypot(flat, high);
			return { rim: rimOf(half, round, radius, inwards * (1 - Math.cos(angle)), steps), at: at - up * way * down * (1 - Math.sin(angle)), flat: flat / length, up: (up * way * high) / length };
		});
	const straight = (at: number) => ({ rim: rimOf(half, round, radius, 0, steps), at, flat: 1, up: 0 });
	rings.push(...(foot ? edge(foot, start, -1).reverse() : [straight(start)]), ...(top ? edge(top, end, 1) : [straight(end)]));
	const place = ({ at }: Rim, along: number): Direction => [at[0], along, at[1]];
	for (let r = 0; r + 1 < rings.length; r++) {
		const [low, high] = [rings[r]!, rings[r + 1]!];
		const level = low.flat === 1 && high.flat === 1;
		low.rim.forEach((from, i) => {
			const next = (i + 1) % low.rim.length;
			const [to, over, back] = [low.rim[next]!, high.rim[next]!, high.rim[i]!];
			const side = Math.hypot(from.at[0] - to.at[0], from.at[1] - to.at[1]) + Math.hypot(back.at[0] - over.at[0], back.at[1] - over.at[1]);
			if (side < 1e-9) return;
			const [x, y] = [from.to[0] + to.to[0], from.to[1] + to.to[1]];
			const flat = Math.hypot(x, y) || 1;
			// The sides of a body without round edges meet in its corners.
			const long = !round && (i + 1) % (steps + 1) === 0;
			const [nx, ny] = long ? [from.to[0], from.to[1]] : [x / flat, y / flat];
			const [out1, up] = [(low.flat + high.flat) / 2, (low.up + high.up) / 2];
			out.push({ points: [place(from, low.at), place(to, low.at), place(over, high.at), place(back, high.at)], normal: direction([nx * out1, up, ny * out1]), ...(level && long ? {} : { small: true }) });
		});
	}
	const [first, last] = [rings[0]!, rings.at(-1)!];
	out.push({ points: first.rim.map((item) => place(item, first.at)), normal: [0, -way, 0] }, { points: last.rim.map((item) => place(item, last.at)), normal: [0, way, 0] });
	return out;
}
/** Edges of a bevel for a body, which Excel makes round whatever the kind of the bevel. */
export function edgeOf(bevel: XlsChartBevel | undefined, most: number, long: number, scale: number): Edge | undefined {
	if (!bevel) return undefined;
	const [inwards, down] = [Math.min(most, bevel.width * scale), Math.min(most, long, bevel.height * scale)];
	return inwards > 0 && down > 0 ? { inwards, down } : undefined;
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
