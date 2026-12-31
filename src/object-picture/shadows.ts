/**
 * Shadows and glow of shapes and pictures on a worksheet.
 *
 * @module object-picture/shadows
 */

import { dashes, joined, type EmfCanvas, type Point, type Stroke } from '../chart-picture/emf-canvas.js';
import { boundsOf, type Frame } from '../chart-picture/paint.js';
import { blur, coverLine, coverPolygon, coverSharpLine, type Mask } from '../chart-picture/raster.js';
import type { XlsChartGlow } from '../legacy-excel-chart-effects.js';

/** A shadow behind a shape: its outline scaled and slanted about a point, and moved. */
export interface Shadow {
	readonly rgb: string;
	/** 0 to 1. */
	readonly opacity: number;
	/** Points. */
	readonly blur: number;
	readonly x: number;
	readonly y: number;
	readonly scaleX: number;
	readonly scaleY: number;
	/** Sideways per unit of height, and down per unit of width. */
	readonly skewX: number;
	readonly skewY: number;
	/** The point that stays in its place, in parts of the size from the middle. */
	readonly originX: number;
	readonly originY: number;
	/** The shadow turns with the shape. */
	readonly turns: boolean;
}
/** What throws the shadow. Points are those of the picture, or of the shape before it turns for a shadow that turns with it. */
export interface Caster {
	/** Filled outlines; the contours of one cut holes into each other. */
	readonly areas: readonly (readonly (readonly Point[])[])[];
	readonly lines: readonly { readonly points: readonly Point[]; readonly closed: boolean }[];
	readonly stroke: Stroke | undefined;
	/** Opacity of the fill. */
	readonly opacity: number;
	/** Share of a filled area that can be seen, for pictures one can see through. */
	readonly seen?: (x: number, y: number, step: number) => number;
	/** From the points above to the picture. */
	readonly place: (point: Point) => Point;
	/** From the picture to the places that `seen` takes. */
	readonly back?: (x: number, y: number) => Point;
}
/** Sharp shadows get more pixels than blurred ones. */
const SHARP = 160_000;

/** The way of a point of the shape to its shadow, and back. */
export function shadowWay(shadow: Shadow, { x, y, w, h }: Frame): { there: (point: Point) => Point; back: (point: Point) => Point } {
	const [cx, cy] = [x + w * (0.5 + shadow.originX), y + h * (0.5 + shadow.originY)];
	const { scaleX: a, skewX: b, skewY: c, scaleY: d } = shadow;
	const area = a * d - b * c || 1e-6;
	return {
		there: ([px, py]) => [cx + (px - cx) * a + (py - cy) * b + shadow.x, cy + (px - cx) * c + (py - cy) * d + shadow.y],
		back: ([sx, sy]) => {
			const [dx, dy] = [sx - shadow.x - cx, sy - shadow.y - cy];
			return [cx + (dx * d - dy * b) / area, cy + (dy * a - dx * c) / area];
		},
	};
}
const grown = ({ x, y, w, h }: Frame, by: number): Frame => ({ x: x - by, y: y - by, w: w + by * 2, h: h + by * 2 });

function coverArea(mask: Mask, parts: readonly (readonly Point[])[]): void {
	const known = parts.filter(({ length }) => length > 2);
	if (known.length) coverPolygon(mask, joined(known));
}
/** Add lines to a mask; dashes leave gaps. */
function coverStroke(mask: Mask, points: readonly Point[], closed: boolean, width: number, { dash, sharp }: Stroke): void {
	const line = closed ? [...points, points[0]!] : points;
	const cover = sharp ? coverSharpLine : coverLine;
	if (dash) dashes(line, dash, (part) => cover(mask, part, width));
	else cover(mask, line, width);
}

export function castShadow(canvas: EmfCanvas, shadow: Shadow, caster: Caster): void {
	const { areas, lines, stroke, opacity, seen, place, back } = caster;
	const all = [...areas.flat(2), ...lines.flatMap(({ points }) => points)];
	if (!all.length || shadow.opacity <= 0) return;
	const { there, back: from } = shadowWay(shadow, boundsOf(all));
	const moved = (points: readonly Point[]): Point[] => points.map((point) => place(there(point)));
	const [fills, strokes] = [areas.map((parts) => parts.map(moved)), stroke ? lines.map(({ points, closed }) => ({ closed, points: moved(points) })) : []];
	const { rgb } = shadow;
	const veiled = shadow.opacity < 0.996 || opacity < 0.996 || (stroke?.opacity ?? 1) < 0.996;
	if (!veiled && !(shadow.blur > 0.05) && !seen) {
		for (const parts of fills) canvas.area(parts, rgb);
		for (const { points, closed } of strokes) {
			const line = { rgb, width: stroke!.width, ...(stroke!.dash ? { dash: stroke!.dash } : {}), ...(stroke!.sharp ? { sharp: true } : {}) };
			if (closed && points.length > 2) canvas.polygon(points, undefined, line);
			else canvas.polyline(points, line);
		}
		return;
	}
	const bounds = boundsOf([...fills.flat(2), ...strokes.flatMap(({ points }) => points)]);
	const width = stroke?.width ?? 0;
	canvas.cover(grown(bounds, width / 2 + shadow.blur + 1), (mask) => {
		for (const parts of fills) coverArea(mask, parts);
		const { cover, scale, frame } = mask;
		if (seen && back)
			for (let at = 0; at < cover.length; at++) {
				if (!cover[at]) continue;
				const [x, y] = from(back(frame.x + ((at % mask.width) + 0.5) / scale, frame.y + (Math.floor(at / mask.width) + 0.5) / scale));
				cover[at]! *= seen(x, y, 1 / scale);
			}
		else if (opacity < 1) for (let at = 0; at < cover.length; at++) cover[at]! *= opacity;
		if (stroke) {
			const over: Mask = { ...mask, cover: new Float32Array(cover.length) };
			for (const { points, closed } of strokes) coverStroke(over, points, closed, width, stroke);
			for (let at = 0; at < cover.length; at++) cover[at] = Math.max(cover[at]!, over.cover[at]! * (stroke.opacity ?? 1));
		}
		blur(mask, shadow.blur / 3);
	}, rgb, shadow.opacity, shadow.blur > 2 ? undefined : SHARP);
}

/** Light around the outlines of a shape; `caster` holds places in the picture. */
export function castGlow(canvas: EmfCanvas, { radius, rgb, transparency }: XlsChartGlow, { areas, lines, stroke, place }: Caster): void {
	const fills = areas.map((parts) => parts.map((points) => points.map(place)));
	const strokes = lines.map(({ points, closed }) => ({ closed, points: points.map(place) }));
	const all = [...fills.flat(2), ...strokes.flatMap(({ points }) => points)];
	if (!all.length) return;
	const width = stroke?.width ?? 0;
	canvas.cover(grown(boundsOf(all), width / 2 + radius + 1), (mask) => {
		for (const parts of fills) coverArea(mask, parts);
		for (const { points, closed } of strokes) coverStroke(mask, points, closed, width + radius, { rgb, width });
		blur(mask, radius / 6);
	}, rgb, 1 - transparency);
}
