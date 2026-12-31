/**
 * Pies, doughnuts, pies with a second plot, and radar charts.
 *
 * @module chart-picture/round-plots
 */

import type { XlsChartEffects } from '../legacy-excel-chart-effects.js';
import { bodyFill, drawFloorShadow, edgeOf, isWire, PIE_LAMP, type Direction, type Edge } from './bodies.js';
import { bodySurface } from './lighting.js';
import type { XlsChartGroup } from '../legacy-excel-chart-read.js';
import type { XlsLabelPosition } from '../legacy-excel-chart-parts-read.js';
import { niceScale, Scale } from './axis-scale.js';
import type { Fill, Frame, Point, Stroke } from './emf-canvas.js';
import { pieSize, radarSize, webLabel } from './earlier-layout.js';
import { heightOf } from './layout.js';
import { darker, isStyled, plain } from './paint.js';
import { HAIRLINE, THIN, type Box, type ChartPainter, type Drawn, type Side } from './painter.js';
import { PLACED_GAP, reachOf, sideOf } from './plot-area.js';
import { PIXELS, pixelWidth } from './screen-widths.js';

const TURN = Math.PI * 2;

interface Slice {
	/** Point of the series, or -1 for the points that the second plot shows. */
	point: number;
	from: number;
	sweep: number;
	share: number;
}
interface Disc {
	x: number;
	y: number;
	outer: number;
	inner: number;
	/** Height of the ellipse in relation to its width, and thickness below it. */
	squash: number;
	thick: number;
	/** Width of the plot area, on which the size of bevels depends. */
	room: number;
}

/** Draw a pie, doughnut, pie of pie or bar of pie. */
/** The plot area of a round chart is the rectangle around it. */
function drawBack(p: ChartPainter): void {
	p.area(p.chart.plotArea, p.plot);
}
export function drawPie(p: ChartPainter, room: Box, group: XlsChartGroup, series: readonly Drawn[]): void {
	const box = p.placed ?? room;
	const rings = group.type === 'doughnut' ? series : series.slice(0, 1);
	const first = rings[0];
	if (!first) return;
	if (group.type === 'pieOfPie' || group.type === 'barOfPie') {
		drawSplitPie(p, box, group, first);
		return;
	}
	const earlier = p.chart.earlierLayout && !p.placed;
	const furthest = Math.max(0, ...rings.flatMap((item) => [item.explosion ?? 0, ...(item.points ?? []).slice(0, 4000).map((point) => point.explosion ?? 0)]));
	const view = group.type === 'pie' ? group.view3d : undefined;
	const tilt = ((view?.elevation ?? 90) * Math.PI) / 180;
	const squash = view ? Math.max(0.1, Math.abs(Math.sin(tilt))) : 1;
	const depth = view ? (earlier ? 0.2875 : 0.25) * Math.cos(tilt) * Math.min(3, (view.height ?? 100) / 100) : 0;
	const spread = 1 + furthest / 100;
	const radius = Math.max(2, earlier ? pieSize(box, squash + depth / 2) / 2 / spread : Math.min(box.w / 2 / spread, box.h / (2 * squash * spread + depth)) * labelShare(p, first));
	const disc: Disc = { x: box.x + box.w / 2, y: box.y + box.h / 2 - (radius * depth) / 2, outer: radius, inner: 0, squash, thick: radius * depth, room: box.w };
	p.plot = { x: disc.x - radius, y: disc.y - radius * squash, w: radius * 2, h: radius * (2 * squash + depth) };
	// Slices that are pulled out stay inside the plot area, and a 3-D pie does not fill its own.
	const [across, up] = view ? [box.w / 2, box.h / 2] : [radius * spread, radius * spread];
	if (earlier) drawBack(p);
	else p.area(p.chart.plotArea, { x: box.x + box.w / 2 - across, y: box.y + box.h / 2 - up, w: across * 2, h: up * 2 });
	const hole = group.type === 'doughnut' ? Math.max(0.1, Math.min(0.9, (group.holeSize || 50) / 100)) : 0;
	const start = ((group.firstSliceAngle ?? view?.rotation ?? 0) * Math.PI) / 180;
	p.data(() => rings.forEach((item, ring) => {
		const slices = slicesOf(item.numbers, start);
		const own = hole ? { ...disc, inner: radius * (hole + ((1 - hole) * ring) / rings.length), outer: radius * (hole + ((1 - hole) * (ring + 1)) / rings.length) } : disc;
		drawSlices(p, item, group, slices, own);
	}));
}

function slicesOf(numbers: readonly (number | undefined)[], start: number): Slice[] {
	const total = numbers.reduce<number>((sum, value) => sum + Math.abs(value ?? 0), 0);
	let from = start;
	return numbers.flatMap((value, point): Slice[] => {
		const share = total ? Math.abs(value ?? 0) / total : 0;
		if (!share) return [];
		const slice = { point, from, sweep: share * TURN, share };
		from += slice.sweep;
		return [slice];
	});
}
/** With labels that may lie outside, Excel makes a pie so much smaller. */
const LABELLED = 0.866;
const labelShare = (p: ChartPainter, series: Drawn): number =>
	!p.placed && p.groupOf(series).type !== 'doughnut' && series.numbers.some((_, i) => outside(p.labelsOf(series, i)?.position)) ? LABELLED : 1;
const outside = (position: XlsLabelPosition | undefined): boolean => position !== undefined && ['auto', 'bestFit', 'outsideEnd', 'custom'].includes(position);
const rim = ({ squash }: Disc, x: number, y: number, r: number, angle: number): Point => [x + Math.sin(angle) * r, y - Math.cos(angle) * r * squash];
function arc(disc: Disc, x: number, y: number, r: number, from: number, sweep: number): Point[] {
	const steps = Math.max(2, Math.ceil(sweep / 0.06));
	return Array.from({ length: steps + 1 }, (_, i) => rim(disc, x, y, r, from + (sweep * i) / steps));
}
function drawSlices(p: ChartPainter, series: Drawn, group: XlsChartGroup, slices: readonly Slice[], disc: Disc): void {
	const { canvas } = p;
	const centres = new Map<Slice, Point>();
	for (const slice of slices) {
		const explosion = slice.point < 0 ? 0 : (series.formats.get(slice.point)?.explosion ?? series.explosion ?? 0);
		const away = (Math.min(400, explosion) / 100) * disc.outer;
		centres.set(slice, rim(disc, disc.x, disc.y, away, slice.from + slice.sweep / 2));
	}
	// Slices at the back of a 3-D pie come first.
	const order = disc.thick ? [...slices].sort((a, b) => Math.cos(b.from + b.sweep / 2) - Math.cos(a.from + a.sweep / 2)) : slices;
	const whole: Frame = { x: disc.x - disc.outer, y: disc.y - disc.outer * disc.squash, w: disc.outer * 2, h: disc.outer * 2 * disc.squash };
	const color = (slice: Slice): Fill | undefined => p.pointFill(series, slice.point < 0 ? series.numbers.length : slice.point, group.varyColors);
	// Slices that touch hide the faces between them.
	const apart = [...centres.values()].some(([x, y]) => x !== disc.x || y !== disc.y);
	const flank = (slice: Slice): void => drawRim(p, disc, centres.get(slice)!, slice, color(slice), p.edge(series, slice.point), apart, p.effectsOf(series, slice.point));
	// Graph leaves the tops of its pies as they are.
	const lit = disc.thick > 0 && !p.source.graph;
	if (lit)
		for (const slice of order) {
			const [x, y] = centres.get(slice)!;
			const foot = arc(disc, x, y + disc.thick, disc.outer, slice.from, slice.sweep);
			drawFloorShadow(canvas, apart ? [[x, y + disc.thick], ...foot] : foot, p.effectsOf(series, slice.point), disc.squash);
		}
	if (disc.thick && !apart) for (const slice of order) flank(slice);
	for (const slice of order) {
		const [x, y] = centres.get(slice)!;
		if (disc.thick && apart) flank(slice);
		const effects = p.effectsOf(series, slice.point);
		const fill = color(slice);
		const bevel = lit && fill && !isWire(effects) ? pieEdge(disc, effects) : undefined;
		const edge = arc(disc, x, y, disc.outer - (bevel?.inwards ?? 0), slice.from, slice.sweep);
		const full = slice.sweep > TURN * 0.9999;
		const points = disc.inner ? [...edge, ...arc(disc, x, y, disc.inner, slice.from, slice.sweep).reverse()] : full ? edge : [[x, y] as Point, ...edge];
		if (bevel) drawPieBevel(p, disc, [x, y], slice, fill!, effects!, bevel);
		canvas.polygon(points, lit && fill ? bodyFill(fill, effects, bodySurface(effects?.material, PIE_LAMP), [0, levelOf(disc), disc.squash]) : fill, lit && isWire(effects) ? { rgb: '000000', width: 0.75 } : p.edge(series, slice.point), apart ? undefined : whole);
		if (slice.point < 0) {
			// The points of the second plot share one label.
			const labels = series.labels;
			if (labels && !labels.hidden) {
				const [at, side] = labelPlace(disc, slice, [x, y], labels.position);
				const lines = [...(labels.category ? ['Other'] : []), ...(labels.percentage || labels.value ? [p.source.format(slice.share, '0%')] : [])];
				if (lines.length) p.note(lines, at, side, p.look(labels.font));
			}
			continue;
		}
		const labels = p.labelsOf(series, slice.point);
		if (!labels) continue;
		let { position } = labels;
		const { place } = labels;
		const facts = { share: slice.share };
		if (!place && (position === 'bestFit' || position === 'auto')) {
			// A label lies inside its slice when it fits there.
			const look = p.look(labels.font);
			const lines = p.labelLines(series, slice.point, labels, facts);
			const [w, h] = [Math.max(...lines.map((line) => p.textWidth(line, look))), lines.length * heightOf(look)];
			const reach = Math.hypot(w, h) / 2;
			if (!disc.inner && disc.outer > reach * 4 && slice.sweep * (disc.outer - reach * 2) * 0.9 > Math.min(Math.hypot(w, h), w + h)) {
				p.label(series, slice.point, rim(disc, x, y, disc.outer - Math.max(h, reach) * 0.93, slice.from + slice.sweep / 2), 'center', facts);
				continue;
			}
			position = 'outsideEnd';
		}
		if (place?.of === 'pie') {
			const angle = slice.from + slice.sweep / 2 + (place.x * Math.PI) / 180;
			p.label(series, slice.point, rim(disc, x, y, disc.outer * (1 + place.y) + heightOf(p.look(labels.font)) * 1.2, angle), 'center', facts);
			continue;
		}
		if (place?.from === 'automatic' && !disc.inner) {
			// Labels moved by hand count from a place outside the pie.
			p.label(series, slice.point, rim(disc, x, y, disc.outer + heightOf(p.look(labels.font)) * 1.55, slice.from + slice.sweep / 2), 'center', facts);
			continue;
		}
		const [at, side] = labelPlace(disc, slice, [x, y], position);
		p.label(series, slice.point, at, side, facts);
	}
}
/** Visible side of a slice of a 3-D pie: the cut faces and the front of the rim. */
function drawRim(p: ChartPainter, disc: Disc, [x, y]: Point, { from, sweep }: Slice, fill: Fill | undefined, edge: Stroke | undefined, apart: boolean, effects?: XlsChartEffects): void {
	if (fill === undefined) return;
	if (!p.source.graph) {
		drawLitRim(p, disc, [x, y], { from, sweep }, fill, isWire(effects) ? { rgb: '000000', width: 0.75 } : edge, apart, effects);
		return;
	}
	const dark = darker(fill, 0.5);
	const down = ([a, b]: Point): Point => [a, b + disc.thick];
	for (const angle of apart ? [from, from + sweep] : []) {
		const at = rim(disc, x, y, disc.outer, angle);
		p.canvas.polygon([[x, y], at, down(at), down([x, y])], dark, edge);
	}
	const steps = Math.max(2, Math.ceil(sweep / 0.06));
	let front: Point[] = [];
	const flush = (): void => {
		if (front.length > 1) p.canvas.polygon([...front, ...front.map(down).reverse()], dark, edge);
		front = [];
	};
	for (let i = 0; i <= steps; i++) {
		const angle = from + (sweep * i) / steps;
		if (Math.cos(angle) < 0.02) front.push(rim(disc, x, y, disc.outer, angle));
		else flush();
	}
	flush();
}
/** Share of an upright length that is seen. */
const levelOf = ({ squash }: Disc): number => Math.sqrt(Math.max(0, 1 - squash ** 2));
/** Edge of a bevel around a 3-D pie. A bevel as wide as the plot area would be as wide as its scene. */
const pieEdge = (disc: Disc, effects: XlsChartEffects | undefined): Edge | undefined => edgeOf(effects?.bevel, disc.outer / 2, disc.thick / Math.max(0.05, levelOf(disc)), (disc.outer / disc.room) * 0.92);
/** The same with Excel's light, which comes from the left and turns darker around the rim. */
function drawLitRim(p: ChartPainter, disc: Disc, [x, y]: Point, { from, sweep }: Pick<Slice, 'from' | 'sweep'>, fill: Fill, edge: Stroke | undefined, apart: boolean, effects: XlsChartEffects | undefined): void {
	const down = ([a, b]: Point): Point => [a, b + disc.thick];
	const surface = bodySurface(effects?.material, PIE_LAMP);
	const tone = (angle: number): Fill | undefined => bodyFill(fill, effects, surface, rimWay(disc, angle));
	const bevel = isWire(effects) ? undefined : pieEdge(disc, effects);
	const under = (bevel?.down ?? 0) * levelOf(disc);
	if (apart)
		for (const [angle, normal] of [[from, from - Math.PI / 2], [from + sweep, from + sweep + Math.PI / 2]] as const) {
			// Faces that look away are hidden by the slice itself.
			if (Math.cos(normal) > 0) continue;
			const at = rim(disc, x, y, disc.outer, angle);
			// Excel lights the cut faces as if they looked the other way.
			const [right, up, towards] = rimWay(disc, normal);
			const lit: Direction = [-right, -up, -towards];
			const upper = bevel ? pieProfile(disc, bevel).map(({ r, drop }): Point => rim(disc, x, y + drop, r, angle)) : [at];
			p.canvas.polygon([[x, y], ...upper, down(at), down([x, y])], bodyFill(fill, effects, surface, lit), edge);
		}
	const steps = Math.max(2, Math.ceil(sweep / 0.06));
	let front: Point[] = [];
	const sides: Parameters<typeof p.canvas.faces>[0][number][] = [];
	const flush = (): void => {
		p.canvas.faces(sides.splice(0));
		if (edge && front.length > 1) p.canvas.polygon([...front, ...front.map(down).reverse()], undefined, edge);
		front = [];
	};
	for (let i = 0; i <= steps; i++) {
		const angle = from + (sweep * i) / steps;
		if (Math.cos(angle) >= 0.02) {
			flush();
			continue;
		}
		const at = rim(disc, x, y, disc.outer, angle);
		const last = front.at(-1);
		const lower = ([a, b]: Point): Point => [a, b + under];
		if (last) sides.push({ points: [lower(last), lower(at), down(at), down(last)], fill: tone(angle - sweep / steps / 2) });
		front.push(at);
	}
	flush();
}
/** Direction of the rim at an angle, bent up by the bevel. */
function rimWay(disc: Disc, angle: number, flat = 1, up = 0): Direction {
	const [level, forth] = [levelOf(disc), -Math.cos(angle) * flat];
	return [Math.sin(angle) * flat, up * level - forth * disc.squash, forth * level + up * disc.squash];
}
/** The bevel from the top to the rim: distance from the middle, how far below the top, and its direction. */
function pieProfile(disc: Disc, { inwards, down }: Edge): { r: number; drop: number; flat: number; up: number }[] {
	const steps = Math.max(3, Math.min(8, Math.round(Math.sqrt(Math.max(inwards, down)) * 1.5)));
	return Array.from({ length: steps + 1 }, (_, i) => {
		const angle = (1 - i / steps) * (Math.PI / 2);
		const [flat, up] = [Math.cos(angle) / inwards, Math.sin(angle) / down];
		const length = Math.hypot(flat, up);
		return { r: disc.outer - inwards * (1 - Math.cos(angle)), drop: down * (1 - Math.sin(angle)) * levelOf(disc), flat: flat / length, up: up / length };
	});
}
/** The rounded edge between the top and the rim of a slice. */
function drawPieBevel(p: ChartPainter, disc: Disc, [x, y]: Point, { from, sweep }: Slice, fill: Fill, effects: XlsChartEffects, bevel: Edge): void {
	const surface = bodySurface(effects.material, PIE_LAMP);
	const profile = pieProfile(disc, bevel);
	const steps = Math.max(2, Math.ceil(sweep / 0.1));
	const parts: Parameters<typeof p.canvas.faces>[0][number][] = [];
	for (let ring = 0; ring + 1 < profile.length; ring++) {
		const [inner, outer] = [profile[ring]!, profile[ring + 1]!];
		for (let i = 0; i < steps; i++) {
			const [a, b] = [from + (sweep * i) / steps, from + (sweep * (i + 1)) / steps];
			const way = rimWay(disc, (a + b) / 2, (inner.flat + outer.flat) / 2, (inner.up + outer.up) / 2);
			if (way[2] <= 0) continue;
			const own = bodyFill(fill, effects, surface, way);
			const at = ({ r, drop }: typeof inner, angle: number): Point => rim(disc, x, y + drop, r, angle);
			parts.push({ points: [at(inner, a), at(inner, b), at(outer, b), at(outer, a)], fill: own });
		}
	}
	p.canvas.faces(parts);
}
function labelPlace(disc: Disc, { from, sweep }: Slice, [x, y]: Point, position: XlsLabelPosition): [Point, Side] {
	const middle = from + sweep / 2;
	if (disc.inner) return [rim(disc, x, y, (disc.inner + disc.outer) / 2, middle), 'center'];
	if (!outside(position)) return [rim(disc, x, y, disc.outer * (position === 'insideEnd' ? 0.8 : 0.55), middle), 'center'];
	const [sin, cos] = [Math.sin(middle), Math.cos(middle)];
	const at = rim(disc, x, y, disc.outer, middle);
	const lower: Point = cos < 0 ? [at[0], at[1] + disc.thick] : at;
	return [lower, sin > 0.35 ? 'right' : sin < -0.35 ? 'left' : cos > 0 ? 'above' : 'below'];
}

/** Which points the second plot shows. */
export function secondPlot({ split }: XlsChartGroup, numbers: readonly (number | undefined)[]): Set<number> {
	const total = numbers.reduce<number>((sum, value) => sum + Math.abs(value ?? 0), 0);
	const all = numbers.map((_, i) => i);
	const last = (count: number): number[] => (count > 0 ? all.slice(-count) : []);
	const { by, amount = 0, points = [] } = split ?? { by: 'auto' };
	const chosen =
		by === 'auto'
			? last(Math.ceil(numbers.length / 3))
			: by === 'position'
				? last(amount)
				: by === 'custom'
					? all.filter((i) => points.includes(i))
					: all.filter((i) => Math.abs(numbers[i] ?? 0) < (by === 'percent' ? (total * amount) / 100 : amount));
	return new Set(chosen);
}
function drawSplitPie(p: ChartPainter, box: Box, group: XlsChartGroup, series: Drawn): void {
	const second = secondPlot(group, series.numbers);
	const size = Math.max(0.05, Math.min(2, (group.secondSize ?? 75) / 100));
	const gap = Math.max(0, Math.min(5, (group.gap ?? 100) / 100));
	const bar = group.type === 'barOfPie';
	const wide = bar ? size : size * 2;
	const radius = Math.max(2, Math.min(box.w / (2 + gap + wide), box.h / 2 / Math.max(1, size)) * labelShare(p, series));
	const x = box.x + (box.w - radius * (2 + gap + wide)) / 2 + radius;
	const y = box.y + box.h / 2;
	p.plot = { x: x - radius, y: y - radius, w: radius * (2 + gap + wide), h: radius * 2 };
	p.area(p.chart.plotArea, p.chart.earlierLayout && !p.placed ? p.plot : box);
	const total = series.numbers.reduce<number>((sum, value) => sum + Math.abs(value ?? 0), 0);
	if (!total) return;
	const own = (i: number): number => Math.abs(series.numbers[i] ?? 0);
	const other = [...second].reduce((sum, i) => sum + own(i), 0);
	// The combined slice faces the second plot.
	const half = (other / total) * Math.PI;
	let from = Math.PI / 2 + half;
	const slices: Slice[] = [];
	series.numbers.forEach((_, point) => {
		const share = own(point) / total;
		if (!share || second.has(point)) return;
		slices.push({ point, from, sweep: share * TURN, share });
		from += share * TURN;
	});
	if (other) slices.push({ point: -1, from: Math.PI / 2 - half, sweep: half * 2, share: other / total });
	const main: Disc = { x, y, outer: radius, inner: 0, squash: 1, thick: 0, room: box.w };
	const small = radius * size;
	const left = x + radius * (1 + gap);
	const line = other ? group.seriesLines && p.stroke(group.seriesLines.line, THIN) : undefined;
	if (line)
		for (const way of [-1, 1]) {
			const start = rim(main, x, y, radius, Math.PI / 2 + Math.min(half, Math.PI / 2) * way);
			p.canvas.polyline([start, [bar ? left : left + small, y + small * way]], line);
		}
	p.data(() => {
		drawSlices(p, series, group, slices, main);
		if (other) drawSecond();
	});
	function drawSecond(): void {
		if (!bar) {
			const parts = slicesOf(series.numbers.map((value, i) => (second.has(i) ? value : undefined)), Math.PI / 2 + half);
			// Graph and Excel turn both plots alike. Percentages stay those of the whole.
			drawSlices(p, series, group, parts.map((slice) => ({ ...slice, share: own(slice.point) / total })), { ...main, x: left + small, outer: small });
			return;
		}
		let top = y - small;
		for (const i of second) {
			const height = (own(i) / other) * small * 2;
			if (!height) continue;
			p.canvas.rect(left, top, small, height, p.pointFill(series, i, group.varyColors), p.edge(series, i));
			const away = outside(p.labelsOf(series, i)?.position);
			p.label(series, i, [left + (away ? small : small / 2), top + height / 2], away ? 'right' : 'center', { share: own(i) / total });
			top += height;
		}
	}
}

/** Draw all radar groups on one web. */
export function drawRadar(p: ChartPainter, room: Box, series: readonly Drawn[]): void {
	const inner = p.chart.plotArea.place?.inner ? p.placed : undefined;
	const box = inner ?? p.placed ?? room;
	const { canvas } = p;
	const { axes, groups } = p.chart;
	const look = p.look(axes.category?.labelFont);
	const size = heightOf(look);
	const count = Math.max(3, series.reduce((most, item) => Math.max(most, item.numbers.length), 0));
	const named = groups.some((group) => (group.type === 'radar' || group.type === 'filledRadar') && group.categoryLabels !== false);
	const names = named && series[0] ? Array.from({ length: Math.min(count, 360) }, (_, i) => p.category(series[0]!, i)) : [];
	const earlier = p.chart.earlierLayout && !inner ? radarSize(box, look, names) : undefined;
	const radius = Math.max(5, earlier ? earlier.size / 2 : Math.min(box.w, box.h) / 2 - (named && !inner ? size * 0.75 + (p.placed ? PLACED_GAP : 0) : 0));
	const middle = p.frame.x + p.frame.w / 2;
	// Beside a legend on the left Excel moves the web of the earlier layout until its names would fit on the right in one line, but not past the middle. Microsoft Graph does not.
	const right = look.counted ? names : names.filter((_, i) => Math.sin((i / count) * TURN) > 0.2);
	const beside = right.map((text) => (look.counted ? pixelWidth(text, look) / PIXELS : p.textWidth(text, look)));
	const pushed = p.chart.earlierLayout && !look.graph && !p.placed && box.x + box.w / 2 > middle + 1 ? Math.max(middle, p.frame.x + p.frame.w - Math.max(0, ...beside) - (look.counted ? 9.5 : 7) - radius) : Infinity;
	const [cx, cy] = [Math.min(box.x + box.w / 2, pushed), box.y + box.h / 2 + (earlier?.low ?? 0)];
	p.plot = { x: cx - radius, y: cy - radius, w: radius * 2, h: radius * 2 };
	drawBack(p);
	const axis = axes.value;
	const [low, high] = reachOf(series.flatMap((item) => item.numbers));
	const scale = new Scale(niceScale(...(p.chart.earlierLayout ? [Math.min(low, 0), Math.max(high, 0)] as const : [low, high] as const), axis, { room: radius, spacing: heightOf(p.look(axis?.labelFont)) * (p.chart.earlierLayout ? 1.1 : 1.03), exact: true, bare: !p.chart.earlierLayout }), axis);
	const at = (index: number, share: number): Point => {
		const angle = (index / count) * TURN;
		return [cx + Math.sin(angle) * share * radius, cy - Math.cos(angle) * share * radius];
	};
	const ring = (share: number): Point[] => Array.from({ length: count }, (_, i) => at(i, share));
	const grid = p.stroke(axis?.majorGridlineFormat, HAIRLINE);
	if (axis?.majorGridlines !== false) for (const tick of scale.ticks()) canvas.polygon(ring(scale.at(tick)), undefined, grid);
	const spokes = p.stroke(axis?.lineFormat, HAIRLINE);
	for (let i = 0; i < count; i++) {
		if (spokes && axis?.line !== false) {
			canvas.polyline([[cx, cy], at(i, 1)], spokes);
			// Excel draws only the minor marks of a radar, on each spoke; outside is against the clock.
			if (axis && axis.minorTicks !== 'none' && i < 360) {
				const [right, down] = [Math.cos((i / count) * TURN) * 2, Math.sin((i / count) * TURN) * 2];
				const [inside, outside] = [axis.minorTicks === 'outside' ? 0 : 1, axis.minorTicks === 'inside' ? 0 : 1];
				for (const tick of scale.ticks(scale.minorStep)) {
					const [x, y] = at(i, scale.at(tick));
					canvas.polyline([[x - right * outside, y - down * outside], [x + right * inside, y + down * inside]], spokes);
				}
			}
		}
		if (!named || !series[0] || i >= 360) continue;
		const side = Math.sin((i / count) * TURN);
		// The names stand next to the web, above and below it by their height.
		const [away, lift] = p.chart.earlierLayout ? [2, 0.61] : [4, 0.5];
		const [rimX, rimY] = at(i, 1 + away / radius);
		const [x, y] = [rimX, rimY - (Math.abs(side) < 0.2 ? Math.sign(Math.cos((i / count) * TURN)) * size * lift : 0)];
		const align = side > 0.2 ? 'left' : side < -0.2 ? 'right' : 'center';
		if (!p.chart.earlierLayout) {
			canvas.text(p.clip(p.category(series[0], i), box.w / 3, look), x, y + look.size * 0.35, { ...look, align });
			continue;
		}
		const lines = webLabel(p.category(series[0], i), box.w, radius * 2, look);
		const half = Math.max(...lines.map((line) => p.textWidth(line, look))) / 2;
		const rise = (lines.length - 1) / 2;
		lines.forEach((line, n) => canvas.text(line, x + (align === 'left' ? half : align === 'right' ? -half : 0), y + look.size * 0.35 + (n - rise - (align === 'center' ? Math.sign(Math.cos((i / count) * TURN)) * rise : 0)) * size, { ...look, align: 'center' }));
	}
	p.data(() => series.forEach((item) => {
		// Lines run over missing points only when the chart bridges them.
		const zero = p.chart.emptyCells === 'zero' ? 0 : undefined;
		const points = Array.from({ length: count }, (_, i): Point | undefined => {
			const value = item.numbers[i] ?? zero;
			return value === undefined ? undefined : at(i, scale.at(value));
		});
		const known = points.filter((point): point is Point => point !== undefined);
		if (p.groupOf(item).type === 'filledRadar') canvas.polygon(points.map((point) => point ?? [cx, cy]), p.pointFill(item, -1, false), p.edge(item));
		else {
			const stroke = p.lineOf(item);
			if (stroke && known.length === count) canvas.polyline([...known, known[0]!], stroke);
			else if (stroke)
				points.forEach((point, i) => {
					const next = points[(i + 1) % count];
					if (point && next) canvas.polyline([point, next], stroke);
				});
			points.forEach((point, i) => point && p.marker(item, item.formats.get(i)?.marker ?? item.marker, point[0], point[1], item.formats.get(i)?.markerEffects));
		}
		points.forEach((point, i) => {
			if (!point) return;
			const position = p.labelsOf(item, i)?.position;
			p.label(item, i, point, position === undefined || position === 'auto' ? 'above' : sideOf(position));
		});
	}));

	if (axis && axis.labels !== 'none') {
		const own = p.look(axis.labelFont);
		for (const tick of scale.ticks()) canvas.text(p.number(tick, axis, false, series[0]), cx - (p.chart.earlierLayout ? 11 : 8.8), cy - scale.at(tick) * radius + own.size * 0.35, { ...own, align: 'right' });
	}
}
