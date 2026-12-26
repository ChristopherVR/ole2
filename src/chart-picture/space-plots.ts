/**
 * Three-dimensional columns, bars, lines and areas, and surfaces, seen in
 * perspective or with right-angled axes.
 *
 * @module chart-picture/space-plots
 */

import type { XlsChartGroup, XlsChartView3d } from '../legacy-excel-chart-read.js';
import { niceScale, Scale } from './axis-scale.js';
import type { Fill, Point } from './emf-canvas.js';
import { heightOf, labelBase, labelGap, labelRoom, titleHeight, type TextLook } from './layout.js';
import { darker, plain } from './paint.js';
import { GRID, MAX_POINTS, THIN, type Box, type ChartPainter, type Side } from './painter.js';
import { reachOf, stackSeries } from './plot-area.js';

/** Shares of the width, height and depth of the scene, each from 0 to 1. */
type Place = readonly [x: number, y: number, z: number];
const DEFAULT_VIEW: XlsChartView3d = { rotation: 20, elevation: 15, perspective: 30, depth: 100, gapDepth: 150 };
const MAX_CELLS = 2500;
const MAX_BANDS = 20;

/** Whether a group is drawn as a scene. */
export const isSpatial = ({ type, view3d }: XlsChartGroup): boolean => type === 'surface' || (view3d !== undefined && ['column', 'bar', 'line', 'area'].includes(type));

/** Share of the plot area that the scene may fill, in width and height. */
const FILLED = { across: 0.971, up: 0.973, oblique: 0.99 };
/** Turns, tilts and projects the scene as Excel does, whose pictures these rules were fitted to. */
class View {
	readonly #turn: (place: Place) => [number, number, number];
	readonly #project: (place: Place) => Point;

	/** `size` is the width, height and depth of the scene in any unit. */
	constructor(view: XlsChartView3d, size: readonly [number, number, number], box: Box) {
		const [w, h, d] = size;
		const [rotation, elevation] = [(view.rotation * Math.PI) / 180, (view.elevation * Math.PI) / 180];
		const [sin, cos] = [Math.sin(rotation), Math.cos(rotation)];
		const [up, flat] = [Math.sin(elevation), Math.cos(elevation)];
		// Right-angled axes show the front undistorted and shift what lies behind it.
		const oblique = view.perspective === undefined && cos > 0;
		this.#turn = ([sx, sy, sz]) => {
			const [x, y, z] = [(sx - 0.5) * w, (sy - 0.5) * h, (sz - 0.5) * d];
			if (oblique) return [x + z * sin, y + z * up, z - x * sin - y * up];
			const back = z * cos - x * sin;
			return [x * cos + z * sin, y * flat + back * up, back * flat - y * up];
		};
		const corners = [0, 1].flatMap((x) => [0, 1].flatMap((y) => [0, 1].map((z) => this.#turn([x, y, z]))));
		const [cx, cy] = [box.x + box.w / 2, box.y + box.h / 2];
		if (view.perspective === undefined) {
			const [left, right] = reachOf(corners.map(([x]) => x));
			const [bottom, top] = reachOf(corners.map(([, y]) => y));
			const k = FILLED.oblique * Math.min(box.w / Math.max(1e-9, right - left), box.h / Math.max(1e-9, top - bottom));
			this.#project = (place) => {
				const [x, y] = this.#turn(place);
				return [cx + (x - (left + right) / 2) * k, cy - (y - (bottom + top) / 2) * k];
			};
			return;
		}
		// The angle of view over the height of the plot area is half the number the file states.
		const focus = box.h / 2 / Math.tan((Math.max(1, Math.min(200, view.perspective)) * Math.PI) / 720);
		const nearest = Math.min(...corners.map(([, , z]) => z));
		/** How much of the plot area the scene fills from a distance, with the eye in front of its middle. */
		const look = (distance: number): { full: number; x: number; y: number } => {
			let [x, y] = [0, 0];
			let full = 0;
			for (let i = 0; i < 12; i++) {
				const [left, right] = reachOf(corners.map(([a, , z]) => (a - x) / (z + distance)));
				const [bottom, top] = reachOf(corners.map(([, b, z]) => (b - y) / (z + distance)));
				x += ((left + right) / 2) * distance;
				y += ((bottom + top) / 2) * distance;
				full = Math.max(((right - left) * focus) / (box.w * FILLED.across), ((top - bottom) * focus) / (box.h * FILLED.up));
			}
			return { full, x, y };
		};
		let [close, far] = [-nearest + 1e-3, -nearest + 1000 * Math.hypot(w, h, d)];
		for (let i = 0; i < 60; i++) {
			const middle = (close + far) / 2;
			if (look(middle).full > 1) close = middle;
			else far = middle;
		}
		const { x: ex, y: ey } = look(far);
		this.#project = (place) => {
			const [x, y, z] = this.#turn(place);
			const k = focus / (z + far);
			return [cx + (x - ex) * k, cy - (y - ey) * k];
		};
	}
	at(place: Place): Point {
		return this.#project(place);
	}
	/** Distance from the viewer; larger is further away. */
	depth(place: Place): number {
		return this.#turn(place)[2];
	}
	/** Shade of a face of a convex body around `centre`, or undefined when it faces away. */
	shade(face: readonly Place[], centre: Place): number | undefined {
		const normal = [0, 0, 0];
		let area = 0;
		const flat = face.map((place) => this.at(place));
		face.forEach((a, i) => {
			const j = (i + 1) % face.length;
			const b = face[j]!;
			normal[0]! += (a[1] - b[1]) * (a[2] + b[2]);
			normal[1]! += (a[2] - b[2]) * (a[0] + b[0]);
			normal[2]! += (a[0] - b[0]) * (a[1] + b[1]);
			area += flat[i]![0] * flat[j]![1] - flat[j]![0] * flat[i]![1];
		});
		const middle = [0, 1, 2].map((axis) => face.reduce((sum, place) => sum + place[axis]!, 0) / face.length - centre[axis]!);
		// Depth grows away from the viewer, and heights grow downwards in the picture.
		if (Math.sign(dot(normal, middle)) * area <= 0) return undefined;
		const length = dot(normal, normal) || 1;
		return (SHADE.side * normal[0]! ** 2 + SHADE.top * normal[1]! ** 2 + SHADE.front * normal[2]! ** 2) / length;
	}
}
/** Brightness of the faces of a body. */
const SHADE = { side: 0.7, top: 0.85, front: 1 };
const dot = (a: readonly number[], b: readonly number[]): number => a[0]! * b[0]! + a[1]! * b[1]! + a[2]! * b[2]!;

/** Limits of the colours of a surface chart, from the lowest up. */
export function surfaceBands(p: ChartPainter): { scale: Scale; limits: number[] } {
	const axis = p.chart.axes.value;
	const scale = new Scale(niceScale(...reachOf(p.series.flatMap((series) => series.numbers)), axis, { room: p.height * 0.6, spacing: heightOf(p.look(axis?.labelFont)) * 1.1, exact: true }), axis);
	let limits = [...scale.ticks()];
	while (limits.length > MAX_BANDS + 1) limits = limits.filter((_, i) => i % 2 === 0);
	if (limits.at(-1)! < scale.max) limits.push(scale.max);
	return { scale, limits };
}
/** Colour of a part of a surface: the file keeps it as the format of a point. */
export const bandFill = (p: ChartPainter, band: number): string => {
	const fill = p.fill(p.series[0]?.formats.get(band)?.fill, undefined);
	return fill ? plain(fill) : p.auto(band, false);
};
export const bandNames = (p: ChartPainter): string[] => {
	const { limits } = surfaceBands(p);
	const text = (value: number): string => p.number(value, p.chart.axes.value, false);
	return limits.slice(1).map((limit, i) => `${text(limits[i]!)}-${text(limit)}`);
};

/** Draw a 3-D chart or a surface into `box`. */
export function drawSpace(p: ChartPainter, outer: Box, group: XlsChartGroup): void {
	const { canvas, chart, series, size } = p;
	const { axes } = chart;
	const view = group.view3d ?? DEFAULT_VIEW;
	const { type, grouping } = group;
	const bars = type === 'column' || type === 'bar';
	const flat = type === 'bar';
	const surface = type === 'surface';
	const members = series.slice(0, 254);
	const count = Math.max(1, Math.min(MAX_POINTS, members.reduce((most, item) => Math.max(most, item.numbers.length), 0)));
	const behind = surface || type === 'line' || (grouping === 'standard' && !flat && (type === 'area' || !view.clustered));
	const rows = behind ? Math.max(1, members.length) : 1;
	const stacked = stackSeries(members, grouping);
	const percent = grouping === 'percent';
	const bands = surface ? surfaceBands(p) : undefined;
	const [low, high] = reachOf(stacked.flatMap(({ to }) => to));
	const scale = bands?.scale ?? new Scale(niceScale(low, high, axes.value, { room: flat ? outer.w : outer.h * 0.7, spacing: heightOf(p.look(axes.value?.labelFont)) * (flat ? 2.2 : 1.1), exact: true }), axes.value);

	// Columns stand in the middle of their categories.
	const between = !surface && !(axes.category?.betweenCategories === false || (type === 'area' && axes.category?.betweenCategories !== true));
	const wide = Math.max(1, between ? count : count - 1);
	const gap = Math.max(0, group.gap ?? 150) / 100;
	const lanes = behind || grouping !== 'standard' ? 1 : members.length;
	const thick = 1 / (lanes + gap);
	const box: Box = { ...outer };
	const valueText = (tick: number): string => p.number(tick, axes.value, percent);
	const valueLook = p.look(axes.value?.labelFont);
	const categoryLook = p.look(axes.category?.labelFont);
	const seriesLook = p.look(axes.series?.labelFont);
	const names = Array.from({ length: count }, (_, i) => (members[0] ? p.category(members[0], i) : ''));
	const shown = (axis: { labels: string } | undefined): boolean => axis !== undefined && axis.labels !== 'none';
	const widest = (texts: readonly string[], look: TextLook): number => texts.reduce((most, text) => Math.max(most, p.textWidth(text, look)), 0);
	const ticks = [...scale.ticks()];
	const [upright, level] = flat ? [names, axes.category] : [ticks.map(valueText), axes.value];
	const titles = [
		{ title: flat ? axes.category : axes.value, vertical: true },
		{ title: flat ? axes.value : axes.category, vertical: false },
	];
	const [sideTitle, baseTitle] = titles.map(({ title }) => (title?.title?.text ? { text: title.title.text.replace(/\s+/g, ' '), look: p.look(title.titleFont, true) } : undefined));
	// The scene and its labels get the room that a flat chart would give its plot area and labels.
	const left = shown(level) ? labelRoom(flat ? categoryLook : valueLook, { width: Math.min(outer.w * 0.35, widest(upright, flat ? categoryLook : valueLook)) }, sideTitle !== undefined) : 0;
	const right = behind && shown(axes.series) ? Math.min(outer.w * 0.25, widest(members.map((item) => item.title), seriesLook)) + 1.7 : flat ? p.textWidth(valueText(scale.max), valueLook) / 2 : 0;
	const bottom = shown(flat ? axes.value : axes.category) ? labelRoom(flat ? valueLook : categoryLook, { lines: 1 }, baseTitle !== undefined) : 0;
	const sideRoom = sideTitle ? titleHeight(sideTitle.look) : 0;
	const depthTitle = behind && axes.series?.title?.text;
	box.x += left + sideRoom;
	box.w -= left + right + sideRoom;
	box.h -= bottom + (baseTitle ? titleHeight(baseTitle.look) : 0);
	const manual = chart.plotArea.place;
	if (manual?.width && manual.height) Object.assign(box, { x: p.frame.x + manual.x * p.frame.w, y: p.frame.y + manual.y * p.frame.h, w: manual.width * p.frame.w, h: manual.height * p.frame.h });
	if (box.w < 5 || box.h < 5) return;
	p.plot = { ...box };
	// Height and depth of the scene in relation to its width; one that is not set follows the plot area.
	const base = behind ? Math.max(1, Math.floor(surface ? (count + rows - 2) / 2 : (count + rows) / 2)) / count : 1;
	const tall = Math.max(0.02, Math.min(50, base * (view.height === undefined ? box.h / box.w : view.height / 100)));
	const deep = Math.max(0.01, Math.min(50, (((behind ? rows : bars ? thick * (1 + view.gapDepth / 100) : 1) / count) * view.depth) / 100));
	// Bars lie: their categories take the place of the values, and their height is always that of the plot area.
	const high3d = (box.h / box.w) * 0.963;
	const scene = new View(view, flat ? [1, high3d, deep * high3d] : [1, tall, deep], box);
	/** A place from its position along the categories, the values and the depth. */
	const place = (along: number, up: number, z: number): Place => {
		const own = axes.category?.reversed ? 1 - along : along;
		return flat ? [up, own, z] : [own, up, z];
	};
	const share = (i: number): number => (between ? (i + 0.5) / count : count > 1 ? i / (count - 1) : 0.5);
	const row = (r: number): number => (axes.series?.reversed ? rows - 1 - r : r);
	const polygon = (places: readonly Place[], fill: Fill | undefined, edge = true): void =>
		canvas.polygon(places.map((item) => scene.at(item)), fill, edge ? THIN : undefined);
	const line = (from: Place, to: Place, stroke = GRID): void => canvas.polyline([scene.at(from), scene.at(to)], stroke);
	const further = (a: Place, b: Place): number => (scene.depth(a) > scene.depth(b) ? 1 : 0);
	const backX = further([1, 0.5, 0.5], [0, 0.5, 0.5]);
	const backZ = further([0.5, 0.5, 1], [0.5, 0.5, 0]);
	const near = 1 - backZ;

	// --- walls, floor and grid lines ---
	const wall = p.fill(chart.walls?.fill, undefined);
	const border = p.stroke(chart.walls?.line, GRID);
	const quad = (places: readonly Place[], fill: Fill | undefined, stroke = border): void => canvas.polygon(places.map((item) => scene.at(item)), fill, stroke);
	quad([[backX, 0, 0], [backX, 1, 0], [backX, 1, 1], [backX, 0, 1]], wall);
	quad([[0, 0, backZ], [1, 0, backZ], [1, 1, backZ], [0, 1, backZ]], wall);
	if (view.elevation >= 0) quad([[0, 0, 0], [1, 0, 0], [1, 0, 1], [0, 0, 1]], p.fill(chart.floor?.fill, undefined), p.stroke(chart.floor?.line, GRID));
	const values = p.stroke(axes.value?.majorGridlineFormat, GRID);
	if (axes.value?.majorGridlines && values)
		for (const tick of ticks) {
			const at = scale.at(tick);
			if (flat) {
				line([at, 0, backZ], [at, 1, backZ], values);
				line([at, 0, 0], [at, 0, 1], values);
			} else {
				line([0, at, backZ], [1, at, backZ], values);
				line([backX, at, 0], [backX, at, 1], values);
			}
		}
	const categories = p.stroke(axes.category?.majorGridlineFormat, GRID);
	if (axes.category?.majorGridlines && categories)
		for (let i = 0; i <= wide; i++) {
			const at = i / wide;
			if (flat) line([0, at, backZ], [1, at, backZ], categories);
			else {
				line([at, 0, backZ], [at, 1, backZ], categories);
				line([at, 0, 0], [at, 0, 1], categories);
			}
		}

	// --- data ---
	if (bands) drawSurface();
	else if (bars) drawBars();
	else drawRows();

	// --- labels ---
	const edges = ([[0, 0], [1, 0], [0, 1], [1, 1]] as const).map(([x, z]) => ({ x, z, foot: scene.at([x, 0, z]), head: scene.at([x, 1, z]) }));
	const outside = edges.reduce((best, item) => (item.foot[0] < best.foot[0] - 0.01 ? item : best));
	const room = Math.abs(outside.foot[1] - outside.head[1]);
	const side = (text: string, up: number, look: TextLook): void => {
		const [x, y] = scene.at([outside.x, up, outside.z]);
		canvas.text(p.clip(text, outer.w * 0.35, look), x - labelGap(look), y + look.size * 0.35, { ...look, align: 'right' });
	};
	const below = (text: string, x: number, look: TextLook, space: number): void => {
		const [px, py] = scene.at([x, 0, near]);
		canvas.text(p.clip(text, space, look), px, py + labelBase(look), { ...look, align: 'center' });
	};
	const length = Math.hypot(scene.at([1, 0, near])[0] - scene.at([0, 0, near])[0], scene.at([1, 0, near])[1] - scene.at([0, 0, near])[1]);
	if (shown(axes.value)) {
		// Seen from above, the height of the scene is gone and its scale with it.
		if (flat) for (const tick of ticks) below(valueText(tick), scale.at(tick), valueLook, outer.w);
		else if (room > ticks.length * size * 0.6) for (const tick of ticks) side(valueText(tick), scale.at(tick), valueLook);
	}
	if (shown(axes.category)) {
		const slot = (flat ? room : length) / wide;
		const need = flat ? size * 1.1 : Math.min(widest(names, categoryLook) + size * 0.5, slot * 4);
		const every = Math.max(axes.category!.labelInterval || 1, Math.ceil(need / Math.max(0.1, slot) - 0.35));
		names.forEach((name, i) => {
			if (i % every) return;
			const at = axes.category!.reversed ? 1 - share(i) : share(i);
			if (flat) side(name, at, categoryLook);
			else below(name, at, categoryLook, slot * every);
		});
	}
	if (behind && shown(axes.series)) {
		const [a, b] = [scene.at([0, 0, 0.5]), scene.at([1, 0, 0.5])];
		const x = a[0] > b[0] ? 0 : 1;
		const [from, to] = [scene.at([x, 0, 0]), scene.at([x, 0, 1])];
		const slot = Math.abs(from[1] - to[1]) / rows;
		const every = Math.max(1, Math.min(rows, Math.ceil((size * 1.1) / Math.max(0.1, slot) - 0.35)));
		members.forEach((item, r) => {
			if (r % every) return;
			const [px, py] = scene.at([x, 0, surface && rows > 1 ? row(r) / (rows - 1) : (row(r) + 0.5) / rows]);
			canvas.text(p.clip(item.title, Math.max(right, outer.w * 0.25), seriesLook), px + labelGap(seriesLook), py + seriesLook.size * 0.3, seriesLook);
		});
	}
	if (sideTitle) canvas.text(p.clip(sideTitle.text, outer.h, sideTitle.look), outer.x + sideTitle.look.size * 1.05, box.y + box.h / 2, { ...sideTitle.look, align: 'center', vertical: true });
	if (baseTitle) canvas.text(p.clip(baseTitle.text, outer.w, baseTitle.look), box.x + box.w / 2, outer.y + outer.h - baseTitle.look.size * 0.2, { ...baseTitle.look, align: 'center' });
	if (depthTitle) {
		const look = p.look(axes.series!.titleFont, true);
		canvas.text(p.clip(depthTitle.replace(/\s+/g, ' '), outer.w * 0.4, look), outer.x + outer.w, outer.y + outer.h - look.size * 0.2, { ...look, align: 'right' });
	}

	function drawBars(): void {
		const solids: { key: number; next: number; draw: () => void }[] = [];
		const vary = group.varyColors && members.length === 1;
		const top = Math.max(0, high);
		const under = Math.min(0, low);
		const totals = Array.from({ length: count }, (_, i) => reachOf([0, ...stacked.map(({ to }) => to[i])]));
		const slotZ = 1 / rows;
		const halfZ = slotZ / 2 / (1 + view.gapDepth / 100);
		const pile = grouping !== 'standard';
		stacked.forEach(({ series: item, from, to }, s) => {
			to.forEach((end, i) => {
				if (end === undefined || i >= count) return;
				const start = pile ? from[i]! : 0;
				const lane = lanes > 1 ? (s - (lanes - 1) / 2) * thick : 0;
				const cx = share(i) + lane / count;
				const cz = behind ? (row(s) + 0.5) * slotZ : 0.5;
				const half = thick / 2 / count;
				const shape = item.shape ?? 'box';
				const round = shape === 'cylinder' || shape === 'cone' || shape === 'coneToMax';
				const [least, most] = totals[i]!;
				// Where a cone or pyramid comes to its point.
				const tip = shape.endsWith('ToMax') ? (end < 0 ? under : top) : shape === 'cone' || shape === 'pyramid' ? (pile ? (end < 0 ? least : most) : end) : undefined;
				const radius = (value: number): number => (tip ? Math.max(0, 1 - value / tip) : 1);
				const corners = round
					? Array.from({ length: 16 }, (_, k): [number, number] => [Math.cos((k * Math.PI) / 8), Math.sin((k * Math.PI) / 8)])
					: ([[-1, -1], [1, -1], [1, 1], [-1, 1]] as [number, number][]);
				const [v0, v1] = [scale.at(start), scale.at(end)];
				const ring = (up: number, r: number): Place[] => corners.map(([a, b]) => place(cx + a * half * r, up, cz + b * halfZ * r));
				const [lower, upper] = [ring(v0, radius(start)), ring(v1, radius(end))];
				const centre = place(cx, (v0 + v1) / 2, cz);
				const fill = p.pointFill(item, i, vary);
				const edge = p.edge(item, i);
				const draw = (): void => {
					const faces = [lower, upper, ...corners.map((_, k) => [lower[k]!, lower[(k + 1) % corners.length]!, upper[(k + 1) % corners.length]!, upper[k]!])];
					faces.forEach((face, k) => {
						const shade = v0 === v1 ? (k === 1 ? 1 : undefined) : scene.shade(face, centre);
						if (shade === undefined) return;
						// The sides of a round body have no edges between them.
						const own = fill && darker(fill, shade);
						canvas.polygon(face.map((item) => scene.at(item)), own, round && k > 1 ? (own ? { rgb: plain(own), width: 0.25 } : undefined) : edge);
					});
				};
				solids.push({ key: Math.round(scene.depth(place(cx, 0.5, cz)) * 1e6), next: scene.depth(centre), draw });
				const at = scene.at(place(cx, pile ? (v0 + v1) / 2 : v1, cz));
				const way: Side = pile ? 'center' : flat ? (end < 0 ? 'left' : 'right') : end < 0 ? 'below' : 'above';
				p.label(item, i, at, way);
			});
		});
		solids.sort((a, b) => b.key - a.key || b.next - a.next);
		for (const { draw } of solids) draw();
	}
	/** Ribbons and areas: one series behind the other, or stacked areas of the full depth. */
	function drawRows(): void {
		const slotZ = 1 / rows;
		const halfZ = slotZ / 2 / (1 + (view.gapDepth || 0) / 100);
		const ordered = stacked.map((entry, r) => ({ ...entry, z: behind ? (row(r) + 0.5) * slotZ : 0.5 }));
		if (behind) ordered.sort((a, b) => scene.depth([0.5, 0.5, b.z]) - scene.depth([0.5, 0.5, a.z]));
		const forward = scene.depth(place(1, 0.5, 0.5)) < scene.depth(place(0, 0.5, 0.5));
		for (const { series: item, from, to, z } of ordered) {
			const [z0, z1] = [z - halfZ, z + halfZ];
			const [front, back] = near ? [z1, z0] : [z0, z1];
			const fill = p.pointFill(item, -1, false);
			const edge = p.edge(item);
			const dark = fill && darker(fill, SHADE.top);
			const at = (i: number, value: number, depth: number): Place => place(share(i), scale.at(value), depth);
			const area = type === 'area';
			const start = (i: number): number => (grouping === 'standard' ? scale.crossing : from[i]!);
			const last = to.length - 1;
			const face = (places: readonly Place[], own: Fill | undefined): void => canvas.polygon(places.map((entry) => scene.at(entry)), own, edge);
			if (area && last > 0)
				for (const i of [0, last]) {
					const end = to[i] ?? start(i);
					face([at(i, start(i), front), at(i, end, front), at(i, end, back), at(i, start(i), back)], fill && darker(fill, SHADE.side));
				}
			const steps = Array.from({ length: Math.max(0, last) }, (_, i) => (forward ? i : last - 1 - i));
			for (const i of steps) {
				const [a, b] = [to[i] ?? (area ? start(i) : undefined), to[i + 1] ?? (area ? start(i + 1) : undefined)];
				if (a === undefined || b === undefined) continue;
				face([at(i, a, front), at(i + 1, b, front), at(i + 1, b, back), at(i, a, back)], area ? dark : fill);
			}
			if (area) face([...to.map((end, i) => at(i, end ?? start(i), front)), ...to.map((_, i) => at(i, start(i), front)).reverse()], fill);
			const drop = group.dropLines && p.stroke(group.dropLines.line, THIN);
			to.forEach((end, i) => {
				if (end === undefined) return;
				if (drop) line(at(i, end, z), at(i, scale.crossing, z), drop);
				p.label(item, i, scene.at(at(i, area ? (end + start(i)) / 2 : end, area ? front : z)), area ? 'center' : 'above');
			});
		}
	}
	/** Squares between neighbouring points, cut where they pass from one colour to the next. */
	function drawSurface(): void {
		const { limits } = bands!;
		const step = Math.max(1, Math.ceil(Math.sqrt(((count - 1) * (rows - 1)) / MAX_CELLS)));
		const stops = (n: number): number[] => {
			const out: number[] = [];
			for (let i = 0; i < n - 1; i += step) out.push(i);
			return [...out, n - 1];
		};
		const [xs, zs] = [stops(count), stops(rows)];
		const heightAt = (r: number, i: number): number => Math.max(scale.min, Math.min(scale.max, members[r]?.numbers[i] ?? (scale.min > 0 ? scale.min : Math.min(0, scale.max))));
		type Corner = readonly [place: Place, value: number];
		const corner = (r: number, i: number): Corner => {
			const value = heightAt(r, i);
			return [place(share(i), scale.at(value), rows > 1 ? row(r) / (rows - 1) : 0.5), value];
		};
		const cut = (points: readonly Corner[], limit: number, above: boolean): Corner[] =>
			points.flatMap((a, k): Corner[] => {
				const b = points[(k + 1) % points.length]!;
				const inside = (value: number): boolean => (above ? value >= limit : value <= limit);
				const out: Corner[] = inside(a[1]) ? [a] : [];
				if (inside(a[1]) === inside(b[1]) || a[1] === limit || b[1] === limit) return out;
				const t = (limit - a[1]) / (b[1] - a[1]);
				return [...out, [[0, 1, 2].map((n) => a[0][n]! + (b[0][n]! - a[0][n]!) * t) as unknown as Place, limit]];
			});
		const cells: { key: number; corners: Corner[] }[] = [];
		for (let n = 0; n + 1 < zs.length; n++)
			for (let m = 0; m + 1 < xs.length; m++) {
				const corners = [corner(zs[n]!, xs[m]!), corner(zs[n]!, xs[m + 1]!), corner(zs[n + 1]!, xs[m + 1]!), corner(zs[n + 1]!, xs[m]!)];
				const [a, , c] = corners;
				cells.push({ corners, key: scene.depth([(a![0][0] + c![0][0]) / 2, 0.5, (a![0][2] + c![0][2]) / 2]) });
			}
		cells.sort((a, b) => b.key - a.key);
		for (const { corners } of cells) {
			if (!group.wireframe) {
				const mean = corners.reduce((sum, [, value]) => sum + value, 0) / 4;
				const middle = [0, 1, 2].map((n) => corners.reduce((sum, [at]) => sum + at[n]!, 0) / 4) as unknown as Place;
				corners.forEach((a, k) => {
					const triangle: Corner[] = [a, corners[(k + 1) % 4]!, [middle, mean]];
					const [least, most] = reachOf(triangle.map(([, value]) => value));
					limits.slice(1).forEach((limit, band) => {
						const start = limits[band]!;
						if (most < start || least > limit || (least === most && least === start && band > 0)) return;
						const part = cut(cut(triangle, start, true), limit, false);
						if (part.length > 2) polygon(part.map(([at]) => at), bandFill(p, band), false);
					});
				});
			}
			canvas.polygon(corners.map(([at]) => scene.at(at)), undefined, group.wireframe ? { rgb: p.auto(0, true), width: 0.75 } : THIN);
		}
	}
}
