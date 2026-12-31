/**
 * Three-dimensional columns, bars, lines and areas, and surfaces, seen in
 * perspective or with right-angled axes.
 *
 * @module chart-picture/space-plots
 */

import type { XlsChartEffects } from '../legacy-excel-chart-effects.js';
import type { XlsChartAxis, XlsChartGroup, XlsChartView3d } from '../legacy-excel-chart-read.js';
import { niceScale, Scale } from './axis-scale.js';
import type { Fill, Point, Stroke } from './emf-canvas.js';
import { spaceNames } from './bar-names.js';
import { axisTitleRoom, lastRoom, fitLines, levelNames, levelRoom as rowRoom, plainRoom, sideNames, shareWidth, sideRoom as besideRoom, valueSpacing, without, type EarlierNames, type Room, type SideNames } from './earlier-layout.js';
import { heightOf, labelBase, labelGap, labelRoom, titleHeight, type TextLook } from './layout.js';
import { bodyFill, bodyMesh, direction, drawFloorShadow, edgeOf, isWire, type Direction } from './bodies.js';
import { bodySurface } from './lighting.js';
import { frontNames } from './point-names.js';
import { boundsOf, colorsOf, darker, hexOf, isStyled, plain, shaded } from './paint.js';
import { HAIRLINE, MAX_POINTS, THIN, type Box, type ChartPainter, type Side } from './painter.js';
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
	readonly #size: readonly [number, number, number];
	/** Sines and cosines of rotation and elevation. */
	readonly #angles: readonly [sin: number, cos: number, up: number, flat: number];
	/** Where the viewer is in the scene, or the direction to a viewer who is far away. */
	readonly #eye: { at: readonly number[]; far: boolean };

	/** `size` is the width, height and depth of the scene in any unit. */
	constructor(view: XlsChartView3d, size: readonly [number, number, number], box: Box) {
		this.#size = size;
		const [w, h, d] = size;
		const [rotation, elevation] = [(view.rotation * Math.PI) / 180, (view.elevation * Math.PI) / 180];
		const [sin, cos] = [Math.sin(rotation), Math.cos(rotation)];
		const [up, flat] = [Math.sin(elevation), Math.cos(elevation)];
		this.#angles = [sin, cos, up, flat];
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
			this.#eye = { at: oblique ? [sin, up, -1] : [sin * flat, up, -cos * flat], far: true };
			const k = FILLED.oblique * Math.min(box.w / Math.max(1e-9, right - left), box.h / Math.max(1e-9, top - bottom));
			this.#project = (place) => {
				const [x, y] = this.#turn(place);
				return [cx + (x - (left + right) / 2) * k, cy - (y - (bottom + top) / 2) * k];
			};
			return;
		}
		// The angle of view over the height of the plot area is half the number the file states.
		const focus = box.h / 2 / Math.tan((Math.max(1, Math.min(200, view.perspective)) * Math.PI) / 720);
		/** Where the eye stands so that two sides of its view touch the scene, and how far away. */
		const touch = (side: 0 | 1, slope: number): readonly [place: number, distance: number] => {
			const [most, least] = [1, -1].map((sign) => Math.max(...corners.map((corner) => sign * corner[side] - slope * corner[2]))) as [number, number];
			return [(most - least) / 2, (most + least) / 2 / slope];
		};
		const [ex, across] = touch(0, (box.w * FILLED.across) / 2 / focus);
		const [ey, upwards] = touch(1, (box.h * FILLED.up) / 2 / focus);
		const far = Math.max(across, upwards);
		// The way of `#turn` back from the place of the eye.
		const back = ey * up - far * flat;
		this.#eye = { at: [ex * cos - back * sin, ey * flat + far * up, ex * sin + back * cos], far: false };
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
	/** Where a face looks: to the right, up and towards the viewer. */
	normal(face: readonly Place[]): Direction {
		const sum = [0, 0, 0];
		const turned = face.map((place) => this.#turn(place));
		turned.forEach((a, i) => {
			const b = turned[(i + 1) % turned.length]!;
			sum[0]! += (a[1] - b[1]) * (a[2] + b[2]);
			sum[1]! += (a[2] - b[2]) * (a[0] + b[0]);
			sum[2]! += (a[0] - b[0]) * (a[1] + b[1]);
		});
		const length = (Math.hypot(...sum) || 1) * (sum[2]! > 0 ? -1 : 1);
		return [sum[0]! / length, sum[1]! / length, -sum[2]! / length];
	}
	/** Brightness of a sheet that is seen from both sides, such as a part of a surface. */
	light(face: readonly Place[]): number {
		const [w, h, d] = this.#size;
		const [a, b, c] = face.map(([x, y, z]) => [x * w, y * h, z * d]);
		const [u, v] = [b!.map((value, i) => value - a![i]!), c!.map((value, i) => value - a![i]!)];
		const n = [u[1]! * v[2]! - u[2]! * v[1]!, u[2]! * v[0]! - u[0]! * v[2]!, u[0]! * v[1]! - u[1]! * v[0]!];
		const flat = face.map((place) => this.at(place));
		const area = flat.reduce((sum, p, i) => sum + p[0] * flat[(i + 1) % flat.length]![1] - flat[(i + 1) % flat.length]![0] * p[1], 0);
		// Turned towards the viewer, and lit from the front, the right and above.
		const k = (area > 0 ? 1 : -1) / (Math.hypot(...n) || 1);
		return n[1]! * k < 0 ? DARKEST : DARKEST + Math.max(0, dot(n, LIGHT) * k);
	}
	/** Direction of a face of a convex body away from its `centre`, in the scene. */
	outwards(face: readonly Place[], centre: Place): Direction {
		const [w, h, d] = this.#size;
		const sum = [0, 0, 0];
		const own = face.map(([x, y, z]) => [x * w, y * h, z * d] as const);
		own.forEach((a, i) => {
			const b = own[(i + 1) % own.length]!;
			sum[0]! += (a[1] - b[1]) * (a[2] + b[2]);
			sum[1]! += (a[2] - b[2]) * (a[0] + b[0]);
			sum[2]! += (a[0] - b[0]) * (a[1] + b[1]);
		});
		const middle = [0, 1, 2].map((axis) => (face.reduce((all, place) => all + place[axis]!, 0) / face.length - centre[axis]!) * this.#size[axis]!);
		return direction(dot(sum, middle) < 0 ? sum.map((part) => -part) : sum);
	}
	/** Whether a face that looks into a direction of the scene is seen. */
	sees(place: Place, normal: Direction): boolean {
		const { at, far } = this.#eye;
		return dot(normal, far ? at : at.map((part, axis) => part - (place[axis]! - 0.5) * this.#size[axis]!)) > 1e-9;
	}
	/** A direction of the scene in the picture: to the right, up and towards the viewer. */
	facing([x, y, z]: Direction): Direction {
		const [sin, cos, up, flat] = this.#angles;
		const back = z * cos - x * sin;
		return [x * cos + z * sin, y * flat + back * up, y * up - back * flat];
	}
	/** The direction to the lamp in the picture. It stands before the front or the back, whichever is seen, on the side that is seen. */
	get lamp(): Direction {
		const [sin, cos] = this.#angles;
		const front = cos < 0 ? -1 : 1;
		return this.facing([(Math.abs(sin) < 1e-9 ? front : Math.sign(sin)) * LAMP.side, LAMP.top, -front * LAMP.front]);
	}
	/** Size of the scene along its axes. */
	get size(): readonly [number, number, number] {
		return this.#size;
	}
}
const LAMP = { side: 0.325, top: 0.5, front: 0.8 };
/** Edges of the material that shows nothing else. */
const WIRE: Stroke = { rgb: '000000', width: 0.75 };
/** What Excel's surfaces look like, measured on faces of 15 directions: right to about a tenth. */
const DARKEST = 0.4;
const LIGHT = [0.565, 0.289, -0.586];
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

/** Least distance of the values below 3-D bars in sizes of their text. It gives Excel's steps for about six bars out of seven. */
const BAR_SPACING = 3.95;

/** Draw a 3-D chart or a surface into `box`. `length` is that of its value axis, if it is known from a first try. */
export function drawSpace(p: ChartPainter, outer: Box, group: XlsChartGroup, length?: number): void {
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
	const scale = bands?.scale ?? new Scale(niceScale(low, high, axes.value, { room: length ?? (flat ? outer.w : outer.h * 0.7), spacing: chart.earlierLayout ? valueSpacing(p.look(axes.value?.labelFont), flat, flat && !percent ? p.number(high, axes.value, false) : '') * (flat ? 0.95 : 1.3) : flat ? Math.max(p.look(axes.value?.labelFont).size * BAR_SPACING, p.textWidth(p.number(high, axes.value, percent), p.look(axes.value?.labelFont)) * 1.15) : heightOf(p.look(axes.value?.labelFont)) * 1.25, exact: true }), axes.value);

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
	// Which way the scene is turned: the axis along the front has its labels below, the other one at its side.
	const angle = (view.rotation * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)].map((value) => Math.round(value * 1e9)) as [number, number];
	const front = flat || (chart.earlierLayout ? Math.abs(cos) > Math.abs(sin) : Math.abs(cos) >= Math.abs(sin));
	// Excel turns the axes of columns at every half quarter. The names stay below the scene until their side rises steeply.
	const turned = !flat && !behind && chart.earlierLayout && (!front || cos < 0);
	const eighth = ((view.rotation % 90) + 90) % 90 < 45;
	const steepness = Math.abs(sin / (cos || 1)) * Math.sin(Math.abs(view.elevation * Math.PI) / 180);
	const level45 = Math.abs(Math.atan2(Math.abs(sin), Math.abs(cos)) * 180) / Math.PI - 45;
	const under = front || (chart.earlierLayout && !behind && steepness < 0.53 - level45 * 0.0056);
	const [nearX, nearZ] = [sin < 0 ? 0 : 1, cos < 0 ? 1 : 0];
	const sideAxis = under ? (behind ? axes.series : undefined) : axes.category;
	/** Direction of the side with those labels. */
	const aside = !under && turned ? (eighth ? 'right' : 'left') : (front ? (nearX ? cos : -cos) : nearZ ? sin : -sin) < 0 ? 'left' : 'right';
	// The values stand at the edge of the scene, at the first category unless that is seen from the front.
	const rise = (cos < 0 ? sin > 0 : sin < 0) ? 1 : 0;
	const heldX = front && !nearZ && !flat ? 1 - nearX : turned ? (cos < 0 === eighth ? 1 : 0) : 0;
	const heldZ = front && !nearZ ? 0 : turned ? (sin < 0 === eighth ? 1 : 0) : rise;
	// The scene and its labels get the room that a flat chart would give its plot area and labels.
	const sideLabels = front ? members.map((item) => item.title) : names;
	const sideLook = front ? seriesLook : categoryLook;
	const sideWidth = !flat && shown(sideAxis) && view.elevation >= 0 ? (turned ? widest(sideLabels.map((text) => fitLines(text, p.frame.w * 0.4, sideLook, 1)[0]!), sideLook) : Math.min(outer.w * 0.25, widest(sideLabels, sideLook))) + (front ? 1.2 : 5.6) : 0;
	const valuesLeft = flat || (heldX - 0.5) * cos + (heldZ - 0.5) * sin < 0;
	// From behind, Excel keeps the room for the values on the left, but draws them on the right.
	const crossed = turned && eighth && (cos < 0 || (cos === 0 && sin > 0));
	const [valueX, valueZ] = crossed ? [cos ? 1 - heldX : heldX, 1 - heldZ] : [heldX, heldZ];
	/** Where the categories stand among the values: at zero, unless their labels belong to the edge. */
	const zero = surface ? 0 : scale.at(scale.crossing);
	const foot = axes.category?.labels === 'nextToAxis' ? zero : 0;
	const levelRoom = flat && foot > 0 && !chart.earlierLayout ? p.textWidth(valueText(scale.min), valueLook) / 2 : shown(level) ? labelRoom(flat ? categoryLook : valueLook, { width: Math.min(outer.w * 0.35, widest(upright, flat ? categoryLook : valueLook)) }, sideTitle !== undefined) : 0;
	const left = valuesLeft ? levelRoom : aside === 'left' ? sideWidth : 0;
	const right = flat ? p.textWidth(valueText(scale.max), valueLook) / 2 : aside === 'right' ? sideWidth : valuesLeft ? 0 : levelRoom;
	const bottom = !flat && foot > 0 && !chart.earlierLayout ? 0 : shown(flat ? axes.value : axes.category) ? labelRoom(flat ? valueLook : categoryLook, { lines: 1 }, baseTitle !== undefined) : 0;
	const sideRoom = sideTitle ? titleHeight(sideTitle.look) : 0;
	const depthTitle = behind && axes.series?.title?.text;
	box.x += left + sideRoom;
	box.w -= left + right + sideRoom;
	box.h -= bottom + (baseTitle ? titleHeight(baseTitle.look) : 0);
	// Charts that Excel lays out with its earlier rules start at the edge of the chart, its title and its legend.
	let beneath: EarlierNames | undefined;
	let besides: SideNames | undefined;
	let spread: ReturnType<typeof spaceNames> | undefined;
	// Every name is also what the file states where Excel leaves names out by itself.
	const interval = axes.category?.labelInterval && axes.category.labelInterval > 1 ? axes.category.labelInterval : undefined;
	if (chart.earlierLayout) {
		const titled = (title: typeof sideTitle): number => (title ? axisTitleRoom(title.look) : 0);
		const room: Room = { left: plainRoom, right: plainRoom, top: plainRoom, bottom: plainRoom };
		if (flat) {
			if (shown(axes.category)) {
				const slot = (outer.h - plainRoom - rowRoom(valueLook, 1) + 6) / count;
				spread = categoryLook.counted && spaceNames(names, categoryLook, slot, outer, interval);
				besides = spread ?? sideNames(names, categoryLook, slot, categoryLook.graph ? p.frame : outer, axes.category?.labelInterval);
				// Names that stand inside the scene count as well if a title stands beside them.
				if (!foot || sideTitle) room.left = spread?.side ?? besideRoom(besides.width) - 5;
			}
			if (shown(axes.value)) {
				room.bottom = rowRoom(valueLook, 1) - 6;
				const half = shareWidth(p.textWidth(valueText(scale.max), valueLook), valueLook, percent) / 2;
				// The last value reaches over the end of its axis, unless the depth of the scene stands behind it already.
				const behindIt = ((outer.h - plainRoom - room.bottom) / count) * thick * (1 + view.gapDepth / 100) * (view.depth / 100) * Math.max(0, Math.sin(angle));
				room.right = Math.max(plainRoom + 1.5, valueLook.counted ? half + 13.2 - behindIt * 0.655 + outer.h * 0.009 - outer.w * 0.0027 : half + 0.7);
				if (valueLook.counted) room.bottom += 1.5;
				if (foot && spread) {
					// The lowest value reaches over the other end. Names beside bars that are all negative stand at the right.
					room.left = Math.max(room.left, p.textWidth(valueText(scale.min), valueLook) / 2 + 6);
					if (foot >= 1) room.right = Math.max(room.right, spread.side);
				}
			}
		} else {
			if (shown(axes.value)) room[valuesLeft ? 'left' : 'right'] = besideRoom(shareWidth(widest(ticks.map(valueText), valueLook), valueLook, percent)) - 3.5;
			if (aside === 'left' ? !valuesLeft : valuesLeft) room[aside] += sideWidth;
			// On the other side the last name counts as if it were centred, until the scene is seen almost from its side.
			if (turned && !under && level45 < 30) room[valuesLeft ? 'left' : 'right'] = Math.max(room[valuesLeft ? 'left' : 'right'], Math.min(outer.w - sideWidth - 60, sideWidth + 6.5 - 135 / count));
			room.top += categoryLook.counted ? Math.max(0, 8 - (((outer.h - room.top) * 0.8) / count) * 0.104) : 4;
			if (shown(axes.category)) {
				// Excel seems to count on a front of about the height of the scene; its labels never lean.
				const front = outer.h - room.top - rowRoom(categoryLook, 1) - titled(baseTitle);
				beneath = categoryLook.counted ? frontNames(names, categoryLook, wide, { w: outer.w, h: outer.h - titled(baseTitle) }, p.frame.h, interval) : levelNames(names, categoryLook, Math.min(outer.w - room.left - room.right, Math.max(10, front) * 0.8) / wide, between, outer, axes.category?.labelInterval, false, false, true);
				if (under && foot >= 1 && categoryLook.counted) room.top = Math.max(room.top, beneath.room);
				else if (under && (!foot || baseTitle)) room.bottom = beneath.room - 1;
				else if (under && beneath.angle) {
					// Names that hang from the zero line need what they reach past the lower end of the values.
					const [up, forward] = [Math.cos, Math.sin].map((of) => of((view.elevation * Math.PI) / 180)) as [number, number];
					const depth = (foot * up) / (up + Math.abs(forward));
					room.bottom = Math.max(plainRoom, (beneath.room - 9 - depth * (outer.h - room.top)) / Math.max(0.1, 1 - depth));
				}
			}
		}
		room[valuesLeft ? 'left' : 'right'] += titled(sideTitle);
		if (turned && under && sideTitle) room.left = room.right = Math.max(room.left, room.right);
		room.bottom += baseTitle ? titled(baseTitle) - (flat ? 0 : 9.5) : 0;
		if (p.counted) {
			// Names never take all of the chart.
			const [across, up] = [Math.max(0, outer.w * 0.2 - (outer.w - room.left - room.right)), Math.max(0, outer.h * 0.2 - (outer.h - room.top - room.bottom))];
			room[room.left > room.right ? 'left' : 'right'] -= across;
			room[room.top > room.bottom ? 'top' : 'bottom'] -= up;
		}
		Object.assign(box, without(outer, room));
	}
	if (chart.plotArea.place?.inner && p.placed) Object.assign(box, p.placed);
	if (box.w < 5 || box.h < 5) return;
	p.plot = { ...box };
	// Height and depth of the scene in relation to its width; one that is not set follows the plot area.
	const base = behind ? Math.max(1, Math.floor(surface ? (count + rows - 2) / 2 : (count + rows) / 2)) / count : 1;
	const tall = Math.max(0.02, Math.min(50, base * (view.height === undefined ? box.h / box.w : view.height / 100)));
	const deep = Math.max(0.01, Math.min(50, (((behind ? rows : bars ? thick * (1 + view.gapDepth / 100) : 1) / count) * view.depth) / 100));
	// Bars lie: their categories take the place of the values, and their height is always that of the plot area.
	const high3d = (box.h / box.w) * 0.963;
	const scene = new View(view, flat ? [1, high3d, deep * high3d] : [1, tall, deep], box);
	if (!chart.earlierLayout && flat && length === undefined) return drawSpace(p, outer, group, box.w);
	if (chart.earlierLayout && !surface && length === undefined) {
		// The values are counted out along their axis as it stands in the scene.
		const [foot, head] = [0, 1].map((up) => scene.at(flat ? [up, 0, 0] : [valueX, up, valueZ])) as [Point, Point];
		return drawSpace(p, outer, group, Math.max(1, Math.hypot(head[0] - foot[0], head[1] - foot[1])));
	}
	/** A place from its position along the categories, the values and the depth. */
	const place = (along: number, up: number, z: number): Place => {
		const own = axes.category?.reversed ? 1 - along : along;
		return flat ? [up, own, z] : [own, up, z];
	};
	const share = (i: number): number => (between ? (i + 0.5) / count : count > 1 ? i / (count - 1) : 0.5);
	const row = (r: number): number => (axes.series?.reversed ? rows - 1 - r : r);
	const polygon = (places: readonly Place[], fill: Fill | undefined, edge = true): void =>
		canvas.polygon(places.map((item) => scene.at(item)), fill, edge ? THIN : undefined);
	const line = (from: Place, to: Place, stroke = HAIRLINE): void => canvas.polyline([scene.at(from), scene.at(to)], stroke);
	const further = (a: Place, b: Place): number => (scene.depth(a) > scene.depth(b) ? 1 : 0);
	const backX = further([1, 0.5, 0.5], [0, 0.5, 0.5]);
	const backZ = further([0.5, 0.5, 1], [0.5, 0.5, 0]);
	const near = 1 - backZ;

	const around = chart.plotArea.place?.inner ? p.placed : undefined;
	if (!chart.earlierLayout) p.area(chart.plotArea, around ?? { x: outer.x + sideRoom, y: outer.y, w: outer.w - sideRoom, h: outer.h - (baseTitle ? titleHeight(baseTitle.look) : 0) });
	// --- walls, floor and grid lines ---
	const wall = p.fill(chart.walls?.fill, undefined);
	const border = p.stroke(chart.walls?.line, HAIRLINE);
	const quad = (places: readonly Place[], fill: Fill | undefined, stroke = border): void => canvas.polygon(places.map((item) => scene.at(item)), fill, stroke);
	quad([[backX, 0, 0], [backX, 1, 0], [backX, 1, 1], [backX, 0, 1]], wall);
	quad([[0, 0, backZ], [1, 0, backZ], [1, 1, backZ], [0, 1, backZ]], wall);
	if (view.elevation >= 0) quad([[0, 0, 0], [1, 0, 0], [1, 0, 1], [0, 0, 1]], p.fill(chart.floor?.fill, undefined), p.stroke(chart.floor?.line, HAIRLINE));
	const values = p.stroke(axes.value?.majorGridlineFormat, HAIRLINE);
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
	const categories = p.stroke(axes.category?.majorGridlineFormat, HAIRLINE);
	if (axes.category?.majorGridlines && categories)
		for (let i = 0; i <= wide; i++) {
			const at = i / wide;
			if (flat) line([0, at, backZ], [1, at, backZ], categories);
			else {
				line([at, 0, backZ], [at, 1, backZ], categories);
				line([at, 0, 0], [at, 0, 1], categories);
			}
		}

	// Categories that stand among the values have one more line at the back of the scene and one at its edge.
	const own = axes.category?.line ? p.stroke(axes.category.lineFormat, THIN) : undefined;
	if (own && zero > 0 && zero < 1 && view.elevation >= 0)
		for (const [up, z] of [[zero, backZ], [0, near]] as const) line(flat ? [up, 0, z] : [0, up, z], flat ? [up, 1, z] : [1, up, z], own);

	// --- data ---
	if (bands) drawSurface();
	else if (bars) drawBars();
	else drawRows();

	// --- labels ---
	const outside = { x: valueX, z: flat ? near : valueZ };
	const room = Math.abs(scene.at([outside.x, 0, outside.z])[1] - scene.at([outside.x, 1, outside.z])[1]);
	/** An axis with its marks, which are as long as those of a flat chart. */
	const axisLine = (axis: XlsChartAxis | undefined, from: Place, to: Place, marks: readonly number[], way: 'below' | 'left' | 'right'): void => {
		const stroke = axis?.line === false ? undefined : axis && p.stroke(axis.lineFormat, THIN);
		if (!axis || !stroke) return;
		canvas.polyline([scene.at(from), scene.at(to)], stroke);
		const small = axis === axes.value ? [...scale.ticks(scale.minorStep)].map((tick) => scale.at(tick)) : marks.slice(1).map((t, i) => (t + marks[i]!) / 2);
		for (const [t, style, long] of [...small.map((t) => [t, axis.minorTicks, 2] as const), ...marks.map((t) => [t, axis.majorTicks, 3] as const)]) {
			if (style === 'none') continue;
			const at = from.map((value, i) => value + (to[i]! - value) * t) as unknown as Place;
			const foot = scene.at(at);
			const [dx, dy]: Point = way === 'below' ? [0, long] : [way === 'left' ? -long : long, 0];
			const [inner, outer] = [style === 'outside' ? 0 : -1, style === 'inside' ? 0 : 1];
			canvas.polyline([[foot[0] + dx * inner, foot[1] + dy * inner], [foot[0] + dx * outer, foot[1] + dy * outer]], stroke);
		}
	};
	const beside = (text: string, [x, y]: Point, look: TextLook, way: 'left' | 'right', down = 0.35): void => {
		const by = way === 'left' ? -labelGap(look) : labelGap(look);
		canvas.text(p.clip(text, outer.w * 0.35, look), x + by, y + look.size * down, { ...look, align: way === 'left' ? 'right' : 'left' });
	};
	const below = (text: string, [x, y]: Point, look: TextLook, space: number): void =>
		canvas.text(p.clip(text, space, look), x, y + labelBase(look), { ...look, align: 'center' });
	const valueSide = valuesLeft && !crossed ? 'left' : 'right';
	const upwards = (t: number): Place => [outside.x, t, outside.z];
	const spaced = (count: number): number[] => Array.from({ length: count + 1 }, (_, i) => i / count);
	const steps = spaced(between ? count : Math.max(1, count - 1));
	const heights = ticks.map((tick) => scale.at(tick));
	// Seen from above, the height of the scene is gone and its scale with it.
	if (flat || room > ticks.length * size * 0.6) {
		if (flat) axisLine(level, [zero || outside.x, 0, outside.z], [zero || outside.x, 1, outside.z], steps, valueSide);
		else axisLine(level, upwards(0), upwards(1), heights, valueSide);
		if (besides) {
			besides.lines.forEach((lines, i) => {
				if (i % besides!.every) return;
				const [x, y] = scene.at([foot || outside.x, axes.category!.reversed ? 1 - share(i) : share(i), outside.z]);
				const half = Math.max(...lines.map((line) => p.textWidth(line, categoryLook))) / 2;
				lines.forEach((line, n) => canvas.text(line, x - labelGap(categoryLook) - half, y + categoryLook.size * 0.35 + (n - (lines.length - 1) / 2) * heightOf(categoryLook), { ...categoryLook, align: 'center' }));
			});
		} else if (flat && shown(axes.category)) {
			const every = Math.max(axes.category!.labelInterval || 1, Math.ceil((size * 1.1) / Math.max(0.1, room / wide) - 0.35));
			names.forEach((name, i) => {
				if (i % every === 0) beside(name, scene.at([foot || outside.x, axes.category!.reversed ? 1 - share(i) : share(i), outside.z]), categoryLook, 'left');
			});
		} else if (!flat && shown(axes.value)) for (const tick of ticks) beside(valueText(tick), scene.at(upwards(scale.at(tick))), valueLook, valueSide);
	}
	if (flat) {
		axisLine(axes.value, [0, 0, near], [1, 0, near], heights, 'below');
		if (shown(axes.value)) for (const tick of ticks) below(valueText(tick), scene.at([scale.at(tick), 0, near]), valueLook, outer.w);
	} else if (view.elevation >= 0) {
		/** One of the two axes on the floor, with the labels of its parts. */
		const floorAxis = (axis: XlsChartAxis | undefined, to: (t: number) => Place, marks: readonly number[], labels: readonly { text: string; at: number }[], way: 'below' | 'left' | 'right', look: TextLook): void => {
			axisLine(axis, to(0), to(1), marks, way);
			if (!shown(axis) || !labels.length) return;
			if (beneath && axis === axes.category && way === 'below') {
				const { angle, every, lines } = beneath;
				lines.forEach((parts, i) => {
					if (i % every) return;
					const place = to(labels[i]!.at);
					const [x, y] = scene.at([place[0], foot, place[2]]);
					const half = angle ? Math.max(...parts.map((part) => p.textWidth(part, look))) / 2 : 0;
					parts.forEach((part, n) => {
						const next = (n - (angle ? (parts.length - 1) / 2 : 0)) * heightOf(look);
						canvas.text(part, angle ? x + look.size * 0.35 + next : x, y + (angle ? heightOf(look) * 0.5 + half + 4 : labelBase(look) + next + 1), { ...look, align: 'center', vertical: angle > 0 });
					});
				});
				return;
			}
			const [a, b] = [scene.at(to(0)), scene.at(to(1))];
			const slot = (way === 'below' ? Math.hypot(b[0] - a[0], b[1] - a[1]) : Math.abs(b[1] - a[1])) / Math.max(1, marks.length - 1);
			const slope = Math.min(1, Math.abs(b[1] - a[1]) / Math.max(1, Math.abs(b[0] - a[0])));
			const need = way === 'below' ? Math.min(widest(labels.map(({ text }) => text), look) + size * 0.5, slot * 4) : size * 1.1;
			const every = Math.max(1, axis?.labelInterval || 1, Math.min(labels.length, Math.ceil(need / Math.max(0.1, slot) - 0.35)));
			labels.forEach(({ text, at }, i) => {
				if (i % every) return;
				const [across, up, z] = to(at);
				const place = scene.at([across, axis === axes.category ? foot : up, z]);
				// Below a sloping axis, labels keep clear of it.
				if (way === 'below') below(text, [place[0], place[1] + slope * p.textWidth(text, look) * 0.27], look, slot * every);
				else beside(text, place, look, way, front ? 0.3 : 0.45);
			});
		};
		const turnedOver = axes.category?.reversed;
		floorAxis(axes.category, (t) => [t, zero, near], steps, names.map((text, i) => ({ text, at: turnedOver ? 1 - share(i) : share(i) })), under ? 'below' : aside, categoryLook);
		if (behind) floorAxis(axes.series, (t) => [nearX, 0, t], spaced(surface ? Math.max(1, rows - 1) : rows), members.map(({ title: text }, r) => ({ text, at: surface && rows > 1 ? row(r) / (rows - 1) : (row(r) + 0.5) / rows })), front ? aside : 'below', seriesLook);
	}
	if (sideTitle) {
		// Excel puts it beside a square scene, whatever room there is.
		const labels = shown(axes.value) ? widest(ticks.map(valueText), valueLook) : 0;
		const square = box.x + box.w / 2 - Math.min(box.w / 2, box.h / 2 + 6) - labels - sideTitle.look.size * 1.3;
		const x = !chart.earlierLayout ? outer.x + sideTitle.look.size * 1.05 : Math.max(outer.x + plainRoom + 2.5, flat ? 0 : square) + sideTitle.look.size * 0.94;
		canvas.text(p.clip(sideTitle.text, outer.h, sideTitle.look), x, box.y + box.h / 2, { ...sideTitle.look, align: 'center', vertical: true });
	}
	if (baseTitle) canvas.text(p.clip(baseTitle.text, outer.w, baseTitle.look), box.x + box.w / 2, outer.y + outer.h - (chart.earlierLayout ? plainRoom + 2.8 : 0) - baseTitle.look.size * (chart.earlierLayout ? 0.44 : 0.2), { ...baseTitle.look, align: 'center' });
	if (depthTitle) {
		const look = p.look(axes.series!.titleFont, true);
		canvas.text(p.clip(depthTitle.replace(/\s+/g, ' '), outer.w * 0.4, look), outer.x + outer.w, outer.y + outer.h - look.size * 0.2, { ...look, align: 'right' });
	}

	function drawBars(): void {
		const shadows: (() => void)[] = [];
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
					? Array.from({ length: 64 }, (_, k): [number, number] => [Math.cos((k * Math.PI) / 32), Math.sin((k * Math.PI) / 32)])
					: ([[-1, -1], [1, -1], [1, 1], [-1, 1]] as [number, number][]);
				const [v0, v1] = [scale.at(start), scale.at(end)];
				const ring = (up: number, r: number): Place[] => corners.map(([a, b]) => place(cx + a * half * r, up, cz + b * halfZ * r));
				const [lower, upper] = [ring(v0, radius(start)), ring(v1, radius(end))];
				const centre = place(cx, (v0 + v1) / 2, cz);
				const fill = p.pointFill(item, i, vary);
				const effects = p.effectsOf(item, i);
				const edge = isWire(effects) ? WIRE : p.edge(item, i);
				const draw = (): void => {
					const faces = [lower, upper, ...corners.map((_, k) => [lower[k]!, lower[(k + 1) % corners.length]!, upper[(k + 1) % corners.length]!, upper[k]!])];
					if (fill && (effects?.bevel ?? effects?.bottomBevel) && !isWire(effects) && !tip && v0 !== v1) {
						rounded([cx, cz], [half, halfZ], [v0, v1], round, end === (end < 0 ? least : most), fill, effects!);
						return;
					}
					const surface = bodySurface(effects?.material, scene.lamp);
					const sides: Parameters<typeof canvas.faces>[0][number][] = [];
					faces.forEach((face, k) => {
						// The sides of a round body have no edges between them.
						const normal = scene.outwards(face, v0 === v1 ? [centre[0], centre[1], centre[2] + 1] : centre);
						if (v0 === v1 ? k !== 1 : !scene.sees(face[0]!, normal)) {
							if (isWire(effects)) canvas.polygon(face.map((place) => scene.at(place)), undefined, WIRE);
							return;
						}
						const own = fill && bodyFill(fill, effects, surface, scene.facing(normal));
						if (round && (k > 1 || !edge)) sides.push({ points: face.map((item) => scene.at(item)), fill: own });
						else canvas.polygon(face.map((item) => scene.at(item)), own, edge);
					});
					canvas.faces(sides);
				};
				if (effects?.shadow && start === 0) {
					const [, up] = scene.normal([[0, 0, 0], [1, 0, 0], [1, 0, 1], [0, 0, 1]]);
					shadows.push(() => drawFloorShadow(canvas, lower.map((place) => scene.at(place)), effects, Math.sqrt(Math.max(0, 1 - up ** 2))));
				}
				solids.push({ key: Math.round(scene.depth(place(cx, 0.5, cz)) * 1e6), next: scene.depth(centre), draw });
				const at = scene.at(place(cx, pile ? (v0 + v1) / 2 : v1, cz));
				const way: Side = pile ? 'center' : flat ? (end < 0 ? 'left' : 'right') : end < 0 ? 'below' : 'above';
				p.label(item, i, at, way);
			});
		});
		solids.sort((a, b) => b.key - a.key || b.next - a.next);
		for (const draw of shadows) draw();
		for (const { draw } of solids) draw();
	}
	/** A column or bar with bevelled edges around the middle of its slot. Inside a stack both ends have the lower bevel. */
	function rounded([cx, cz]: readonly [number, number], half: readonly [number, number], [v0, v1]: readonly [number, number], round: boolean, outermost: boolean, fill: Fill, effects: XlsChartEffects): void {
		const origin = place(0, 0, 0);
		const axes = [place(1, 0, 0), place(0, 1, 0), place(0, 0, 1)].map((other) => {
			const way = scene.size.map((size, i) => (other[i]! - origin[i]!) * size);
			return { length: Math.hypot(...way) || 1, to: direction(way) };
		});
		const [across, along, behind] = axes as [(typeof axes)[0], (typeof axes)[0], (typeof axes)[0]];
		const own: [number, number] = [half[0] * across.length, half[1] * behind.length];
		const [most, long] = [Math.min(...own), Math.abs(v1 - v0) * along.length];
		// Bevels count on a scene that is as wide as the plot area.
		const scale = scene.size[0] / box.w;
		const [top, foot] = [edgeOf(effects.bevel, most, long, scale), edgeOf(effects.bottomBevel, most, long, scale)];
		const last = outermost ? top : foot;
		// Excel puts the upper bevel of a cylinder on its top, or on its left end, also where the values are negative.
		const swapped = round && (flat ? v1 > v0 : v1 < v0);
		const radius = round ? 0 : (top?.down ?? 0);
		const size = Math.max(radius, top?.inwards ?? 0, foot?.inwards ?? 0, foot?.down ?? 0) / scale;
		const mesh = bodyMesh({ half: own, start: v0 * along.length, end: v1 * along.length, round, radius, top: swapped ? foot : last, foot: swapped ? last : foot, steps: Math.max(2, Math.min(8, Math.round(Math.sqrt(size) * 1.3))) });
		const surface = bodySurface(effects.material, scene.lamp);
		const seen = mesh.flatMap(({ points, normal, small }) => {
			const places = points.map(([a, v, b]) => place(cx + a / across.length, v / along.length, cz + b / behind.length));
			const way = direction([0, 1, 2].map((i) => normal[0] * across.to[i]! + normal[1] * along.to[i]! + normal[2] * behind.to[i]!));
			return scene.sees(places[0]!, way) ? [{ points: places.map((item) => scene.at(item)), way: scene.facing(way), small }] : [];
		});
		const whole = boundsOf(seen.flatMap(({ points }) => points));
		const middle = colorsOf(isStyled(fill) ? fill.base : fill, whole);
		const parts = seen.map(({ points, way, small }) => {
			const [x, y] = [0, 1].map((axis) => points.reduce((sum, point) => sum + point[axis]!, 0) / points.length) as [number, number];
			const flat = small ? hexOf(middle([x, y])) : isStyled(fill) ? fill.base : fill;
			return { points, fill: bodyFill(isStyled(fill) ? { base: flat, opacity: fill.opacity } : flat, effects, surface, way) };
		});
		canvas.faces(parts);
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
			const effects = p.effectsOf(item, -1);
			const edge = isWire(effects) ? WIRE : p.edge(item);
			const surface = bodySurface(effects?.material, scene.lamp);
			/** A face that looks away from a place inside. */
			const tinted = (places: readonly Place[], inside: Place): Fill | undefined => fill && bodyFill(fill, effects, surface, scene.facing(scene.outwards(places, inside)));
			const below = (places: readonly Place[]): Place => [places[0]![0], places[0]![1] - 1, places[0]![2]];
			const ribbon = (own: Fill, places: readonly Place[]): Fill | undefined => (isWire(effects) ? undefined : darker(own, scene.light(places)));
			const at = (i: number, value: number, depth: number): Place => place(share(i), scale.at(value), depth);
			const area = type === 'area';
			const start = (i: number): number => (grouping === 'standard' ? scale.crossing : from[i]!);
			const last = to.length - 1;
			// Ribbons seen from their edge are still lines.
			const face = (places: readonly Place[], own: Fill | undefined): void => canvas.polygon(places.map((entry) => scene.at(entry)), own, edge ?? (own && !area ? { rgb: plain(own), width: 0.75 } : undefined));
			if (area && last > 0)
				for (const i of [0, last]) {
					const end = to[i] ?? start(i);
					const cut = [at(i, start(i), front), at(i, end, front), at(i, end, back), at(i, start(i), back)];
					face(cut, tinted(cut, at(i ? 0 : last, start(i), front)));
				}
			const steps = Array.from({ length: Math.max(0, last) }, (_, i) => (forward ? i : last - 1 - i));
			for (const i of steps) {
				const [a, b] = [to[i] ?? (area ? start(i) : undefined), to[i + 1] ?? (area ? start(i + 1) : undefined)];
				if (a === undefined || b === undefined) continue;
				const strip = [at(i, a, front), at(i + 1, b, front), at(i + 1, b, back), at(i, a, back)];
				face(strip, area ? tinted(strip, below(strip)) : fill && ribbon(fill, strip));
			}
			if (area) {
				const sheet = [...to.map((end, i) => at(i, end ?? start(i), front)), ...to.map((_, i) => at(i, start(i), front)).reverse()];
				face(sheet, tinted(sheet, at(0, start(0), back)));
			}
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
		const rim = p.edge(members[0]!, 0);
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
				// Excel folds each cell along the diagonal whose ends lie higher.
				const [a, b, c, d] = corners as [Corner, Corner, Corner, Corner];
				const halves: Corner[][] = a[1] + c[1] > b[1] + d[1] ? [[a, b, c], [a, c, d]] : [[a, b, d], [b, c, d]];
				const deep = (triangle: readonly Corner[]): number => triangle.reduce((sum, [at]) => sum + scene.depth(at), 0);
				halves.sort((one, two) => deep(two) - deep(one));
				halves.forEach((triangle) => {
					const light = scene.light(triangle.map(([at]) => at));
					const [least, most] = reachOf(triangle.map(([, value]) => value));
					limits.slice(1).forEach((limit, band) => {
						const start = limits[band]!;
						if (most < start || least > limit || (least === most && least === start && band > 0)) return;
						const part = cut(cut(triangle, start, true), limit, false);
						if (part.length > 2) {
							const rgb = shaded(bandFill(p, band), light);
							canvas.polygon(part.map(([at]) => scene.at(at)), rgb, { rgb, width: 0.25 });
						}
					});
				});
			}
			canvas.polygon(corners.map(([at]) => scene.at(at)), undefined, group.wireframe ? { rgb: p.auto(0, true), width: 0.75 } : rim);
		}
	}
}
