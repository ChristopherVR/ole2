/**
 * The outline of a freeform shape: vertices and segments of the geometry
 * properties as steps of a path, and back.
 *
 * @module legacy-excel-shape-path
 */
import { art, type ArtNode } from './legacy-excel-drawing.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import { readPath } from './ppt/edit/geometry.js';
import { childOf } from './ppt/edit/record-node.js';
import { getComplexProp, getProp, setComplexProp, setProps } from './ppt/edit/shape-props.js';
import { OA } from './ppt/record-types.js';

/** One step of an outline. A curve is a cubic Bezier: two control points, then its end. */
export type XlsPathStep =
	| { move: readonly [x: number, y: number] }
	| { line: readonly [x: number, y: number] }
	| { curve: readonly [x1: number, y1: number, x2: number, y2: number, x: number, y: number] }
	| { close: true };
/** An outline in a rectangle of `width` by `height`, which is stretched over the shape. */
export interface XlsShapePath {
	width: number;
	height: number;
	steps: XlsPathStep[];
}
export interface XlsShapePathInput {
	/** Default: up to the rightmost point. */
	width?: number;
	/** Default: down to the lowest point. */
	height?: number;
	steps: readonly XlsPathStep[];
}

const GEOMETRY = { left: 320, top: 321, right: 322, bottom: 323, path: 324, vertices: 325, segments: 326, sites: 337, angles: 338, inscribe: 343, siteKind: 344, flags: 383 };
/** Geometry that belongs to another outline: handles, guides and stretch limits. */
const DROPPED = [339, 340, 341, 342];
const DEFAULT_SIZE = 21600;
const NAMED_OUTLINE = 100;
const COMPLEX = 4;
const UNIT = 12700;
const MAX_SIZE = 100_000;
const MAX_STEPS = 4096;
const RECT_SITES = 3;
const CUSTOM_SITES = 2;
const LINE = 0;
const CURVE = 1;
const MOVE = 2;
const CLOSE = 3;
const END = 4;
const ESCAPE = 5;
/** Escapes that describe how a vertex is edited or drawn; they take no points. */
const HINTS = { first: 0x0a, last: 0x14 };

/** Elements of an `IMsoArray` with `size` bytes each, or half of them. */
function elements(data: Uint8Array | undefined, size: number): { count: number; width: number; view: DataView } | undefined {
	if (!data || data.length < 6) return undefined;
	const view = viewOf(data);
	const count = view.getUint16(0, true);
	const stored = view.getUint16(4, true);
	const width = stored === 0xfff0 ? 4 : stored;
	if ((width !== size && !(size === 8 && width === 4)) || 6 + count * width > data.length) return undefined;
	return { count, width, view };
}

/** Whether a shape draws an outline of its own. Excel gives some of them the number of a preset. */
export const isOutline = (node: ArtNode): boolean =>
	[0, NAMED_OUTLINE].includes(childOf(node, OA.FSP)?.instance ?? -1) && getComplexProp(node, GEOMETRY.vertices) !== undefined;
/** The shape with the number the shared geometry reader expects of a freeform. */
export const asFreeform = (node: ArtNode): ArtNode => ({
	...node,
	children: node.children!.map((child) => (child.type === OA.FSP ? { ...child, instance: 0 } : child)),
});

/** The outline of a freeform, with arcs and results of formulas as curves and points; undefined when it cannot be read. */
export function readShapePath(node: ArtNode): XlsShapePath | undefined {
	const plain = readSteps(node);
	if (plain || !isOutline(node)) return plain;
	const size = (from: number, to: number): number =>
		(((getProp(node, to) ?? DEFAULT_SIZE) | 0) - ((getProp(node, from) ?? 0) | 0)) / UNIT;
	const width = size(GEOMETRY.left, GEOMETRY.right);
	const height = size(GEOMETRY.top, GEOMETRY.bottom);
	if (!(width > 0 && height > 0)) return undefined;
	const steps = readPath(asFreeform(node), { x: 0, y: 0, width, height })?.map((step): XlsPathStep => {
		if (step.type === 'close') return { close: true };
		if (step.type === 'curve') return { curve: [step.x1, step.y1, step.x2, step.y2, step.x, step.y] };
		return step.type === 'move' ? { move: [step.x, step.y] } : { line: [step.x, step.y] };
	});
	return steps?.length ? { width: rounded(width), height: rounded(height), steps } : undefined;
}
const rounded = (value: number): number => Math.round(value * 1e5) / 1e5;

/** An outline of points only; undefined when it uses anything else. */
function readSteps(node: ArtNode): XlsShapePath | undefined {
	const points = elements(getComplexProp(node, GEOMETRY.vertices), 8);
	if (!points?.count || points.count > MAX_STEPS * 3) return undefined;
	const left = (getProp(node, GEOMETRY.left) ?? 0) | 0;
	const top = (getProp(node, GEOMETRY.top) ?? 0) | 0;
	const width = ((getProp(node, GEOMETRY.right) ?? DEFAULT_SIZE) | 0) - left;
	const height = ((getProp(node, GEOMETRY.bottom) ?? DEFAULT_SIZE) | 0) - top;
	if (width <= 0 || height <= 0) return undefined;
	const scaled = (value: number): number => rounded(value / UNIT);
	const steps: XlsPathStep[] = [];
	let used = 0;
	let known = true;
	const point = (): [number, number] => {
		if (used >= points.count) {
			known = false;
			return [0, 0];
		}
		const at = 6 + points.width * used++;
		const [x, y] =
			points.width === 4
				? [points.view.getInt16(at, true), points.view.getInt16(at + 2, true)]
				: [points.view.getInt32(at, true), points.view.getInt32(at + 4, true)];
		// These name a formula of the shape instead of a coordinate.
		if (x < -0x7fffff80 || y < -0x7fffff80) known = false;
		return [scaled(x - left), scaled(y - top)];
	};
	const draw = (type: number, count: number): void => {
		for (let i = 0; i < count && known; i++)
			steps.push(type === LINE ? { line: point() } : { curve: [...point(), ...point(), ...point()] });
	};
	const segments = elements(getComplexProp(node, GEOMETRY.segments), 2);
	if (segments?.count) {
		for (let i = 0; i < segments.count && known; i++) {
			const info = segments.view.getUint16(6 + i * 2, true);
			const type = info >> 13;
			if (type === LINE || type === CURVE) draw(type, info & 0x1fff);
			else if (type === MOVE) steps.push({ move: point() });
			else if (type === CLOSE) steps.push({ close: true });
			else if (type === ESCAPE) {
				const escape = (info >> 8) & 0x1f;
				known = escape >= HINTS.first && escape <= HINTS.last;
			} else if (type !== END) known = false;
		}
	} else {
		if (getComplexProp(node, GEOMETRY.segments)?.length) return undefined;
		const path = getProp(node, GEOMETRY.path) ?? 1;
		if (path >= COMPLEX) return undefined;
		steps.push({ move: point() });
		draw(path >> 1, path >> 1 ? Math.floor((points.count - 1) / 3) : points.count - 1);
		if (path & 1) steps.push({ close: true });
	}
	return known ? { width: scaled(width), height: scaled(height), steps } : undefined;
}

/**
 * Connection sites of a freeform as fractions of its frame. As in Excel these
 * are the ones the file lists; an outline without a list has none.
 */
export function freeformSites(node: ArtNode): (readonly [number, number] | undefined)[] | undefined {
	const kind = getProp(node, GEOMETRY.siteKind);
	if (kind === RECT_SITES)
		return [
			[0.5, 0],
			[0, 0.5],
			[0.5, 1],
			[1, 0.5],
		];
	const points = elements(getComplexProp(node, GEOMETRY.sites), 8);
	if (!points?.count || kind === 0) return undefined;
	const edge = (id: number, usual: number): number => (getProp(node, id) ?? usual) | 0;
	const fraction = (value: number, from: number, to: number): number => (to === from ? 0 : (value - from) / (to - from));
	return Array.from({ length: points.count }, (_, i) => {
		const at = 6 + i * points.width;
		const [x, y] =
			points.width === 4
				? [points.view.getInt16(at, true), points.view.getInt16(at + 2, true)]
				: [points.view.getInt32(at, true), points.view.getInt32(at + 4, true)];
		// A formula of the shape instead of a coordinate.
		if (x < -0x7fffff80 || y < -0x7fffff80) return undefined;
		return [
			fraction(x, edge(GEOMETRY.left, 0), edge(GEOMETRY.right, DEFAULT_SIZE)),
			fraction(y, edge(GEOMETRY.top, 0), edge(GEOMETRY.bottom, DEFAULT_SIZE)),
		] as const;
	});
}

/** A checked path with its size filled in. */
export function shapePath(input: XlsShapePathInput): XlsShapePath {
	const steps = input?.steps;
	if (!Array.isArray(steps) || steps.length < 2 || steps.length > MAX_STEPS) refuse('invalid-shape-path');
	const extent = [0, 0];
	const own = steps.map((step: XlsPathStep, i): XlsPathStep => {
		const [kind, ...more] = Object.keys(step ?? {});
		const values: unknown = step?.[kind as keyof XlsPathStep];
		const previous = i ? Object.keys(steps[i - 1] ?? {})[0] : 'close';
		// Every part starts with a move and draws something.
		if (more.length || previous === (kind === 'move' ? 'move' : 'close')) refuse('invalid-shape-path');
		if (kind === 'close') {
			if (values !== true || previous === 'move') refuse('invalid-shape-path');
			return { close: true };
		}
		const count = kind === 'curve' ? 6 : kind === 'move' || kind === 'line' ? 2 : 0;
		if (!count || !Array.isArray(values) || values.length !== count) refuse('invalid-shape-path');
		values.forEach((value: unknown, at) => {
			if (typeof value !== 'number' || !(Math.abs(value) <= MAX_SIZE)) refuse('invalid-shape-path');
			extent[at & 1] = Math.max(extent[at & 1]!, value);
		});
		return { [kind!]: [...values] } as unknown as XlsPathStep;
	});
	if ('move' in own.at(-1)!) refuse('invalid-shape-path');
	// A straight horizontal or vertical outline still needs a space with an area.
	const { width = extent[0] || 1, height = extent[1] || 1 } = input;
	for (const size of [width, height]) if (typeof size !== 'number' || !(size >= 0.001 && size <= MAX_SIZE)) refuse('invalid-shape-path');
	return { width, height, steps: own };
}

export const isClosedPath = ({ steps }: XlsShapePath): boolean => steps.some((step) => 'close' in step);

/** As Excel does: every end of a line or curve once, without the one that returns to the start. */
function endPoints({ steps }: XlsShapePath): number[] {
	const ends: number[] = [];
	let start = 0;
	for (const step of steps) {
		if ('move' in step) start = ends.length;
		if ('close' in step) {
			const last = ends.length - 2;
			if (last > start && ends[last] === ends[start] && ends[last + 1] === ends[start + 1]) ends.length = last;
			continue;
		}
		const points = 'move' in step ? step.move : 'line' in step ? step.line : step.curve;
		ends.push(...points.slice(-2));
	}
	return ends;
}

/** Give a shape the outline of a checked path. */
export function writeShapePath(node: ArtNode, path: XlsShapePath): void {
	const points: number[] = [];
	const segments: number[] = [];
	for (const step of path.steps) {
		if ('move' in step) segments.push(MOVE << 13);
		else if ('line' in step) segments.push((LINE << 13) | 1);
		else if ('curve' in step) segments.push((CURVE << 13) | 1);
		else segments.push((CLOSE << 13) | 1);
		const values = 'move' in step ? step.move : 'line' in step ? step.line : 'curve' in step ? step.curve : [];
		for (const value of values) points.push(Math.round(value * UNIT));
	}
	segments.push(END << 13);
	const array = (count: number, size: number): ByteWriter => new ByteWriter().u16(count).u16(count).u16(size);
	const vertices = array(points.length / 2, 8);
	for (const value of points) vertices.u32(value >>> 0);
	const infos = array(segments.length, 2);
	for (const value of segments) infos.u16(value);
	const right = Math.round(path.width * UNIT);
	const bottom = Math.round(path.height * UNIT);
	art(() => {
		setProps(node, new Map<number, number | undefined>([
			...DROPPED.map((id) => [id, undefined] as const),
			[GEOMETRY.left, 0],
			[GEOMETRY.top, 0],
			[GEOMETRY.right, right],
			[GEOMETRY.bottom, bottom],
			[GEOMETRY.path, COMPLEX],
			[GEOMETRY.siteKind, CUSTOM_SITES],
			// The outline takes a line and a fill.
			[GEOMETRY.flags, 0x190019],
		]));
		setComplexProp(node, GEOMETRY.vertices, vertices.done());
		setComplexProp(node, GEOMETRY.segments, infos.done());
		const ends = endPoints(path);
		const sites = array(ends.length / 2, 8);
		for (const value of ends) sites.u32(Math.round(value * UNIT) >>> 0);
		setComplexProp(node, GEOMETRY.sites, sites.done());
		setComplexProp(node, GEOMETRY.angles, array(ends.length / 2, 4).bytes(new Uint8Array(ends.length * 2)).done());
		setComplexProp(node, GEOMETRY.inscribe, array(1, 16).u32(0).u32(0).u32(right).u32(bottom).done());
	});
}
