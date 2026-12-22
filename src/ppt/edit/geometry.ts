/**
 * Outlines of freeform shapes ([MS-ODRAW] 2.3.6): vertices and path commands
 * in a coordinate space that is stretched over the shape's frame.
 *
 * @module ppt/edit/geometry
 */

import { ByteWriter } from '../writer/byte-writer.js';
import { fspOf, type Rect } from './shape-tree.js';
import { getComplexProp, getProp, setComplexProp, setProps } from './shape-props.js';
import { viewOf, type PptNode } from './record-node.js';
import { refuse } from './text-body.js';

const GEO = { left: 320, top: 321, right: 322, bottom: 323, kind: 324, vertices: 325, segments: 326, sites: 337, siteKind: 344 } as const;
/** Connection sites, adjust handles, guides, text box and similar data drawn for the old outline. */
const DERIVED = [337, 338, 339, 340, 341, 342, 343, 344, 345, 346, 351];
const COMPLEX_PATH = 4;
const UNIT = 21600;
/** Stored steps in a master unit; PowerPoint uses EMU as well. */
const EMU = 1587.5;
const MAX_POINTS = 16000;

export type PptPathCommand =
	| { readonly type: 'move' | 'line'; readonly x: number; readonly y: number }
	| { readonly type: 'curve'; readonly x1: number; readonly y1: number; readonly x2: number; readonly y2: number; readonly x: number; readonly y: number }
	| { readonly type: 'close' };

export const isFreeform = (shape: PptNode): boolean => fspOf(shape).instance === 0 && getComplexProp(shape, GEO.vertices) !== undefined;

const signed = (shape: PptNode, id: number, fallback: number): number => (getProp(shape, id) ?? fallback) | 0;
type Point = readonly [number, number];
function readPoints(shape: PptNode, id: number = GEO.vertices): Point[] | undefined {
	const data = getComplexProp(shape, id);
	if (!data || data.length < 6) return undefined;
	const view = viewOf(data);
	const count = view.getUint16(0, true);
	const stored = view.getUint16(4, true);
	const size = stored === 0xfff0 ? 4 : stored;
	if ((size !== 4 && size !== 8) || 6 + count * size > data.length) return undefined;
	const points: Point[] = [];
	for (let i = 0; i < count; i++) {
		const at = 6 + i * size;
		const point: Point = size === 4 ? [view.getInt16(at, true), view.getInt16(at + 2, true)] : [view.getInt32(at, true), view.getInt32(at + 4, true)];
		// Large negative values stand for computed guides.
		if (size === 8 && point.some((value) => value < -0x7fff0000)) return undefined;
		points.push(point);
	}
	return points;
}
/** Path commands with their vertices still in the stored space; undefined for arcs and computed points. */
function readCommands(shape: PptNode): { commands: Array<{ type: 'move' | 'line' | 'curve' | 'close'; points: readonly Point[] }> } | undefined {
	const points = readPoints(shape);
	if (!points?.length) return undefined;
	const data = getComplexProp(shape, GEO.segments);
	const kind = getProp(shape, GEO.kind) ?? 1;
	const commands: Array<{ type: 'move' | 'line' | 'curve' | 'close'; points: readonly Point[] }> = [];
	let next = 0;
	const take = (type: 'move' | 'line' | 'curve', size: number): boolean => {
		if (next + size > points.length) return false;
		commands.push({ type, points: points.slice(next, next + size) });
		next += size;
		return true;
	};
	if (!data || kind !== COMPLEX_PATH) {
		take('move', 1);
		const curved = kind === 2 || kind === 3;
		while (take(curved ? 'curve' : 'line', curved ? 3 : 1));
		if (kind === 1 || kind === 3) commands.push({ type: 'close', points: [] });
		return { commands };
	}
	const view = viewOf(data);
	const count = Math.min(data.length >= 6 ? view.getUint16(0, true) : 0, (data.length - 6) >> 1);
	for (let i = 0; i < count; i++) {
		const segment = view.getUint16(6 + i * 2, true);
		const [type, repeat] = [segment >> 13, segment & 0x1fff];
		if (type === 4) break;
		if (type === 0 || type === 1) {
			for (let k = 0; k < Math.max(1, repeat); k++) if (!take(type ? 'curve' : 'line', type ? 3 : 1)) return undefined;
		} else if (type === 2) {
			if (!take('move', 1)) return undefined;
		} else if (type === 3) commands.push({ type: 'close', points: [] });
		// Escapes without points choose fills, lines and editing marks.
		else if (type !== 5 || (segment & 0xff && ((segment >> 8) & 0x1f) < 10)) return undefined;
	}
	return { commands };
}

const tidy = (value: number): number => Math.round(value * 1000) / 1000;
/** Outline in the units and coordinate space of `frame`. */
export function readPath(shape: PptNode, frame: Rect): readonly PptPathCommand[] | undefined {
	const read = isFreeform(shape) ? readCommands(shape) : undefined;
	if (!read) return undefined;
	const [left, top] = [signed(shape, GEO.left, 0), signed(shape, GEO.top, 0)];
	const [width, height] = [signed(shape, GEO.right, UNIT) - left, signed(shape, GEO.bottom, UNIT) - top];
	const place = ([x, y]: Point): { x: number; y: number } => ({
		x: tidy(frame.x + (width ? ((x - left) / width) * frame.width : 0)),
		y: tidy(frame.y + (height ? ((y - top) / height) * frame.height : 0)),
	});
	return Object.freeze(
		read.commands.map(({ type, points }): PptPathCommand => {
			if (type === 'close') return Object.freeze({ type });
			if (type !== 'curve') return Object.freeze({ type, ...place(points[0]!) });
			const [a, b, end] = points.map(place);
			return Object.freeze({ type, x1: a!.x, y1: a!.y, x2: b!.x, y2: b!.y, ...end! });
		}),
	);
}

/** Connection sites of a freeform, as fractions of its frame. */
export function freeformSites(shape: PptNode): Point[] | undefined {
	if (!isFreeform(shape)) return undefined;
	const [left, top] = [signed(shape, GEO.left, 0), signed(shape, GEO.top, 0)];
	const [width, height] = [signed(shape, GEO.right, UNIT) - left, signed(shape, GEO.bottom, UNIT) - top];
	// PowerPoint stores an empty list for an outline without sites.
	const kind = getProp(shape, GEO.siteKind) ?? (getComplexProp(shape, GEO.sites)?.length === 0 ? 0 : 1);
	if (kind === 3) return [[0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]];
	// By default there is one site for every end point of the outline.
	const sites = kind === 2 ? readPoints(shape, GEO.sites) : kind === 1 ? readCommands(shape)?.commands.flatMap(({ points }) => points.slice(-1)) : undefined;
	return sites?.map(([x, y]) => [width ? (x - left) / width : 0, height ? (y - top) / height : 0]);
}

/** Smallest and largest value a cubic curve reaches along one axis. */
function curveRange(a: number, b: number, c: number, d: number): number[] {
	const values = [a, d];
	const [p, q, r] = [d - 3 * c + 3 * b - a, 2 * (c - 2 * b + a), b - a];
	const roots = Math.abs(p) < 1e-9 ? (Math.abs(q) < 1e-9 ? [] : [-r / q]) : ((root) => (root >= 0 ? [(-q + Math.sqrt(root)) / (2 * p), (-q - Math.sqrt(root)) / (2 * p)] : []))(q * q - 4 * p * r);
	for (const t of roots) if (t > 0 && t < 1) values.push((1 - t) ** 3 * a + 3 * (1 - t) ** 2 * t * b + 3 * (1 - t) * t * t * c + t ** 3 * d);
	return values;
}
interface Outline {
	bounds: Rect;
	points: Point[];
	segments: number[];
}
function resolve(commands: readonly PptPathCommand[]): Outline {
	if (!Array.isArray(commands) || commands.length < 2) refuse('A freeform needs at least two path commands');
	const points: Point[] = [];
	const segments: number[] = [];
	const [xs, ys]: [number[], number[]] = [[], []];
	let last: Point | undefined;
	let drawn = false;
	const add = (x: number, y: number): Point => {
		if (![x, y].every((value) => typeof value === 'number' && Number.isFinite(value) && Math.abs(value) <= 1e6)) refuse('Path points must be numbers within 1000000 master units');
		if (points.length >= MAX_POINTS) refuse('Path has too many points');
		points.push([x, y]);
		return [x, y];
	};
	for (const command of commands as readonly PptPathCommand[]) {
		const { type } = command;
		if (type === 'close') {
			if (!last) refuse('A path starts with a move command');
			segments.push(0x6001);
			continue;
		}
		if (type === 'move') {
			last = add(command.x, command.y);
			segments.push(0x4000);
		} else if (type === 'line' || type === 'curve') {
			const from = last ?? refuse('A path starts with a move command');
			if (type === 'curve') {
				const [a, b] = [add(command.x1, command.y1), add(command.x2, command.y2)];
				last = add(command.x, command.y);
				xs.push(...curveRange(from[0], a[0], b[0], last[0]));
				ys.push(...curveRange(from[1], a[1], b[1], last[1]));
				segments.push(0x2001);
			} else {
				last = add(command.x, command.y);
				segments.push(0x0001);
			}
			xs.push(from[0]);
			ys.push(from[1]);
			drawn = true;
		} else refuse('Path commands are move, line, curve and close');
		xs.push(last[0]);
		ys.push(last[1]);
	}
	if (!drawn) refuse('A freeform needs a line or a curve');
	segments.push(0x8000);
	const least = (values: readonly number[]): number => values.reduce((a, b) => Math.min(a, b));
	const most = (values: readonly number[]): number => values.reduce((a, b) => Math.max(a, b));
	const [x, y] = [Math.floor(least(xs) + 1e-6), Math.floor(least(ys) + 1e-6)];
	return { bounds: { x, y, width: Math.ceil(most(xs) - 1e-6) - x, height: Math.ceil(most(ys) - 1e-6) - y }, points, segments };
}
const array = (count: number, size: number, write: (w: ByteWriter) => void): Uint8Array => {
	const w = new ByteWriter().u16(count).u16(count).u16(size);
	write(w);
	return w.toBytes();
};
/** Store an outline and give the frame that shows it in place. */
export function writePath(shape: PptNode, commands: readonly PptPathCommand[]): Rect {
	const { bounds, points, segments } = resolve(commands);
	const scaled = (value: number, from: number): number => Math.round((value - from) * EMU);
	setProps(
		shape,
		new Map<number, number | undefined>([
			...DERIVED.map((id) => [id, undefined] as const),
			[GEO.left, 0],
			[GEO.top, 0],
			[GEO.right, Math.max(1, Math.round(bounds.width * EMU))],
			[GEO.bottom, Math.max(1, Math.round(bounds.height * EMU))],
			[GEO.kind, COMPLEX_PATH],
		]),
	);
	setComplexProp(shape, GEO.vertices, array(points.length, 8, (w) => points.forEach(([x, y]) => w.i32(scaled(x, bounds.x)).i32(scaled(y, bounds.y)))));
	setComplexProp(shape, GEO.segments, array(segments.length, 2, (w) => segments.forEach((segment) => w.u16(segment))));
	return bounds;
}
