/** Path of Visio's dynamic connector between two upright boxes, for the cases in which its result
 * is known: a straight line between facing sides and a single right-angled bend. */
import { VsdError } from './vsd-reader.js';
import {
	f64,
	joinBytes,
	vsdCellBlock,
	vsdDependent,
	vsdFormula,
	vsdFormulaCode as code,
} from './vsd-records.js';

export interface VsdBox {
	readonly left: number;
	readonly right: number;
	readonly bottom: number;
	readonly top: number;
}

interface Point {
	readonly x: number;
	readonly y: number;
}

export interface VsdRoute {
	readonly kind: 'horizontal' | 'vertical' | 'corner';
	readonly begin: Point;
	readonly end: Point;
	/** Corners of the path on the page, both ends included. */
	readonly path: readonly Point[];
}

/** Visio takes other sides for boxes that are closer or that face each other less than this. */
const MIN_CORNER_GAP = 0.75;
const MIN_STRAIGHT_GAP = 0.25;
const MIN_OVERLAP = 0.5;
/** Room that a straight connector has across its direction. */
const THICKNESS = 0.25;
const GUARD = 0x41;
const TRANSFORM_ROW = 1;
const OBJECT = 1;

export function vsdRoute(from: VsdBox, to: VsdBox): VsdRoute | undefined {
	const centre = (box: VsdBox): Point => ({
		x: (box.left + box.right) / 2,
		y: (box.bottom + box.top) / 2,
	});
	const [a, b] = [centre(from), centre(to)];
	const gapX = Math.max(to.left - from.right, from.left - to.right);
	const gapY = Math.max(to.bottom - from.top, from.bottom - to.top);
	const right = b.x > a.x;
	const up = b.y > a.y;
	const line = (kind: VsdRoute['kind'], ...path: Point[]): VsdRoute => ({
		kind,
		begin: path[0]!,
		end: path.at(-1)!,
		path,
	});
	const toSide = right ? to.left : to.right;
	if (gapX >= MIN_STRAIGHT_GAP && gapY <= -MIN_OVERLAP) {
		const y = (Math.max(from.bottom, to.bottom) + Math.min(from.top, to.top)) / 2;
		return line('horizontal', { x: right ? from.right : from.left, y }, { x: toSide, y });
	}
	if (gapY >= MIN_STRAIGHT_GAP && gapX <= -MIN_OVERLAP) {
		const x = (Math.max(from.left, to.left) + Math.min(from.right, to.right)) / 2;
		return line('vertical', { x, y: up ? from.top : from.bottom }, { x, y: up ? to.bottom : to.top });
	}
	if (gapX >= MIN_CORNER_GAP && gapY >= MIN_CORNER_GAP) {
		const begin = { x: a.x, y: up ? from.top : from.bottom };
		return line('corner', begin, { x: a.x, y: b.y }, { x: toSide, y: b.y });
	}
	return undefined;
}

/** Whether a path comes within `room` of a box. */
export function vsdRouteTouches({ path }: VsdRoute, box: VsdBox, room: number): boolean {
	return path.slice(1).some((to, i) => {
		const from = path[i]!;
		return (
			Math.min(from.x, to.x) - room < box.right &&
			Math.max(from.x, to.x) + room > box.left &&
			Math.min(from.y, to.y) - room < box.top &&
			Math.max(from.y, to.y) + room > box.bottom
		);
	});
}

/** Stored values of a connector with this path. */
export function vsdRouteRecords(connectorId: number, route: VsdRoute) {
	const { kind, begin, end, path } = route;
	const inches = (...values: number[]): Uint8Array[] =>
		values.flatMap((value) => [Uint8Array.of(0x40), f64(value)]);
	const width = kind === 'vertical' ? THICKNESS : end.x - begin.x;
	const height = kind === 'horizontal' ? THICKNESS : end.y - begin.y;
	const guarded = (cell: number, thick: boolean): Uint8Array =>
		thick
			? vsdFormula(cell, Uint8Array.of(0x40), f64(THICKNESS), code.call(GUARD))
			: vsdFormula(cell, code.cell(cell + 10), code.cell(cell + 8), code.subtract, code.call(GUARD));
	const transform = joinBytes([
		...inches(
			(begin.x + end.x) / 2,
			(begin.y + end.y) / 2,
			width,
			height,
			width / 2,
			height / 2,
		),
		Uint8Array.of(0x50),
		f64(0),
		Uint8Array.of(0, 0, 0, 1, 0, 0),
		guarded(2, kind === 'vertical'),
		guarded(3, kind === 'horizontal'),
	]);
	const at = (row: number, cell: number) => ({ section: OBJECT, row, cell });
	const readers = (cell: number, size: number): Uint8Array =>
		vsdCellBlock(3, cell, vsdDependent(connectorId, at(TRANSFORM_ROW, size)));
	const glue = (cell: number): Uint8Array => {
		const [own, other] = cell < 2 ? [0x66, 0x67] : [0x67, 0x66];
		return vsdFormula(
			cell,
			code.cell(own),
			code.cell(other),
			code.cell(0x65),
			Uint8Array.of(0x7a, 0x70, 0, 0, 0x40),
		);
	};
	const endpoints = joinBytes([
		...inches(begin.x, begin.y, end.x, end.y),
		Uint8Array.of(1, 0),
		...(kind === 'vertical' ? [] : [readers(2, 2), readers(0, 2)]),
		...(kind === 'horizontal' ? [] : [readers(3, 3), readers(1, 3)]),
		...[0, 1, 2, 3].map(glue),
	]);
	// A straight path runs through the middle of its room.
	const shift = {
		x: kind === 'vertical' ? THICKNESS / 2 - begin.x : -begin.x,
		y: kind === 'horizontal' ? THICKNESS / 2 - begin.y : -begin.y,
	};
	const points = path.map(({ x, y }) => ({ x: x + shift.x, y: y + shift.y }));
	return { transform, endpoints, points, label: middle(points) };
}

/** Point half way along a path, where Visio puts the text. */
function middle(points: readonly Point[]): Point {
	const lengths = points.slice(1).map((to, i) => {
		const from = points[i]!;
		return Math.abs(to.x - from.x) + Math.abs(to.y - from.y);
	});
	let rest = lengths.reduce((a, b) => a + b, 0) / 2;
	for (let i = 0; i < lengths.length; i++) {
		const [from, to] = [points[i]!, points[i + 1]!];
		if (rest <= lengths[i]! && lengths[i]) {
			const share = rest / lengths[i]!;
			return { x: from.x + (to.x - from.x) * share, y: from.y + (to.y - from.y) * share };
		}
		rest -= lengths[i]!;
	}
	throw new VsdError('unsupported-connector-route');
}
