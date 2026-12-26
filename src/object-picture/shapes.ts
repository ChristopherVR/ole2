/**
 * Draws the shapes that lie on the cells of a worksheet: preset shapes, lines,
 * connectors, freeforms and WordArt with their text.
 *
 * @module object-picture/shapes
 */

import type { EmfCanvas, Point, Stroke } from '../chart-picture/emf-canvas.js';
import { boundsOf, type Fill, type PlainFill } from '../chart-picture/paint.js';
import { wordArtType, type XlsLineDash, type XlsShape, type XlsShapeFill } from '../legacy-excel-shape-read.js';
import type { XlsShapePath } from '../legacy-excel-shape-path.js';
import type { XlsColor } from '../legacy-excel-workbook-types.js';
import { patternRows } from '../ppt/edit/fill-effects.js';
import { typeOfPreset } from '../ppt/edit/shape-presets.js';
import type { XlsReadonly } from '../xls-document.js';
import type { PictureSize } from './icon.js';
import { presetOutline, type Contour, type PresetOutline } from './preset-path.js';
import { facesOf, shadedFill } from './preset-shades.js';
import { linesOf, runs, style, widthOf, type Look } from './text-lines.js';
import { wordArtLetters } from './word-art.js';

type ColorOf = (color: XlsColor | undefined, automatic: string) => string;
/** Dashes and gaps in widths of the line ([MS-ODRAW] 2.4.15). */
const DASHES: Readonly<Record<XlsLineDash, readonly number[]>> = {
	solid: [],
	systemDash: [3, 1],
	systemDot: [1, 1],
	systemDashDot: [3, 1, 1, 1],
	systemDashDotDot: [3, 1, 1, 1, 1, 1],
	dot: [1, 3],
	dash: [4, 3],
	longDash: [8, 3],
	dashDot: [4, 3, 1, 3],
	longDashDot: [8, 3, 1, 3],
	longDashDotDot: [8, 3, 1, 3, 1, 3],
};
const CURVE_STEPS = 16;
const INSET = { x: 7.2, y: 3.6 };

const arc = (x: number, y: number, rx: number, ry: number, from: number, to: number, steps: number): Point[] =>
	Array.from({ length: steps + 1 }, (_, i) => {
		const angle = from + ((to - from) * i) / steps;
		return [x + Math.cos(angle) * rx, y + Math.sin(angle) * ry];
	});
const one = (points: Point[], closed = true): PresetOutline => ({ parts: [{ contours: [{ points, closed }], fill: closed, stroke: true }], text: undefined });
/** Excel draws these as other ones. */
const SAME: Readonly<Record<number, number>> = { 17: 62, 100: 99 };

/** Outline of a freeform, whose contours cut holes into each other. */
function pathOutline({ width, height, steps }: XlsReadonly<XlsShapePath>, w: number, h: number): PresetOutline {
	const at = (x: number, y: number): Point => [(x / Math.max(1, width)) * w, (y / Math.max(1, height)) * h];
	const contours: Contour[] = [];
	for (const step of steps) {
		if ('move' in step) contours.push({ points: [at(step.move[0]!, step.move[1]!)], closed: false });
		const part = contours.at(-1);
		if (!part) continue;
		if ('line' in step) part.points.push(at(step.line[0]!, step.line[1]!));
		else if ('close' in step) part.closed = true;
		else if ('curve' in step) {
			const [x1, y1, x2, y2, x3, y3] = step.curve;
			const [a, b, c, d] = [part.points.at(-1)!, at(x1, y1), at(x2, y2), at(x3, y3)];
			for (let i = 1; i <= CURVE_STEPS; i++) {
				const [t, u] = [i / CURVE_STEPS, 1 - i / CURVE_STEPS];
				const value = (k: 0 | 1): number => u ** 3 * a[k] + 3 * u * u * t * b[k] + 3 * u * t * t * c[k] + t ** 3 * d[k];
				part.points.push([value(0), value(1)]);
			}
		}
	}
	return { parts: [{ contours, fill: true, stroke: true }], text: undefined };
}
/** Outline of a shape in its own box. */
function outlineOf(shape: XlsReadonly<XlsShape>, type: number | undefined, w: number, h: number): PresetOutline | undefined {
	const { kind, path, adjustments } = shape;
	if (path) return pathOutline(path, w, h);
	if (kind === 'line' || type === 20 || type === 32) return one([[0, 0], [w, h]], false);
	if (kind === 'textBox' || type === 1 || type === 202) return one([[0, 0], [w, 0], [w, h], [0, h]]);
	if (type === 3) return { ...one(arc(w / 2, h / 2, w / 2, h / 2, 0, Math.PI * 2, 64).slice(0, -1)), text: [w * 0.146, h * 0.146, w * 0.854, h * 0.854] };
	if (type === 2 || type === 176) {
		const r = Math.min(w, h) * Math.max(0, Math.min(0.5, ((type === 2 ? adjustments?.[0] : undefined) ?? 3600) / 21600));
		const corner = (x: number, y: number, from: number): Point[] => arc(x, y, r, r, from, from + Math.PI / 2, 8);
		const inset = r * 0.293;
		return { ...one([...corner(w - r, r, -Math.PI / 2), ...corner(w - r, h - r, 0), ...corner(r, h - r, Math.PI / 2), ...corner(r, r, Math.PI)]), text: [inset, inset, w - inset, h - inset] };
	}
	if (type === undefined) return undefined;
	// A flat shape still shows its lines.
	const [width, height] = [Math.max(w, 0.01), Math.max(h, 0.01)];
	return presetOutline(SAME[type] ?? type, width, height, SAME[type] ? undefined : adjustments);
}

function fillOf(fill: XlsReadonly<XlsShapeFill> | undefined, colorOf: ColorOf): Fill | undefined {
	if (!fill?.visible || fill.opacity < 0.004) return undefined;
	const color = colorOf(fill.color as XlsColor | undefined, 'FFFFFF');
	const { gradient, pattern } = fill;
	const seen = (base: PlainFill): Fill => (fill.opacity > 0.996 ? base : { base, opacity: fill.opacity });
	if (gradient?.stops.length) return seen({ ...(gradient.angle === undefined ? { center: gradient.center ?? { x: 0.5, y: 0.5 } } : { angle: gradient.angle }), stops: gradient.stops });
	return seen(pattern ? { rows: patternRows(pattern), rgb: color, back: colorOf(fill.backColor as XlsColor | undefined, 'FFFFFF') } : color);
}

/** Draw a shape in a box that starts at the zero point. */
export function drawShape(canvas: EmfCanvas, shape: XlsReadonly<XlsShape>, { width, height }: PictureSize, colorOf: ColorOf, lookOf: (font: number) => Look): void {
	const { rotation, flipH, flipV, line } = shape;
	if (shape.kind === 'group') return;
	const turn = (rotation * Math.PI) / 180;
	const place = ([x, y]: Point): Point => {
		const [dx, dy] = [(flipH ? width - x : x) - width / 2, (flipV ? height - y : y) - height / 2];
		return [width / 2 + dx * Math.cos(turn) - dy * Math.sin(turn), height / 2 + dx * Math.sin(turn) + dy * Math.cos(turn)];
	};
	const fill = fillOf(shape.fill, colorOf);
	const lineWidth = Math.max(0.5, line?.width ?? 0.75);
	const dash = line ? DASHES[line.dash].map((length) => length * lineWidth) : [];
	const stroke: Stroke | undefined = line?.visible && line.opacity > 0.004 ? { rgb: colorOf(line.color as XlsColor | undefined, '000000'), width: lineWidth, ...(dash.length ? { dash } : {}), ...(line.opacity < 0.996 ? { opacity: line.opacity } : {}) } : undefined;
	if (shape.kind === 'wordArt') {
		const type = shape.type === undefined ? undefined : wordArtType(shape.type);
		if (!shape.wordArt || type === undefined) return;
		const origin = place([0, 0]);
		const way = (vector: Point): Point => {
			const [x, y] = place(vector);
			return [x - origin[0], y - origin[1]];
		};
		const letters = wordArtLetters(type, shape.wordArt, Math.max(1, width), Math.max(1, height), shape.adjustments).map((letter) => {
			const [x, y] = place([letter.x, letter.y]);
			return { ...letter, x, y, across: way(letter.across), down: way(letter.down) };
		});
		canvas.lettering(letters, fill, stroke, boundsOf(([[0, 0], [width, 0], [width, height], [0, height]] as Point[]).map(place)));
		return;
	}
	const type = shape.type === undefined ? undefined : typeOfPreset(shape.type);
	const outline = outlineOf(shape, type, width, height);
	if (!outline) return;
	const parts = outline.parts.map((part) => ({ ...part, contours: part.contours.map(({ points, closed }) => ({ closed, points: points.map(place) })) }));
	const open = shape.kind === 'line' || shape.kind === 'connector' || (type !== undefined && type >= 32 && type <= 40);
	if (fill !== undefined && !open) {
		const whole = boundsOf(parts.flatMap(({ contours }) => contours.flatMap(({ points }) => points)));
		for (const { contours, fill: filled } of parts) if (filled) canvas.area(contours.map(({ points }) => points), fill, whole);
		if (type !== undefined) for (const face of facesOf(type, parts.flatMap(({ contours }) => contours))) canvas.area(face.parts, shadedFill(fill, face.shade), whole);
	}
	if (stroke)
		for (const { contours, stroke: drawn } of parts)
			for (const { points, closed } of drawn ? contours : []) {
				if (points.length < 2) continue;
				if (closed && points.length > 2) canvas.polygon(points, undefined, stroke);
				else canvas.polyline(points, stroke);
				if (closed) continue;
				if (line?.end && line.end.type !== 'none') arrow(canvas, points.at(-1)!, points.at(-2)!, stroke);
				if (line?.start && line.start.type !== 'none') arrow(canvas, points[0]!, points[1]!, stroke);
			}
	drawText(canvas, shape, outline.text ?? [0, 0, width, height], place, lookOf);
}

/** The text of a shape. Excel keeps it upright in a turned shape. */
function drawText(canvas: EmfCanvas, { text, rotation }: XlsReadonly<XlsShape>, [left, top, right, bottom]: readonly [number, number, number, number], place: (point: Point) => Point, lookOf: (font: number) => Look): void {
	if (!text?.text) return;
	const plain: Look = { name: 'Arial', size: 10, bold: false, italic: false, underline: 'none', strike: false, script: 'none', rgb: '000000' };
	const { direction } = text;
	const turned = direction === 'up' ? -90 : direction === 'down' ? 90 : 0;
	// A shape that lies on its side has room for text across it.
	const lying = Math.abs((((rotation % 180) + 180) % 180) - 90) <= 45;
	const [width, height] = (turned !== 0) !== lying ? [bottom - top, right - left] : [right - left, bottom - top];
	const [cx, cy] = place([(left + right) / 2, (top + bottom) / 2]);
	const angle = (turned * Math.PI) / 180;
	// From a place in the upright text box to the picture.
	const at = (x: number, y: number): Point => {
		const [dx, dy] = [x - width / 2, y - height / 2];
		return [cx + dx * Math.cos(angle) - dy * Math.sin(angle), cy + dx * Math.sin(angle) + dy * Math.cos(angle)];
	};
	const pieces = runs(text.text, text.richText ?? [], (font) => (font === undefined ? plain : lookOf(font)));
	const stacked = direction === 'stacked';
	const all = stacked ? pieces.flatMap(({ text: part, look }) => [...part.replace(/\s/g, ' ')].slice(0, 200).map((letter) => [{ text: letter, look }])) : linesOf(pieces, Math.max(1, width - INSET.x * 2));
	const heights = all.map((line) => Math.max(...line.map(({ look }) => look.size), line.length ? 0 : plain.size) * 1.2);
	// Lines that do not fit are left out, all but the first one.
	let [count, total] = [1, heights[0] ?? 0];
	while (count < all.length && total + heights[count]! <= height - INSET.y * 2 + 0.5) total += heights[count++]!;
	const lines = all.slice(0, count);
	let y = text.vertical === 'center' ? (height - total) / 2 : text.vertical === 'bottom' ? height - INSET.y - total : INSET.y;
	const write = (): void =>
		lines.forEach((line, i) => {
			const length = line.reduce((sum, piece) => sum + widthOf(piece.text, piece.look), 0);
			let x = stacked || text.horizontal === 'center' ? (width - length) / 2 : text.horizontal === 'right' ? width - INSET.x - length : INSET.x;
			for (const { text: part, look } of line) {
				const [px, py] = at(x, y + heights[i]! * 0.79);
				canvas.text(part, px, py, { ...style(look), ...(turned ? { angle: -turned } : {}) });
				x += widthOf(part, look);
			}
			y += heights[i]!;
		});
	const [a, b] = [at(0, 0), at(width, height)];
	canvas.clipped(Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1]), write);
}

/** A filled arrowhead at the end of a line. */
function arrow(canvas: EmfCanvas, [x, y]: Point, [fromX, fromY]: Point, { rgb, width }: Stroke): void {
	const length = Math.hypot(x - fromX, y - fromY);
	if (!length) return;
	const [dx, dy] = [(x - fromX) / length, (y - fromY) / length];
	const size = Math.max(3, width * 3);
	canvas.polygon([[x, y], [x - dx * size - (dy * size) / 2, y - dy * size + (dx * size) / 2], [x - dx * size + (dy * size) / 2, y - dy * size - (dx * size) / 2]], rgb);
}
