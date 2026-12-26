/**
 * Draws the shapes that lie on the cells of a worksheet: boxes, ellipses,
 * lines, freeforms and their text. Presets with an outline of another kind and
 * WordArt are left out, because a wrong outline would be worse than none.
 *
 * @module object-picture/shapes
 */

import type { EmfCanvas, Point, Stroke } from '../chart-picture/emf-canvas.js';
import type { Fill } from '../chart-picture/paint.js';
import type { XlsLineDash, XlsShape, XlsShapeFill } from '../legacy-excel-shape-read.js';
import type { XlsColor } from '../legacy-excel-workbook-types.js';
import { patternRows } from '../ppt/edit/fill-effects.js';
import type { XlsReadonly } from '../xls-document.js';
import type { PictureSize } from './icon.js';
import { linesOf, runs, style, widthOf, type Look } from './text-lines.js';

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
const POLYGONS: Readonly<Record<string, readonly Point[]>> = {
	rectangle: [[0, 0], [1, 0], [1, 1], [0, 1]],
	textBox: [[0, 0], [1, 0], [1, 1], [0, 1]],
	flowchartProcess: [[0, 0], [1, 0], [1, 1], [0, 1]],
	diamond: [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	flowchartDecision: [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	rightTriangle: [[0, 0], [1, 1], [0, 1]],
};

const arc = (x: number, y: number, rx: number, ry: number, from: number, to: number, steps: number): Point[] =>
	Array.from({ length: steps + 1 }, (_, i) => {
		const angle = from + ((to - from) * i) / steps;
		return [x + Math.cos(angle) * rx, y + Math.sin(angle) * ry];
	});

/** Closed outlines and open lines of a shape in its own box; undefined for an outline this module does not know. */
function outlineOf(shape: XlsReadonly<XlsShape>, w: number, h: number): { points: Point[]; closed: boolean }[] | undefined {
	const { type = '', kind, path, adjustments } = shape;
	if (path) {
		const at = (x: number, y: number): Point => [(x / Math.max(1, path.width)) * w, (y / Math.max(1, path.height)) * h];
		const parts: { points: Point[]; closed: boolean }[] = [];
		for (const step of path.steps) {
			if ('move' in step) parts.push({ points: [at(step.move[0]!, step.move[1]!)], closed: false });
			const part = parts.at(-1);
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
		return parts;
	}
	if (kind === 'line' || type === 'line' || type === 'straightConnector') return [{ points: [[0, 0], [w, h]], closed: false }];
	if (type === 'ellipse' || type === 'flowchartConnector') return [{ points: arc(w / 2, h / 2, w / 2, h / 2, 0, Math.PI * 2, 64).slice(0, -1), closed: true }];
	if (type === 'triangle') {
		const top = Math.max(0, Math.min(1, (adjustments?.[0] ?? 10800) / 21600));
		return [{ points: [[w * top, 0], [w, h], [0, h]], closed: true }];
	}
	if (type === 'roundedRectangle' || type === 'flowchartTerminator' || type === 'flowchartAlternateProcess') {
		const r = Math.min(w, h) * (type === 'flowchartTerminator' ? 0.5 : Math.max(0, Math.min(0.5, (adjustments?.[0] ?? 3600) / 21600)));
		const corner = (x: number, y: number, from: number): Point[] => arc(x, y, r, r, from, from + Math.PI / 2, 8);
		return [{ points: [...corner(w - r, r, -Math.PI / 2), ...corner(w - r, h - r, 0), ...corner(r, h - r, Math.PI / 2), ...corner(r, r, Math.PI)], closed: true }];
	}
	const points = POLYGONS[kind === 'textBox' ? 'textBox' : type];
	return points && [{ points: points.map(([x, y]) => [x * w, y * h]), closed: true }];
}

function fillOf(fill: XlsReadonly<XlsShapeFill> | undefined, colorOf: ColorOf): Fill | undefined {
	// A see-through area would hide the cells behind it when drawn as a plain one.
	if (!fill?.visible || fill.opacity < 0.5) return undefined;
	const color = colorOf(fill.color as XlsColor | undefined, 'FFFFFF');
	const { gradient, pattern } = fill;
	if (gradient?.stops.length) return { ...(gradient.angle === undefined ? { center: gradient.center ?? { x: 0.5, y: 0.5 } } : { angle: gradient.angle }), stops: gradient.stops };
	return pattern ? { rows: patternRows(pattern), rgb: color, back: colorOf(fill.backColor as XlsColor | undefined, 'FFFFFF') } : color;
}

/** Draw a shape in a box that starts at the zero point. */
export function drawShape(canvas: EmfCanvas, shape: XlsReadonly<XlsShape>, { width, height }: PictureSize, colorOf: ColorOf, lookOf: (font: number) => Look): void {
	const { rotation, flipH, flipV, line, text } = shape;
	if (shape.kind === 'group' || shape.kind === 'wordArt') return;
	const outlines = outlineOf(shape, width, height);
	if (!outlines) return;
	const turn = (rotation * Math.PI) / 180;
	const place = ([x, y]: Point): Point => {
		const [dx, dy] = [(flipH ? width - x : x) - width / 2, (flipV ? height - y : y) - height / 2];
		return [width / 2 + dx * Math.cos(turn) - dy * Math.sin(turn), height / 2 + dx * Math.sin(turn) + dy * Math.cos(turn)];
	};
	const fill = fillOf(shape.fill, colorOf);
	const lineWidth = Math.max(0.5, line?.width ?? 0.75);
	const dash = line ? DASHES[line.dash].map((length) => length * lineWidth) : [];
	const stroke: Stroke | undefined = line?.visible ? { rgb: colorOf(line.color as XlsColor | undefined, '000000'), width: lineWidth, ...(dash.length ? { dash } : {}) } : undefined;
	for (const { points, closed } of outlines) {
		const placed = points.map(place);
		if (placed.length < 2) continue;
		if (fill !== undefined && placed.length > 2) canvas.polygon(placed, fill);
		if (!stroke) continue;
		if (closed && placed.length > 2) canvas.polygon(placed, undefined, stroke);
		else canvas.polyline(placed, stroke);
		if (closed) continue;
		if (line?.end && line.end.type !== 'none') arrow(canvas, placed.at(-1)!, placed.at(-2)!, stroke);
		if (line?.start && line.start.type !== 'none') arrow(canvas, placed[0]!, placed[1]!, stroke);
	}
	if (!text?.text || text.direction !== 'horizontal' || rotation) return;
	const plain: Look = { name: 'Arial', size: 10, bold: false, italic: false, underline: 'none', strike: false, script: 'none', rgb: '000000' };
	const lines = linesOf(runs(text.text, text.richText ?? [], (font) => (font === undefined ? plain : lookOf(font))), Math.max(1, width - INSET.x * 2));
	const heights = lines.map((pieces) => Math.max(...pieces.map(({ look }) => look.size), pieces.length ? 0 : plain.size) * 1.2);
	const total = heights.reduce((sum, value) => sum + value, 0);
	let y = text.vertical === 'center' ? (height - total) / 2 : text.vertical === 'bottom' ? height - INSET.y - total : INSET.y;
	canvas.clipped(0, 0, width, height, () =>
		lines.forEach((pieces, i) => {
			const length = pieces.reduce((sum, piece) => sum + widthOf(piece.text, piece.look), 0);
			let x = text.horizontal === 'center' ? (width - length) / 2 : text.horizontal === 'right' ? width - INSET.x - length : INSET.x;
			for (const { text: part, look } of pieces) {
				canvas.text(part, x, y + heights[i]! * 0.79, style(look));
				x += widthOf(part, look);
			}
			y += heights[i]!;
		}),
	);
}

/** A filled arrowhead at the end of a line. */
function arrow(canvas: EmfCanvas, [x, y]: Point, [fromX, fromY]: Point, { rgb, width }: Stroke): void {
	const length = Math.hypot(x - fromX, y - fromY);
	if (!length) return;
	const [dx, dy] = [(x - fromX) / length, (y - fromY) / length];
	const size = Math.max(3, width * 3);
	canvas.polygon([[x, y], [x - dx * size - (dy * size) / 2, y - dy * size + (dx * size) / 2], [x - dx * size + (dy * size) / 2, y - dy * size - (dx * size) / 2]], rgb);
}
