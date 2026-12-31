/**
 * Draws the shapes that lie on the cells of a worksheet: preset shapes, lines,
 * connectors, freeforms and WordArt with their text.
 *
 * @module object-picture/shapes
 */

import type { EmfCanvas, Point, Stroke } from '../chart-picture/emf-canvas.js';
import { boundsOf, isPicture, isStyled, mix, type Fill, type Frame, type PlainFill } from '../chart-picture/paint.js';
import { wordArtType, type XlsLineDash, type XlsShape, type XlsShapeFill } from '../legacy-excel-shape-read.js';
import type { XlsShapePath } from '../legacy-excel-shape-path.js';
import type { XlsColor } from '../legacy-excel-workbook-types.js';
import { patternRows } from '../ppt/edit/fill-effects.js';
import { typeOfPreset } from '../ppt/edit/shape-presets.js';
import type { XlsReadonly } from '../xls-document.js';
import type { PictureSize } from './icon.js';
import { openPicture, paintPicture, sampler, unturned, type PaintedPicture, type Turn } from './picture-paint.js';
import { presetOutline, type Contour, type PresetOutline } from './preset-path.js';
import { facesOf, shadedFill } from './preset-shades.js';
import { castGlow, castShadow, shadowWay, type Caster, type Shadow } from './shadows.js';
import type { FillPicture, ShapeLooks, Sides } from './shape-looks.js';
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

/** From a shape in its own box to the picture. */
const placeOf = ({ degrees, flipH, flipV, width, height }: Turn): ((point: Point) => Point) => {
	const turn = (degrees * Math.PI) / 180;
	return ([x, y]) => {
		const [dx, dy] = [(flipH ? width - x : x) - width / 2, (flipV ? height - y : y) - height / 2];
		return [width / 2 + dx * Math.cos(turn) - dy * Math.sin(turn), height / 2 + dx * Math.sin(turn) + dy * Math.cos(turn)];
	};
};
const same = (point: Point): Point => point;
/** Throw the shadows and the glow of a shape. What `clear` shows of a picture one can see through throws one too. */
function drawBehind(canvas: EmfCanvas, { shadows, glow }: ShapeLooks, caster: Caster, turn: Turn, clear?: (turn: Turn) => ReturnType<typeof sampler>): void {
	if (glow) castGlow(canvas, glow, caster);
	const seenIn = (own: Turn, back: (x: number, y: number) => Point): Partial<Caster> => {
		const look = clear?.(own);
		return look ? { opacity: 1, back, seen: (x, y, step) => look(x, y, step)[3] } : {};
	};
	for (const shadow of shadows)
		if (shadow.turns) castShadow(canvas, shadow, { ...caster, ...seenIn({ ...turn, degrees: 0, flipH: false, flipV: false }, unturned(turn)) });
		else {
			const { areas, lines, place } = caster;
			castShadow(canvas, shadow, { ...caster, ...seenIn(turn, (x, y) => [x, y]), areas: areas.map((parts) => parts.map((points) => points.map(place))), lines: lines.map(({ points, closed }) => ({ closed, points: points.map(place) })), place: same });
		}
}
const NO_SIDES: Sides = { left: 0, top: 0, right: 0, bottom: 0 };
/** Where the picture of a fill lies in the box of its shape. */
function fillFrame({ tile, inset = NO_SIDES, crop = NO_SIDES }: FillPicture, picture: PaintedPicture, { width, height }: PictureSize): Frame {
	if (tile) {
		const [w, h] = [picture.width * tile.scaleX, picture.height * tile.scaleY];
		const { align } = tile;
		const from = (size: number, own: number, start: string, end: string): number => (align.includes(end) ? size - own : align.includes(start) ? 0 : (size - own) / 2);
		return { x: from(width, w, 'l', 'r') + tile.x, y: from(height, h, 't', 'b') + tile.y, w, h };
	}
	const [x, y, w, h] = [width * inset.left, height * inset.top, width * (1 - inset.left - inset.right), height * (1 - inset.top - inset.bottom)];
	const [across, down] = [Math.max(0.001, 1 - crop.left - crop.right), Math.max(0.001, 1 - crop.top - crop.bottom)];
	return { x: x - (crop.left / across) * w, y: y - (crop.top / down) * h, w: w / across, h: h / down };
}

/** Draw a picture with its outline, shadow and glow in a box that starts at the zero point. `whole` is the place of the picture where it is not cropped. */
export function drawPicture(canvas: EmfCanvas, picture: PaintedPicture, whole: Frame, turn: Turn, looks: ShapeLooks): void {
	const { width, height } = turn;
	const box: Point[] = [[0, 0], [width, 0], [width, height], [0, height]];
	const { frame } = looks;
	const stroke: Stroke | undefined = frame?.visible ? strokeOf(frame.color?.rgb ?? '000000', frame.widthPoints, frame.dash, frame.opacity, looks.roundLine === true) : undefined;
	const place = placeOf(turn);
	if (picture.drawing) {
		// The shadow of a metafile is one of its shapes.
		for (const { rgb, opacity, x, y } of looks.shadows) {
			const shade = mix('FFFFFF', rgb, opacity);
			canvas.moved(x, y, () => paintPicture(canvas, { ...picture, tint: () => shade }, [box], whole, false, turn));
		}
	}
	drawBehind(canvas, picture.drawing ? { ...looks, shadows: [] } : looks, { areas: [[box]], lines: [{ points: box, closed: true }], stroke, opacity: 1, place }, turn, picture.clear ? (own) => sampler(picture, whole, false, own) : undefined);
	paintPicture(canvas, picture, [box], whole, false, turn);
	if (stroke) canvas.polygon(box.map(place), undefined, stroke);
}
function strokeOf(rgb: string, width: number, dash: XlsLineDash, opacity: number, round: boolean): Stroke {
	const own = Math.max(0.5, width);
	const lengths = DASHES[dash].map((length) => length * own);
	return { rgb, width: own, ...(lengths.length ? { dash: lengths } : {}), ...(opacity < 0.996 ? { opacity } : {}), ...(round ? {} : { sharp: true }) };
}

/** Draw a shape in a box that starts at the zero point. */
export function drawShape(canvas: EmfCanvas, shape: XlsReadonly<XlsShape>, { width, height }: PictureSize, colorOf: ColorOf, lookOf: (font: number) => Look, looks: ShapeLooks): void {
	const { rotation, flipH, flipV, line } = shape;
	if (shape.kind === 'group') return;
	const turn: Turn = { degrees: rotation, flipH, flipV, width, height };
	const place = placeOf(turn);
	const picture = shape.fill?.visible && looks.picture ? openPicture(looks.picture.data, looks.picture.change) : undefined;
	const plain = fillOf(shape.fill, colorOf);
	// What is left of pictures that cannot be drawn is one colour.
	const fill: Fill | undefined = picture ? { tile: false, rgb: picture.rgb } : plain;
	const stroke = line?.visible && line.opacity > 0.004 ? strokeOf(colorOf(line.color as XlsColor | undefined, '000000'), line.width, line.dash, line.opacity, looks.roundLine === true) : undefined;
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
		const box: Point[] = [[0, 0], [width, 0], [width, height], [0, height]];
		for (const shadow of looks.shadows) {
			// Letters have no outlines here that could be blurred.
			const { there } = shadowWay(shadow, boundsOf(shadow.turns ? box : box.map(place)));
			const map = (point: Point): Point => (shadow.turns ? place(there(unturned(turn)(...point))) : there(point));
			const [x0, y0] = map([0, 0]);
			const lean = (vector: Point): Point => {
				const [x, y] = map(vector);
				return [x - x0, y - y0];
			};
			const cast = letters.map((letter) => {
				const [x, y] = map([letter.x, letter.y]);
				return { ...letter, x, y, across: lean(letter.across), down: lean(letter.down) };
			});
			const share = shadow.opacity * (fill === undefined ? 1 : (shape.fill?.opacity ?? 1));
			const { x, y, w, h } = boundsOf(box.map((point) => map(place(point))));
			const margin = Math.max(w, h) / 4;
			canvas.lettering(cast, fill === undefined && stroke ? undefined : share < 0.996 ? { base: shadow.rgb, opacity: share } : shadow.rgb, fill === undefined && stroke ? { ...stroke, rgb: shadow.rgb } : undefined, { x: x - margin, y: y - margin, w: w + margin * 2, h: h + margin * 2 });
		}
		canvas.lettering(letters, fill, stroke, boundsOf(box.map(place)));
		return;
	}
	const type = shape.type === undefined ? undefined : typeOfPreset(shape.type);
	const outline = outlineOf(shape, type, width, height);
	if (!outline) return;
	const parts = outline.parts.map((part) => ({ ...part, contours: part.contours.map(({ points, closed }) => ({ closed, points: points.map(place) })) }));
	const open = shape.kind === 'line' || shape.kind === 'connector' || (type !== undefined && type >= 32 && type <= 40);
	const filled = fill !== undefined && !open;
	if (looks.shadows.length || looks.glow) {
		const lines = stroke ? outline.parts.flatMap((part) => (part.stroke ? part.contours : [])).filter(({ points }) => points.length > 1) : [];
		const areas = filled ? outline.parts.flatMap((part) => (part.fill ? [part.contours.map(({ points }) => points)] : [])) : [];
		const heads = stroke ? lines.flatMap((item) => headsOf(item, shape, stroke.width)) : [];
		drawBehind(canvas, looks, { areas: [...areas, ...heads.map((head) => [head])], lines, stroke, opacity: shape.fill?.visible ? shape.fill.opacity : 1, place }, turn, picture?.clear ? (own) => sampler(picture, fillFrame(looks.picture!, picture, turn), looks.picture!.tile !== undefined, own) : undefined);
	}
	if (filled) {
		const whole = boundsOf(parts.flatMap(({ contours }) => contours.flatMap(({ points }) => points)));
		const faces = type === undefined ? [] : facesOf(type, parts.flatMap(({ contours }) => contours));
		if (picture) {
			const frame = fillFrame(looks.picture!, picture, turn);
			for (const part of outline.parts) if (part.fill) paintPicture(canvas, picture, part.contours.map(({ points }) => points), frame, looks.picture!.tile !== undefined, turn);
		} else {
			const solid = outline.parts.filter((part) => part.fill).length === 1 && parts.find((part) => part.fill)!.contours.length === 1;
			const effects = { ...(looks.inner ? { shadow: looks.inner } : {}), ...(looks.softEdge && solid ? { softEdge: looks.softEdge } : {}) };
			const base: Fill = !Object.keys(effects).length ? fill : isStyled(fill) ? { ...fill, effects } : { base: fill as PlainFill, opacity: 1, effects };
			const painted = parts.filter((part) => part.fill).map(({ contours }) => contours.map(({ points }) => points));
			// One would see the body through its faces.
			if (faces.length && isStyled(fill) && fill.opacity < 0.996) canvas.area([...(painted[0] ?? []), ...faces.flatMap((face) => face.parts)], base, whole);
			else for (const contours of painted) canvas.area(contours, base, whole);
		}
		for (const face of faces)
			canvas.area(face.parts, isPicture(fill) ? { base: face.shade > 0 ? 'FFFFFF' : '000000', opacity: Math.abs(face.shade) } : shadedFill(fill, face.shade), whole);
	}
	if (stroke)
		for (const { contours, stroke: drawn } of parts)
			for (const { points, closed } of drawn ? contours : []) {
				if (points.length < 2) continue;
				if (closed && points.length > 2) canvas.polygon(points, undefined, stroke);
				else canvas.polyline(points, stroke);
				for (const head of headsOf({ points, closed }, shape, stroke.width)) canvas.polygon(head, stroke.rgb);
			}
	drawText(canvas, shape, outline.text ?? [0, 0, width, height], place, lookOf, filled ? undefined : looks.shadows.at(-1));
}

/** The text of a shape. Excel keeps it upright in a turned shape. */
function drawText(canvas: EmfCanvas, { text, rotation }: XlsReadonly<XlsShape>, [left, top, right, bottom]: readonly [number, number, number, number], place: (point: Point) => Point, lookOf: (font: number) => Look, shadow: Shadow | undefined): void {
	if (!text?.text) return;
	// Without a fill the text throws a shadow of its own.
	const effects = shadow ? { effects: { shadow: { rgb: shadow.rgb, transparency: 1 - shadow.opacity, blur: shadow.blur, distance: Math.hypot(shadow.x, shadow.y), direction: (Math.atan2(shadow.y, shadow.x) * 180) / Math.PI } } } : {};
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
				canvas.text(part, px, py, { ...style(look), ...effects, ...(turned ? { angle: -turned } : {}) });
				x += widthOf(part, look);
			}
			y += heights[i]!;
		});
	const [a, b] = [at(0, 0), at(width, height)];
	canvas.clipped(Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.abs(b[0] - a[0]), Math.abs(b[1] - a[1]), write);
}

/** The filled arrowheads of a line. */
function headsOf({ points, closed }: Contour, { line }: XlsReadonly<XlsShape>, width: number): Point[][] {
	if (closed || points.length < 2) return [];
	const heads = [line?.end && line.end.type !== 'none' ? arrow(points.at(-1)!, points.at(-2)!, width) : [], line?.start && line.start.type !== 'none' ? arrow(points[0]!, points[1]!, width) : []];
	return heads.filter((head) => head.length > 0);
}
function arrow([x, y]: Point, [fromX, fromY]: Point, width: number): Point[] {
	const length = Math.hypot(x - fromX, y - fromY);
	if (!length) return [];
	const [dx, dy] = [(x - fromX) / length, (y - fromY) / length];
	const size = Math.max(3, width * 3);
	return [[x, y], [x - dx * size - (dy * size) / 2, y - dy * size + (dx * size) / 2], [x - dx * size + (dy * size) / 2, y - dy * size - (dx * size) / 2]];
}
