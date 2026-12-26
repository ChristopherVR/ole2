/**
 * Icons for embedded and linked files: a plain sheet of paper with a sign for
 * the kind of its contents, and a caption below. They are drawn here and do not
 * resemble the icons of any program.
 *
 * @module object-picture/icon
 */

import { EmfCanvas, textWidth, type Point, type Stroke } from '../chart-picture/emf-canvas.js';

export type ObjectIcon = 'workbook' | 'chart' | 'document' | 'presentation' | 'drawing' | 'file';
export interface PictureSize {
	/** Points. */
	width: number;
	height: number;
}

const TEXT = 8;
const LINE = TEXT * 1.2;
const PAPER = { width: 22, height: 28, fold: 7 };
/** Sizes of the icons Office draws, in points. */
const LEAST = { width: 75, height: 49 };
const MAX_LINES = 3;
const INK: Stroke = { rgb: '5F6B7A', width: 0.75 };
const TINT = 'DCE3EA';

/** Lines of a caption, cut between words or, in a long file name, anywhere. */
function captionLines(caption: string, room: number): string[] {
	const lines: string[] = [];
	let rest = caption.replace(/[\s\u0000-\u001f]+/g, ' ').trim().slice(0, 255);
	const fits = (text: string): boolean => textWidth(text, TEXT) <= room;
	while (rest && lines.length < MAX_LINES) {
		let count = rest.length;
		while (count > 1 && !fits(rest.slice(0, count))) count--;
		if (count < rest.length) {
			if (lines.length === MAX_LINES - 1) {
				while (count > 1 && !fits(`${rest.slice(0, count)}...`)) count--;
				lines.push(`${rest.slice(0, count)}...`);
				break;
			}
			const space = rest.lastIndexOf(' ', count);
			if (space > 0) count = space;
		}
		lines.push(rest.slice(0, count).trim());
		rest = rest.slice(count).trim();
	}
	return lines;
}

function drawSign(canvas: EmfCanvas, kind: ObjectIcon, x: number, y: number): void {
	const line = (a: Point, b: Point): void => canvas.polyline([[x + a[0], y + a[1]], [x + b[0], y + b[1]]], INK);
	if (kind === 'workbook') {
		canvas.rect(x + 4, y + 11, 14, 12, 'FFFFFF', INK);
		canvas.rect(x + 4, y + 11, 14, 3, TINT, INK);
		for (const at of [17, 20]) line([4, at], [18, at]);
		for (const at of [9, 13.5]) line([at, 11], [at, 23]);
	} else if (kind === 'chart') {
		line([4, 10], [4, 23]);
		line([4, 23], [18, 23]);
		[7, 4, 9].forEach((height, i) => canvas.rect(x + 5.5 + i * 4, y + 23 - height, 3, height, TINT, INK));
	} else if (kind === 'presentation') {
		canvas.rect(x + 4, y + 11, 14, 10, TINT, INK);
		line([11, 21], [11, 24]);
		line([8, 24], [14, 24]);
	} else if (kind === 'drawing') {
		canvas.rect(x + 4, y + 11, 6, 5, TINT, INK);
		canvas.ellipse(x + 15, y + 21, 3, 3, TINT, INK);
		canvas.polyline([[x + 10, y + 13.5], [x + 15, y + 13.5], [x + 15, y + 18]], INK);
	} else if (kind === 'document') for (const [i, end] of [18, 18, 18, 18, 12].entries()) line([4, 11 + i * 3], [end, 11 + i * 3]);
}

/** Draw an icon with its caption, in the middle of a picture in the proportions of `shape`. */
export function drawIcon(kind: ObjectIcon, caption: string, linked = false, shape?: PictureSize): Uint8Array {
	const lines = captionLines(caption, Math.min(140, Math.max(LEAST.width, textWidth(caption, TEXT) > 200 ? 140 : 105)) - 4);
	const text = Math.max(0, ...lines.map((line) => textWidth(line, TEXT)));
	let [width, height] = [Math.max(LEAST.width, Math.ceil(text + 4)), Math.max(LEAST.height, Math.ceil(PAPER.height + 5 + lines.length * LINE))];
	const own = { width, height };
	if (shape && shape.width > 0 && shape.height > 0) {
		const ratio = Math.max(0.05, Math.min(20, shape.width / shape.height));
		if (width / height < ratio) width = height * ratio;
		else height = width / ratio;
	}
	const canvas = new EmfCanvas(width, height);
	const [x, y] = [(width - PAPER.width) / 2, (height - own.height) / 2 + 1.5];
	const { width: w, height: h, fold } = PAPER;
	canvas.polygon([[x, y], [x + w - fold, y], [x + w, y + fold], [x + w, y + h], [x, y + h]], 'FFFFFF', INK);
	canvas.polygon([[x + w - fold, y], [x + w, y + fold], [x + w - fold, y + fold]], TINT, INK);
	drawSign(canvas, kind, x, y);
	if (linked) {
		// An arrow in the lower left corner, as for a reference to something elsewhere.
		const [a, b] = [x - 3, y + h - 8];
		canvas.rect(a, b, 9, 9, 'FFFFFF', INK);
		canvas.polyline([[a + 2, b + 7], [a + 2, b + 4], [a + 6, b + 4]], INK);
		canvas.polygon([[a + 5, b + 1.8], [a + 8, b + 4], [a + 5, b + 6.2]], INK.rgb);
	}
	lines.forEach((line, i) => canvas.text(line, width / 2, y + h + 2.5 + TEXT * 0.85 + i * LINE, { size: TEXT, align: 'center' }));
	return canvas.toBytes();
}
