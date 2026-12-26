/**
 * Icons for embedded and linked files: a sheet of paper with a coloured sign for
 * the kind of its contents, and a caption below. They are drawn here and do not
 * resemble the icons of any program.
 *
 * @module object-picture/icon
 */

import { EmfCanvas, textWidth, type Point, type Stroke } from '../chart-picture/emf-canvas.js';
import { mix } from '../chart-picture/paint.js';

export type ObjectIcon =
	| 'workbook'
	| 'chart'
	| 'document'
	| 'presentation'
	| 'drawing'
	| 'pdf'
	| 'text'
	| 'image'
	| 'archive'
	| 'audio'
	| 'video'
	| 'web'
	| 'mail'
	| 'code'
	| 'database'
	| 'program'
	| 'file';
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

const WHITE = 'FFFFFF';
/** Colour of the sign for each kind. */
const COLORS: Readonly<Record<ObjectIcon, string>> = {
	workbook: '2F8F5B',
	chart: '2F8F5B',
	document: '3565A9',
	presentation: 'C96A2B',
	drawing: '6A5AA8',
	pdf: 'B8352F',
	text: '66717E',
	image: '2B8C9B',
	archive: 'A67C1E',
	audio: 'A33E7E',
	video: '4B4FA3',
	web: '2774B8',
	mail: 'B5792A',
	code: '3D7A6E',
	database: '59708A',
	program: '55606C',
	file: '5F6B7A',
};

/** The sign of a kind, on the lower part of a paper whose corner lies at `x`, `y`. */
function drawSign(canvas: EmfCanvas, kind: ObjectIcon, x: number, y: number): void {
	const rgb = COLORS[kind];
	const pale = mix(rgb, WHITE, 0.72);
	const thin: Stroke = { rgb, width: 0.75 };
	const bold: Stroke = { rgb, width: 1.4 };
	const at = (points: readonly Point[]): Point[] => points.map(([a, b]) => [x + a, y + b]);
	const line = (stroke: Stroke, ...points: Point[]): void => canvas.polyline(at(points), stroke);
	const shape = (fill: string | undefined, stroke: Stroke | undefined, ...points: Point[]): void => canvas.polygon(at(points), fill, stroke);
	const box = (left: number, top: number, width: number, height: number, fill: string | undefined, stroke?: Stroke): void => canvas.rect(x + left, y + top, width, height, fill, stroke);
	const disc = (left: number, top: number, across: number, down: number, fill: string | undefined, stroke?: Stroke): void => canvas.ellipse(x + left, y + top, across, down, fill, stroke);
	const signs: Record<ObjectIcon, () => void> = {
		workbook: () => {
			box(3.5, 10, 15, 14, WHITE, thin);
			box(3.5, 10, 15, 3.5, rgb);
			box(3.5, 13.5, 5, 10.5, pale);
			for (const row of [13.5, 17, 20.5]) line(thin, [3.5, row], [18.5, row]);
			for (const column of [8.5, 13.5]) line(thin, [column, 10], [column, 24]);
			box(3.5, 10, 15, 14, undefined, thin);
		},
		chart: () => {
			[6, 10, 4, 13].forEach((height, i) => box(4.5 + i * 3.6, 23.5 - height, 2.7, height, i % 2 ? rgb : pale, thin));
			line(bold, [3, 24], [19, 24]);
		},
		document: () => {
			box(4, 10, 6, 5, pale, thin);
			for (const [i, [from, to]] of ([[12, 18], [12, 18], [4, 18], [4, 18], [4, 13]] as const).entries()) line({ rgb, width: 1.1 }, [from, 10.8 + i * 3.1], [to, 10.8 + i * 3.1]);
		},
		presentation: () => {
			box(3.5, 9.5, 15, 10.5, pale, thin);
			line(bold, [2.5, 9.5], [19.5, 9.5]);
			line(bold, [6.5, 17], [9.5, 14], [12, 15.5], [15.5, 12]);
			line(thin, [11, 20], [11, 22]);
			line(thin, [7.5, 25], [11, 21.5], [14.5, 25]);
		},
		drawing: () => {
			box(3.5, 9.5, 7, 6, pale, thin);
			disc(15.3, 21.3, 3.2, 3.2, pale, thin);
			shape(pale, thin, [7, 18.2], [10, 21.4], [7, 24.6], [4, 21.4]);
			line(thin, [10.5, 12.5], [15.3, 12.5], [15.3, 18.1]);
			line(thin, [7, 15.5], [7, 18.2]);
			line(thin, [10, 21.4], [12.1, 21.4]);
		},
		pdf: () => {
			box(2.5, 12, 17, 9, rgb);
			const letters: Stroke = { rgb: WHITE, width: 1 };
			line(letters, [5, 19.5], [5, 13.7], [7.4, 13.7], [8.2, 14.6], [8.2, 15.8], [7.4, 16.7], [5, 16.7]);
			line(letters, [10, 13.7], [11.7, 13.7], [13, 15.2], [13, 17.8], [11.7, 19.3], [10, 19.3], [10, 13.7]);
			line(letters, [15, 19.7], [15, 13.7], [17.6, 13.7]);
			line(letters, [15, 16.5], [17.2, 16.5]);
		},
		text: () => {
			for (const [i, end] of [18, 15, 18, 17, 11].entries()) line({ rgb, width: 1 }, [4, 10.5 + i * 3.2], [end, 10.5 + i * 3.2]);
		},
		image: () => {
			box(3.5, 10.5, 15, 12.5, pale, thin);
			disc(7.3, 14, 1.6, 1.6, 'F2C230');
			shape(rgb, undefined, [4, 22.6], [9, 17], [11.5, 19.8], [14, 15], [18.1, 21], [18.1, 22.6]);
			box(3.5, 10.5, 15, 12.5, undefined, thin);
		},
		archive: () => {
			for (let i = 0; i < 6; i++) box(i % 2 ? 11 : 8.5, 2 + i * 2.2, 2.5, 2.2, rgb);
			shape(pale, thin, [8.7, 15.5], [13.3, 15.5], [14, 23.5], [8, 23.5]);
			box(10, 19.5, 2, 2.6, WHITE, thin);
		},
		audio: () => {
			disc(6.8, 22, 2.7, 2.1, rgb);
			disc(14.8, 20.3, 2.7, 2.1, rgb);
			line(bold, [9, 22], [9, 11.7], [17, 10], [17, 20.3]);
			line({ rgb, width: 2 }, [9, 12.4], [17, 10.7]);
		},
		video: () => {
			box(3, 10, 16, 13.5, rgb);
			for (let i = 0; i < 5; i++) for (const row of [11, 21]) box(4 + i * 3, row, 1.8, 1.5, WHITE);
			box(4, 13.6, 14, 6.3, pale);
			shape(rgb, undefined, [9.3, 14.3], [13.6, 16.75], [9.3, 19.2]);
		},
		web: () => {
			disc(11, 17, 7.4, 7.4, pale, thin);
			disc(11, 17, 3.3, 7.4, undefined, thin);
			line(thin, [11, 9.6], [11, 24.4]);
			line(thin, [3.6, 17], [18.4, 17]);
			for (const row of [13.3, 20.7]) line(thin, [4.6, row], [17.4, row]);
		},
		mail: () => {
			box(3, 11.5, 16, 11, pale, thin);
			line(thin, [3, 22.5], [9.2, 16.8]);
			line(thin, [19, 22.5], [12.8, 16.8]);
			shape(WHITE, thin, [3, 11.5], [11, 18.3], [19, 11.5]);
		},
		code: () => {
			line(bold, [7.8, 12.5], [4, 17], [7.8, 21.5]);
			line(bold, [14.2, 12.5], [18, 17], [14.2, 21.5]);
			line(bold, [12.4, 11.3], [9.6, 22.7]);
		},
		database: () => {
			box(4.5, 11.5, 13, 11, pale);
			disc(11, 22.5, 6.5, 2.2, pale, thin);
			box(4.9, 19.5, 12.2, 3, pale);
			for (const row of [15.2, 18.8]) line(thin, [4.5, row], [6.4, row + 1.6], [11, row + 2.2], [15.6, row + 1.6], [17.5, row]);
			line(thin, [4.5, 11.5], [4.5, 22.5]);
			line(thin, [17.5, 11.5], [17.5, 22.5]);
			disc(11, 11.5, 6.5, 2.2, WHITE, thin);
		},
		program: () => {
			box(3, 10, 16, 13.5, WHITE, thin);
			box(3, 10, 16, 3.2, rgb);
			for (const left of [13.6, 16]) box(left, 11, 1.4, 1.2, WHITE);
			line(bold, [5.5, 15.5], [8, 17.6], [5.5, 19.7]);
			line(bold, [9.5, 20.3], [13.5, 20.3]);
		},
		file: () => undefined,
	};
	signs[kind]();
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
