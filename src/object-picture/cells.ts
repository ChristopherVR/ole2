/**
 * Draws the cells of a worksheet as Excel shows them in the picture of an
 * embedded workbook: values in their formats, fonts, fills, borders and grid
 * lines, with the charts and bitmaps that lie on the sheet.
 *
 * @module object-picture/cells
 */

import { bitmapFile } from '../chart-picture/bitmap.js';
import { EmfCanvas, textWidth, type Point, type Stroke } from '../chart-picture/emf-canvas.js';
import { chartSource } from '../chart-picture/source.js';
import { paintChart } from '../chart-picture/index.js';
import type { Fill } from '../chart-picture/paint.js';
import { SheetGrid } from '../legacy-excel-anchor.js';
import { formatValue } from '../legacy-excel-calc-format.js';
import type { XlsChart } from '../legacy-excel-chart-read.js';
import { viewOf } from '../legacy-excel-stream-model.js';
import type { XlsBorderEdge, XlsBorderStyle, XlsCell, XlsColor, XlsFill, XlsFillPattern, XlsFont, XlsRange, XlsSheet, XlsWorkbook, XlsXf } from '../legacy-excel-workbook-types.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from '../xls-document.js';
import { recordsOf, streamOf } from '../xls-objects.js';
import type { PictureSize } from './icon.js';

/** What Excel shows of a sheet without contents. */
const EMPTY: XlsRange = { firstRow: 0, lastRow: 9, firstCol: 0, lastCol: 6 };
/** The largest picture Word and PowerPoint take, in points. */
const MAX_SIDE = 1584;
const MAX_CELLS = 20000;
const OLE_SIZE = 0x00de;
const GRID: Stroke = { rgb: 'E0E0E0', width: 0.5 };
const PAD = 1.8;
/** Colours of the default theme, by the number a cell format uses. */
const THEME = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
const LINES: Readonly<Record<XlsBorderStyle, { width: number; dash?: readonly number[] }>> = {
	hair: { width: 0.5, dash: [0.75, 0.75] },
	thin: { width: 0.75 },
	medium: { width: 1.5 },
	thick: { width: 2.25 },
	double: { width: 0.75 },
	dotted: { width: 0.75, dash: [1.5, 1.5] },
	dashed: { width: 0.75, dash: [3, 1.5] },
	mediumDashed: { width: 1.5, dash: [6.75, 2.25] },
	dashDot: { width: 0.75, dash: [6.75, 2.25, 2.25, 2.25] },
	mediumDashDot: { width: 1.5, dash: [6.75, 2.25, 2.25, 2.25] },
	dashDotDot: { width: 0.75, dash: [6.75, 2.25, 2.25, 2.25, 2.25, 2.25] },
	mediumDashDotDot: { width: 1.5, dash: [6.75, 2.25, 2.25, 2.25, 2.25, 2.25] },
	slantDashDot: { width: 1.5, dash: [8.25, 1.5, 3.75, 1.5] },
};
/** Rows of the fill patterns; set bits show the pattern colour. */
const PATTERNS: Partial<Record<XlsFillPattern, readonly number[]>> = {
	mediumGray: [0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55],
	darkGray: [0xee, 0xbb, 0xee, 0xbb, 0xee, 0xbb, 0xee, 0xbb],
	lightGray: [0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22],
	darkHorizontal: [0xff, 0xff, 0, 0, 0xff, 0xff, 0, 0],
	darkVertical: [0xcc, 0xcc, 0xcc, 0xcc, 0xcc, 0xcc, 0xcc, 0xcc],
	darkDown: [0xcc, 0x66, 0x33, 0x99, 0xcc, 0x66, 0x33, 0x99],
	darkUp: [0x33, 0x66, 0xcc, 0x99, 0x33, 0x66, 0xcc, 0x99],
	darkGrid: [0x99, 0x66, 0x66, 0x99, 0x99, 0x66, 0x66, 0x99],
	darkTrellis: [0xff, 0x66, 0xff, 0x99, 0xff, 0x66, 0xff, 0x99],
	lightHorizontal: [0xff, 0, 0, 0, 0xff, 0, 0, 0],
	lightVertical: [0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88, 0x88],
	lightDown: [0x88, 0x44, 0x22, 0x11, 0x88, 0x44, 0x22, 0x11],
	lightUp: [0x11, 0x22, 0x44, 0x88, 0x11, 0x22, 0x44, 0x88],
	lightGrid: [0xff, 0x88, 0x88, 0x88, 0xff, 0x88, 0x88, 0x88],
	lightTrellis: [0x88, 0x55, 0x22, 0x55, 0x88, 0x55, 0x22, 0x55],
	gray125: [0x88, 0, 0x22, 0, 0x88, 0, 0x22, 0],
	gray0625: [0x80, 0, 0x08, 0, 0x80, 0, 0x08, 0],
};

const tinted = (rgb: string, tint = 0): string =>
	(rgb.match(/../g) ?? [])
		.map((part) => {
			const value = Number.parseInt(part, 16);
			return Math.round(tint < 0 ? value * (1 + tint) : value + (255 - value) * tint).toString(16).padStart(2, '0');
		})
		.join('')
		.toUpperCase();

interface Area {
	x: number;
	y: number;
	w: number;
	h: number;
}
type Look = Pick<XlsFont, 'name' | 'size' | 'bold' | 'italic' | 'underline' | 'strike' | 'script'> & { rgb: string };
interface Piece {
	text: string;
	look: Look;
}
const isWide = (code: number): boolean => code >= 0x2e80;

class CellPicture {
	readonly #book: XlsWorkbook;
	readonly #own: XlsReadonly<XlsSheet>;
	readonly #xs: number[] = [0];
	readonly #ys: number[] = [0];
	readonly #cells = new Map<number, XlsReadonly<XlsCell>>();
	readonly #range: XlsRange;
	readonly #formats: readonly (number | undefined)[];
	readonly #rowFormats: ReadonlyMap<number, number>;
	readonly #merged = new Map<number, XlsRange>();
	/** Vertical grid lines that text runs over, by row and the column before them. */
	readonly #crossed = new Set<number>();
	readonly #canvas: EmfCanvas;
	readonly #grid: SheetGrid;

	constructor(
		readonly document: XlsDocument,
		readonly sheet: XlsSheetNode,
		shape: PictureSize | undefined,
	) {
		this.#book = document.workbook as XlsWorkbook;
		const own = (this.#own = sheet.snapshot);
		const stream = streamOf(document);
		const grid = new SheetGrid(stream.globals, recordsOf(stream, sheet.index));
		const wanted = shownRange(document, sheet, grid);
		let { lastRow, lastCol } = wanted;
		for (let col = wanted.firstCol; col <= lastCol; col++) {
			const next = this.#xs.at(-1)! + grid.width(col);
			if (next > MAX_SIDE && col > wanted.firstCol) lastCol = col - 1;
			else this.#xs.push(Math.min(next, MAX_SIDE));
		}
		for (let row = wanted.firstRow; row <= lastRow; row++) {
			const next = this.#ys.at(-1)! + grid.height(row);
			if ((next > MAX_SIDE || (row - wanted.firstRow) * (lastCol - wanted.firstCol + 1) > MAX_CELLS) && row > wanted.firstRow) lastRow = row - 1;
			else this.#ys.push(Math.min(next, MAX_SIDE));
		}
		this.#range = { ...wanted, lastRow, lastCol };
		for (const cell of own.cells) this.#cells.set(cell.row * 256 + cell.col, cell);
		const formats: (number | undefined)[] = [];
		for (const { firstCol, lastCol: end, xf } of own.columns) for (let col = firstCol; col <= Math.min(255, end); col++) formats[col] = xf;
		this.#formats = formats;
		this.#rowFormats = new Map(own.rows.flatMap(({ row, xf }) => (xf === undefined ? [] : [[row, xf] as const])));
		for (const merge of own.merges) {
			if ((merge.lastRow - merge.firstRow + 1) * (merge.lastCol - merge.firstCol + 1) > MAX_CELLS) continue;
			for (let row = merge.firstRow; row <= merge.lastRow; row++) for (let col = merge.firstCol; col <= merge.lastCol; col++) this.#merged.set(row * 256 + col, merge);
		}
		let [width, height] = [Math.max(3, this.#xs.at(-1)! + 0.75), Math.max(3, this.#ys.at(-1)! + 0.75)];
		// Space below or beside the cells keeps their proportions in a frame of other ones.
		if (shape && shape.width > 0 && shape.height > 0) [width, height] = [Math.max(width, Math.min(MAX_SIDE, (height * shape.width) / shape.height)), Math.max(height, Math.min(MAX_SIDE, (width * shape.height) / shape.width))];
		this.#canvas = new EmfCanvas(width, height);
		this.#grid = grid;
	}

	#color(color: XlsColor | undefined, automatic: string): string {
		if (!color || (color.auto && !color.rgb)) return automatic;
		const { rgb, theme, tint, index } = color;
		if (theme !== undefined) return tinted(THEME[theme] ?? automatic, tint);
		return tinted(rgb ?? (index !== undefined && index < 64 ? (this.#book.palette[index] ?? automatic) : automatic), rgb ? tint : 0);
	}
	#xf(row: number, col: number): XlsXf | undefined {
		return this.#book.xfs[this.#cells.get(row * 256 + col)?.xf ?? this.#rowFormats.get(row) ?? this.#formats[col] ?? 15];
	}
	#fill({ pattern, fg, bg }: XlsFill): Fill | undefined {
		if (pattern === 'none') return undefined;
		const [front, back] = [this.#color(fg, '000000'), this.#color(bg, 'FFFFFF')];
		const rows = PATTERNS[pattern];
		return rows ? { rows, rgb: front, back } : pattern === 'solid' ? this.#color(fg, 'FFFFFF') : back;
	}
	/** Place of cells in the picture, cut off at its edges. */
	#area({ firstRow, lastRow, firstCol, lastCol }: XlsRange): Area {
		const at = (list: readonly number[], i: number): number => list[Math.max(0, Math.min(list.length - 1, i))]!;
		const [x, y] = [at(this.#xs, firstCol - this.#range.firstCol), at(this.#ys, firstRow - this.#range.firstRow)];
		const [right, bottom] = [at(this.#xs, lastCol + 1 - this.#range.firstCol), at(this.#ys, lastRow + 1 - this.#range.firstRow)];
		if (!this.#own.view.rightToLeft) return { x, y, w: right - x, h: bottom - y };
		return { x: this.#xs.at(-1)! - right, y, w: right - x, h: bottom - y };
	}

	draw(): Uint8Array {
		const { firstRow, lastRow, firstCol, lastCol } = this.#range;
		const blocks: { row: number; col: number; area: Area; xf: XlsXf | undefined; range: XlsRange }[] = [];
		for (let row = firstRow; row <= lastRow; row++)
			for (let col = firstCol; col <= lastCol; col++) {
				const merge = this.#merged.get(row * 256 + col);
				// A merged range that starts outside the picture is drawn from its first visible cell.
				if (merge && (row !== Math.max(firstRow, merge.firstRow) || col !== Math.max(firstCol, merge.firstCol))) continue;
				const range = merge ?? { firstRow: row, lastRow: row, firstCol: col, lastCol: col };
				const area = this.#area(range);
				if (area.w > 0 && area.h > 0) blocks.push({ row: range.firstRow, col: range.firstCol, area, xf: this.#xf(range.firstRow, range.firstCol), range });
			}
		for (const { area, xf } of blocks) {
			const fill = xf && this.#fill(xf.fill);
			if (fill !== undefined) this.#canvas.rect(area.x, area.y, area.w, area.h, fill);
		}
		const texts = blocks.map((block) => this.#text(block));
		if (this.#own.view.showGridLines)
			for (const { row, area, xf, range } of blocks) {
				if (xf && xf.fill.pattern !== 'none') continue;
				const [right, bottom] = [area.x + area.w, area.y + area.h];
				if (!this.#crossed.has(row * 256 + range.lastCol)) this.#canvas.polyline([[right, area.y], [right, bottom]], GRID);
				this.#canvas.polyline([[area.x, bottom], [right, bottom]], GRID);
				if (range.firstCol <= firstCol) this.#canvas.polyline([[area.x, area.y], [area.x, bottom]], GRID);
				if (range.firstRow <= firstRow) this.#canvas.polyline([[area.x, area.y], [right, area.y]], GRID);
			}
		for (const draw of texts) draw?.();
		for (let row = firstRow; row <= lastRow; row++)
			for (let col = firstCol; col <= lastCol; col++) if (this.#cells.has(row * 256 + col) || this.#rowFormats.has(row) || this.#formats[col] !== undefined) this.#borders(row, col);
		this.#objects();
		return this.#canvas.toBytes();
	}
	#borders(row: number, col: number): void {
		const border = this.#xf(row, col)?.border;
		if (!border) return;
		const merge = this.#merged.get(row * 256 + col);
		const { x, y, w, h } = this.#area({ firstRow: row, lastRow: row, firstCol: col, lastCol: col });
		if (!w || !h) return;
		const line = (edge: XlsBorderEdge | undefined, a: Point, b: Point, side: Point): void => {
			if (!edge) return;
			const { width, dash } = LINES[edge.style];
			const stroke: Stroke = { rgb: this.#color(edge.color, '000000'), width, ...(dash ? { dash } : {}) };
			const shifts = edge.style === 'double' ? [-0.75, 0.75] : [0];
			for (const by of shifts) this.#canvas.polyline([[a[0] + side[0] * by, a[1] + side[1] * by], [b[0] + side[0] * by, b[1] + side[1] * by]], stroke);
		};
		// Lines inside a merged range are not shown.
		if (!merge || row === merge.firstRow) line(border.top, [x, y], [x + w, y], [0, 1]);
		if (!merge || row === merge.lastRow) line(border.bottom, [x, y + h], [x + w, y + h], [0, 1]);
		if (!merge || col === merge.firstCol) line(border.left, [x, y], [x, y + h], [1, 0]);
		if (!merge || col === merge.lastCol) line(border.right, [x + w, y], [x + w, y + h], [1, 0]);
		if (border.diagonalDown) line(border.diagonal, [x, y], [x + w, y + h], [1, 0]);
		if (border.diagonalUp) line(border.diagonal, [x, y + h], [x + w, y], [1, 0]);
	}

	// --- text -------------------------------------------------------------------

	#look(font: XlsFont | undefined, own?: XlsColor): Look {
		const { name = 'Arial', size = 10, bold = false, italic = false, underline = 'none', strike = false, script = 'none' } = font ?? {};
		return { name, size, bold, italic, underline, strike, script, rgb: this.#color(own ?? font?.color, '000000') };
	}
	/** Text of a cell as shown, and how it is aligned without a setting of its own. */
	#shown(cell: XlsReadonly<XlsCell>, format: string): { text: string; side: 'left' | 'right' | 'center'; number?: number } | undefined {
		const { value, formula } = cell;
		const { showFormulas, showZeros } = this.#own.view;
		if (showFormulas && formula !== undefined) return { text: `=${formula}`, side: 'left' };
		if (value === null || value === '') return undefined;
		if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', side: 'center' };
		if (typeof value === 'object') return { text: value.error, side: 'center' };
		if (typeof value === 'number' && value === 0 && !showZeros) return undefined;
		let text = String(value);
		try {
			text = formatValue(value, format, this.#book.date1904);
		} catch {
			// A format this package cannot apply shows the plain value.
		}
		return typeof value === 'number' ? { text, side: 'right', number: value } : { text, side: 'left' };
	}
	#width(text: string, { size, bold, name, script }: Look): number {
		return textWidth(text, script === 'none' ? size : size * 0.65, bold, name);
	}
	/** Lines of a text, split at its own breaks and, with `room`, between words. */
	#lines(pieces: readonly Piece[], room: number | undefined): Piece[][] {
		const lines: Piece[][] = [[]];
		let used = 0;
		const next = (): void => {
			lines.push([]);
			used = 0;
		};
		for (const { text, look } of pieces)
			for (const [i, part] of text.split(/\r\n|[\r\n]/).entries()) {
				if (i) next();
				if (room === undefined) {
					lines.at(-1)!.push({ text: part, look });
					continue;
				}
				for (const word of part.match(/\s*[^\s\u2e80-\uffff]+|\s*[\u2e80-\uffff]|\s+$/g) ?? []) {
					let own = word;
					if (used && used + this.#width(own, look) > room) {
						next();
						own = own.trimStart();
					}
					// A word wider than the cell is cut.
					while (!used && own.length > 1 && this.#width(own, look) > room && lines.length < 200) {
						let count = own.length - 1;
						while (count > 1 && this.#width(own.slice(0, count), look) > room) count--;
						lines.at(-1)!.push({ text: own.slice(0, count), look });
						own = own.slice(count);
						next();
					}
					lines.at(-1)!.push({ text: own, look });
					used += this.#width(own, look);
				}
			}
		return lines.slice(0, 200);
	}
	/** Prepares the text of a cell; it is drawn after the grid lines, which it can run over. */
	#text({ row, col, area, xf, range }: { row: number; col: number; area: Area; xf: XlsXf | undefined; range: XlsRange }): (() => void) | undefined {
		const cell = this.#cells.get(row * 256 + col);
		const shown = cell && xf && this.#shown(cell, xf.numFmt);
		if (!cell || !shown || !xf) return undefined;
		const { alignment } = xf;
		const font = this.#book.fonts[xf.font];
		const base = this.#look(font, xf.fontColor);
		const wrap = alignment.wrap || ['justify', 'distributed'].includes(alignment.horizontal) || ['justify', 'distributed'].includes(alignment.vertical);
		const side = { general: shown.side, left: 'left', fill: 'left', justify: 'left', center: 'center', centerContinuous: 'center', distributed: 'center', right: 'right' }[alignment.horizontal] as 'left' | 'right' | 'center';
		const inset = PAD + alignment.indent * base.size * 0.9;
		const room = Math.max(1, area.w - PAD - inset);
		let { text } = shown;
		const turned = alignment.rotation === 255 ? 0 : alignment.rotation > 90 ? 90 - alignment.rotation : alignment.rotation;
		if (shown.number !== undefined && !turned && !alignment.shrinkToFit) text = fitted(shown.number, text, xf.numFmt, (value) => this.#width(value, base) <= room + PAD, room / Math.max(1, this.#width('#', base)));
		if (alignment.horizontal === 'fill' && text) text = text.repeat(Math.max(1, Math.min(200, Math.floor(room / Math.max(1, this.#width(text, base))))));
		if (!text) return undefined;
		const { richText } = cell;
		const pieces: Piece[] = typeof cell.value === 'string' && richText?.length && text === cell.value ? runs(text, richText, (index) => (index === undefined ? base : this.#look(this.#book.fonts[index]))) : [{ text, look: base }];
		if (alignment.rotation === 255) {
			const letters = [...text].slice(0, 100);
			const height = letters.length * base.size * 1.15;
			const top = alignment.vertical === 'top' ? area.y : alignment.vertical === 'center' ? area.y + (area.h - height) / 2 : area.y + area.h - height;
			return () => this.#canvas.clipped(area.x, area.y, area.w, area.h, () => letters.forEach((letter, i) => this.#canvas.text(letter, area.x + area.w / 2, top + base.size * (0.95 + i * 1.15), { ...style(base), align: 'center' })));
		}
		if (turned) return () => this.#turnedText(text, base, turned, area, alignment.vertical);
		const lines = this.#lines(pieces, wrap ? room : undefined);
		const widths = lines.map((line) => line.reduce((sum, piece) => sum + this.#width(piece.text, piece.look), 0));
		const widest = Math.max(...widths);
		const shrink = alignment.shrinkToFit && !wrap && widest > room ? room / widest : 1;
		const clip = { ...area };
		if (!wrap && shrink === 1 && widest > room && typeof cell.value === 'string') this.#spill(row, range, side, widest + inset + PAD, clip);
		const heights = lines.map((line) => Math.max(base.size, ...line.map((piece) => piece.look.size)) * 1.2 * shrink);
		const height = heights.reduce((sum, value) => sum + value, 0);
		const { vertical } = alignment;
		const top = vertical === 'top' || vertical === 'justify' || (wrap && height > area.h) ? area.y + 0.75 : vertical === 'center' || vertical === 'distributed' ? area.y + (area.h - height) / 2 : area.y + area.h - height;
		return () =>
			this.#canvas.clipped(clip.x, clip.y, clip.w, clip.h, () => {
				let y = top;
				lines.forEach((line, i) => {
					const width = widths[i]! * shrink;
					let x = side === 'left' ? area.x + inset : side === 'right' ? area.x + area.w - inset - width : area.x + (area.w - width) / 2;
					for (const { text: part, look } of line) {
						const raise = look.script === 'superscript' ? look.size * 0.33 : look.script === 'subscript' ? -look.size * 0.12 : 0;
						this.#canvas.text(part, x, y + heights[i]! * 0.79 - raise, style(look, shrink));
						x += this.#width(part, look) * shrink;
					}
					y += heights[i]!;
				});
			});
	}
	/** Lets text run over empty cells beside its own, and drops the grid lines it crosses. */
	#spill(row: number, range: XlsRange, side: 'left' | 'right' | 'center', width: number, clip: Area): void {
		const { firstCol, lastCol } = this.#range;
		const free = (col: number): boolean => {
			const cell = this.#cells.get(row * 256 + col);
			return !this.#merged.has(row * 256 + col) && (!cell || cell.value === null || cell.value === '');
		};
		const over = Math.max(0, width - clip.w) / (side === 'center' ? 2 : 1);
		const go = (step: 1 | -1): number => {
			let gained = 0;
			for (let col = step > 0 ? range.lastCol + 1 : range.firstCol - 1; gained < over && col >= firstCol && col <= lastCol && free(col); col += step) {
				this.#crossed.add(row * 256 + (step > 0 ? col - 1 : col));
				gained += this.#grid.width(col);
			}
			return gained;
		};
		if (range.lastRow > range.firstRow || range.lastCol > range.firstCol) return;
		const mirrored = this.#own.view.rightToLeft;
		const right = side === 'right' ? 0 : go(mirrored ? -1 : 1);
		const left = side === 'left' ? 0 : go(mirrored ? 1 : -1);
		clip.x -= left;
		clip.w += left + right;
	}
	#turnedText(text: string, look: Look, angle: number, { x, y, w, h }: Area, vertical: string): void {
		const width = this.#width(text, look);
		const turn = (angle * Math.PI) / 180;
		const [across, down] = [Math.sin(turn) * look.size, Math.cos(turn) * look.size];
		const height = Math.abs(Math.sin(turn)) * width + Math.abs(down);
		const top = vertical === 'top' ? y : vertical === 'center' ? y + (h - height) / 2 : y + h - height;
		// The middle of the text line lies in the middle of the cell.
		const at: Point = [x + w / 2 + across * 0.35, top + height / 2 + down * 0.35];
		this.#canvas.clipped(x, y, w, h, () => this.#canvas.text(text, at[0], at[1], { ...style(look), align: 'center', angle }));
	}

	// --- objects ----------------------------------------------------------------

	#objects(): void {
		const { sheet } = this;
		const [left, top] = [this.#offset(this.#range.firstCol, (i) => this.#grid.width(i)), this.#offset(this.#range.firstRow, (i) => this.#grid.height(i))];
		const place = (bounds: { left: number; top: number; width: number; height: number } | undefined, draw: (width: number, height: number) => void): void => {
			if (bounds && bounds.width > 1 && bounds.height > 1) this.#canvas.moved(bounds.left - left, bounds.top - top, () => draw(bounds.width, bounds.height));
		};
		for (const picture of sheet.pictures) {
			const { hidden, format, rotation, crop } = picture.snapshot;
			const data = hidden || rotation || (format !== 'png' && format !== 'bmp') ? undefined : picture.data;
			const image = data && bitmapFile(data);
			if (!image) continue;
			const { left: l = 0, top: t = 0, right: r = 0, bottom: b = 0 } = crop ?? {};
			const part = [image.width * Math.max(0, l), image.height * Math.max(0, t), image.width * (1 - Math.max(0, l) - Math.max(0, r)), image.height * (1 - Math.max(0, t) - Math.max(0, b))] as const;
			place(picture.bounds, (width, height) => this.#canvas.image(image, part, 0, 0, width, height));
		}
		for (const chart of sheet.charts) {
			if (chart.snapshot.hidden) continue;
			place(chart.bounds, (width, height) => paintChart(this.#canvas, chartSource(this.document, chart.snapshot as XlsChart), width, height));
		}
	}
	#offset(count: number, size: (i: number) => number): number {
		let sum = 0;
		for (let i = 0; i < count; i++) sum += size(i);
		return sum;
	}
}

const style = (look: Look, shrink = 1) => ({
	size: (look.script === 'none' ? look.size : look.size * 0.65) * shrink,
	bold: look.bold,
	italic: look.italic,
	underline: look.underline !== 'none',
	strikethrough: look.strike,
	face: look.name,
	rgb: look.rgb,
});
/** Pieces of a rich text. */
function runs(text: string, list: readonly { readonly start: number; readonly font: number }[], look: (font: number | undefined) => Look): Piece[] {
	const cuts = [{ start: 0, font: undefined as number | undefined }, ...list.map(({ start, font }) => ({ start, font }))];
	return cuts.flatMap(({ start, font }, i) => {
		const part = text.slice(start, cuts[i + 1]?.start ?? text.length);
		return part ? [{ text: part, look: look(font) }] : [];
	});
}
/** A number that fits its cell: fewer digits in the General format, otherwise number signs. */
function fitted(value: number, text: string, format: string, fits: (text: string) => boolean, signs: number): string {
	if (fits(text)) return text;
	if (/^general$/i.test(format)) {
		for (let digits = 10; digits > 0; digits--) {
			const short = Number(value.toPrecision(digits));
			const next = Math.abs(short) >= 1e11 || (short !== 0 && Math.abs(short) < 1e-4) ? short.toExponential().replace(/e([+-])(\d)$/, 'E$10$2').replace('e', 'E') : String(short);
			// Digits before the point cannot be left out.
			if (Math.trunc(short) !== Math.trunc(value) && !/E/.test(next) && Math.abs(short - value) >= 1) break;
			if (fits(next)) return next;
		}
	}
	return '#'.repeat(Math.max(1, Math.min(255, Math.floor(signs))));
}

/** The cells the picture of an embedded sheet shows: those chosen for it, or all that are used. */
function shownRange(document: XlsDocument, sheet: XlsSheetNode, grid: SheetGrid): XlsRange {
	const chosen = streamOf(document).globals.find((record) => record.op === OLE_SIZE)?.data;
	if (chosen && chosen.length >= 8) {
		const view = viewOf(chosen);
		const range = { firstRow: view.getUint16(2, true), lastRow: view.getUint16(4, true), firstCol: chosen[6]!, lastCol: chosen[7]! };
		if (range.lastRow >= range.firstRow && range.lastCol >= range.firstCol) return range;
	}
	const range = { firstRow: Infinity, lastRow: -1, firstCol: Infinity, lastCol: -1 };
	const add = (row: number, col: number, lastRow = row, lastCol = col): void => {
		range.firstRow = Math.min(range.firstRow, row);
		range.lastRow = Math.max(range.lastRow, lastRow);
		range.firstCol = Math.min(range.firstCol, col);
		range.lastCol = Math.max(range.lastCol, lastCol);
	};
	for (const { row, col } of sheet.snapshot.cells) add(row, col);
	for (const { bounds } of [...sheet.charts, ...sheet.pictures, ...sheet.shapes]) {
		if (!bounds) continue;
		const { from, to } = grid.locate(bounds, 'free');
		add(from.row, from.col, to.row, to.col);
	}
	return range.lastRow < 0 ? EMPTY : range;
}

/** Draw the used cells of a worksheet as an enhanced metafile. */
export const drawCells = (document: XlsDocument, sheet: XlsSheetNode, shape?: PictureSize): Uint8Array => new CellPicture(document, sheet, shape).draw();
