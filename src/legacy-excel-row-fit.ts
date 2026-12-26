/**
 * Heights of rows that have none of their own. Excel works them out when it opens a file:
 * the row is as high as its highest cell needs at the screen resolution of the computer.
 * The rules here were found by comparing with Excel 16.
 *
 * @module legacy-excel-row-fit
 */
import { fontHeights, type XlsFontHeights } from './legacy-excel-font-heights.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { viewOf } from './legacy-excel-stream-model.js';
import type { XlsCell, XlsFont, XlsSheet, XlsWorkbook, XlsXf } from './legacy-excel-workbook-types.js';

export interface XlsRowFitOptions {
	/** Screen resolution of the computer that opens the file: 96 at a scale of 100 %, 144 at 150 %. */
	dpi?: number;
	/** Width of a text without line breaks in pixels. Needed for wrapped and turned texts. */
	measureText?: (text: string, font: XlsFont, pixels: number) => number;
	/** Heights of a font at a size in pixels, for fonts that this package does not know. */
	fontHeights?: (font: XlsFont, pixels: number) => XlsFontHeights | undefined;
	/** First and last row to work out; all rows with cells or a row format unless given. */
	firstRow?: number;
	lastRow?: number;
}

export interface XlsFittedRow {
	row: number;
	/** In points; undefined when something needed is not known. */
	height?: number;
	/**
	 * Why the height is not known or can differ from the one in Excel: a font without
	 * known heights, a wrapped or turned text, or raised, lowered or accounting underlined text.
	 */
	reason?: 'font' | 'wrapped-text' | 'turned-text' | 'text-effect';
}

/** Above and below the base line of a line of text. */
interface Line {
	up: number;
	down: number;
}

const MAX_HEIGHT = 409.5;
/** Excel does not use the heights of Windows for smaller text. */
const MIN_SIZE = 6;
const WRAPS = new Set(['justify', 'distributed']);
const THICK = new Set(['thick', 'double']);
const HEAVY = new Set(['thick', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot']);

export function fitRows(workbook: XlsWorkbook, sheet: XlsSheet, options: XlsRowFitOptions = {}): XlsFittedRow[] {
	return new RowFit(workbook, sheet, options).run();
}

class RowFit {
	readonly #dpi: number;
	readonly #lines = new Map<number, Line & { exact: boolean } | undefined>();
	#reason: XlsFittedRow['reason'];

	constructor(
		private readonly workbook: XlsWorkbook,
		private readonly sheet: XlsSheet,
		private readonly options: XlsRowFitOptions,
	) {
		this.#dpi = options.dpi ?? 96;
		if (!Number.isFinite(this.#dpi) || this.#dpi < 48 || this.#dpi > 960) throw new RangeError('dpi');
	}

	run(): XlsFittedRow[] {
		const { sheet } = this;
		const rows = new Map<number, XlsCell[]>();
		for (const cell of sheet.cells) {
			const list = rows.get(cell.row);
			if (list) list.push(cell);
			else rows.set(cell.row, [cell]);
		}
		const formats = new Map(sheet.rows.map((row) => [row.row, row]));
		for (const { row } of sheet.rows) if (!rows.has(row)) rows.set(row, []);
		const { firstRow = 0, lastRow = 65535 } = this.options;
		const merged = new Set<XlsCell>();
		for (const { firstRow: top, lastRow: end, firstCol, lastCol } of sheet.merges)
			for (let row = top; row <= end; row++)
				for (const cell of rows.get(row) ?? []) if (cell.col >= firstCol && cell.col <= lastCol) merged.add(cell);
		const out: XlsFittedRow[] = [];
		for (const [row, cells] of [...rows].sort(([a], [b]) => a - b)) {
			const info = formats.get(row);
			if (row < firstRow || row > lastRow || info?.customHeight) continue;
			this.#reason = undefined;
			const own = this.#row(cells, info?.xf, merged);
			if (own === undefined) {
				out.push({ row, reason: this.#reason ?? 'font' });
				continue;
			}
			const pixels = own + this.#borders(rows.get(row - 1), cells, rows.get(row + 1));
			const height = Math.min(MAX_HEIGHT, (pixels * 72) / this.#dpi);
			out.push({ row, height, ...(this.#reason ? { reason: this.#reason } : {}) });
		}
		return out;
	}

	#row(cells: readonly XlsCell[], rowFormat: number | undefined, merged: ReadonlySet<XlsCell>): number | undefined {
		// Row and column formats count for the cells that are not stored.
		const taken = new Set(cells.map(({ col }) => col));
		const formats = new Set<number>([0]);
		if (rowFormat !== undefined) formats.add(rowFormat);
		else for (const { firstCol, lastCol, xf } of this.sheet.columns) if (range(firstCol, lastCol).some((col) => !taken.has(col))) formats.add(xf);
		let up = 0;
		let down = 0;
		let block = 0;
		for (const xf of formats) {
			const line = this.#fontLine(this.workbook.xfs[xf]?.font ?? 0);
			if (!line) return undefined;
			up = Math.max(up, line.up);
			down = Math.max(down, line.down);
		}
		for (const cell of cells) {
			const format = this.workbook.xfs[cell.xf];
			if (!format) continue;
			const turned = format.alignment.rotation !== 0 && typeof cell.value === 'string' && !merged.has(cell);
			const lines = this.#cellLines(cell, format, merged.has(cell) || turned);
			if (!lines) return undefined;
			if (turned) {
				const height = this.#turned(cell, format, lines[0]!);
				if (height === undefined) return undefined;
				block = Math.max(block, height);
				continue;
			}
			const height = lines.reduce((sum, line) => sum + line.up + line.down, 0);
			// Text at the bottom shares the base line of the row; other text only needs its own height.
			if (format.alignment.vertical === 'bottom') {
				const last = lines.at(-1)!.down;
				up = Math.max(up, height - last);
				down = Math.max(down, last);
			} else block = Math.max(block, height);
		}
		return Math.max(up + down, block);
	}

	#font(index: number): { font: XlsFont; pixels: number } | undefined {
		const font = this.workbook.fonts[index];
		return font && { font, pixels: Math.floor((Math.round(font.size * 20) * this.#dpi) / 1440 + 0.5) };
	}

	#fontLine(index: number): Line | undefined {
		if (!this.#lines.has(index)) {
			const known = this.#font(index);
			let line: (Line & { exact: boolean }) | undefined;
			if (known) {
				const { font, pixels } = known;
				const own = this.options.fontHeights?.(font, pixels);
				const heights = own ?? fontHeights(font.name, pixels, font.weight > 500, font.italic);
				if (heights) {
					const over = Math.max(0, heights.ascent - pixels);
					const gap = 2 * Math.floor((Math.max(1, heights.externalLeading) - 1) / 2) + 1;
					line = { up: pixels + over, down: heights.descent + over + gap, exact: font.size >= MIN_SIZE && (own !== undefined || fontHeights(font.name, pixels, false, false)!.exact) };
				}
			}
			this.#lines.set(index, line);
		}
		const line = this.#lines.get(index);
		if (!line || !line.exact) this.#reason ??= 'font';
		const font = this.workbook.fonts[index];
		if (font && (font.script !== 'none' || /accounting/i.test(font.underline))) this.#reason ??= 'text-effect';
		return line;
	}

	/** The lines of a cell; one line where its text does not wrap. */
	#cellLines(cell: XlsCell, format: XlsXf, single: boolean): Line[] | undefined {
		const base = this.#fontLine(format.font);
		if (!base) return undefined;
		const { value } = cell;
		if (typeof value !== 'string' || !value) return [base];
		const { alignment } = format;
		const wraps = !single && alignment.horizontal !== 'fill' && (alignment.wrap || WRAPS.has(alignment.horizontal) || WRAPS.has(alignment.vertical));
		const text = wraps ? value.replaceAll('\r\n', ' \n') : value.replaceAll('\n', ' ');
		const fonts = this.#fontRuns(cell, format.font);
		const out: Line[] = [];
		for (const [start, end] of wraps ? this.#breaks(text, fonts, cell, format) ?? [] : [[0, text.length] as const]) {
			const line = { up: 0, down: 0 };
			for (const run of fonts) {
				// A run that is empty here still counts for an empty line.
				if (run.start > Math.max(start, end - 1) || run.end <= start) continue;
				const own = this.#fontLine(run.font);
				if (!own) return undefined;
				line.up = Math.max(line.up, own.up);
				line.down = Math.max(line.down, own.down);
			}
			out.push(line.up ? line : base);
		}
		return out.length ? out : undefined;
	}

	#fontRuns({ value, richText = [] }: XlsCell, font: number): { start: number; end: number; font: number }[] {
		const length = (value as string).length;
		const runs = [{ start: 0, font }, ...richText].sort((a, b) => a.start - b.start);
		return runs.map((run, i) => ({ ...run, end: runs[i + 1]?.start ?? length + 1 })).filter((run) => run.end > run.start);
	}

	/** Start and end of every line of a wrapped text. */
	#breaks(text: string, fonts: readonly { start: number; end: number; font: number }[], cell: XlsCell, format: XlsXf): (readonly [number, number])[] | undefined {
		const out: (readonly [number, number])[] = [];
		const width = (start: number, end: number): number | undefined => {
			let sum = 0;
			for (const run of fonts) {
				const part = text.slice(Math.max(start, run.start), Math.min(end, run.end));
				const known = part && this.#font(run.font);
				if (!known) continue;
				if (!this.options.measureText) return undefined;
				sum += this.options.measureText(part, known.font, known.pixels);
			}
			return sum;
		};
		let start = 0;
		for (const paragraph of text.split('\n')) {
			const end = start + paragraph.length;
			const room = this.#room(cell, format);
			// Text of a single character per line at most needs no measure.
			if (paragraph.length > 1) {
				const all = room === undefined ? undefined : width(start, end);
				if (all === undefined || room === undefined) {
					// Without measures only the breaks in the text are known.
					this.#reason = 'wrapped-text';
					return undefined;
				}
				this.#reason ??= 'wrapped-text';
				if (all > room) {
					out.push(...wrap(paragraph, start, room, width as (start: number, end: number) => number));
					start = end + 1;
					continue;
				}
			}
			out.push([start, end]);
			start = end + 1;
		}
		return out;
	}

	/** Pixels for text in a column. */
	#room({ col }: XlsCell, { font, alignment }: XlsXf): number | undefined {
		const { measureText } = this.options;
		const usual = this.#font(this.workbook.xfs[0]?.font ?? 0);
		const own = this.#font(font);
		if (!usual || !own || !measureText) return undefined;
		const widest = (text: string, { font, pixels }: typeof own): number => Math.max(...Array.from(text, (char) => Math.round(measureText(char, font, pixels))));
		const digit = widest('0123456789', usual);
		const info = this.sheet.columns.find(({ firstCol, lastCol }) => col >= firstCol && col <= lastCol);
		const width = info?.width ?? this.sheet.standardWidth;
		const pixels = width === undefined
			? Math.ceil(((this.sheet.defaultColWidth ?? 8) * digit + 2 * Math.ceil(digit / 4) + 1) / 8) * 8
			: Math.trunc(width * digit + 0.5);
		// The margins follow the font of the cell; an indent is three spaces of the default font.
		return pixels - 2 * Math.ceil(widest('0123456789', own) / 4) - 3 - alignment.indent * 3 * widest(' ', usual);
	}

	#turned(cell: XlsCell, { font, alignment }: XlsXf, line: Line): number | undefined {
		const text = cell.value as string;
		const known = this.#font(font)!;
		const high = line.up + line.down;
		if (alignment.rotation === 255) {
			this.#reason ??= 'turned-text';
			return high * text.length + 2;
		}
		const width = this.options.measureText?.(text, known.font, known.pixels);
		if (width === undefined) {
			this.#reason = 'turned-text';
			return undefined;
		}
		this.#reason ??= 'turned-text';
		const angle = ((alignment.rotation > 90 ? alignment.rotation - 90 : alignment.rotation) * Math.PI) / 180;
		return Math.ceil(width * Math.sin(angle) + high * Math.cos(angle));
	}

	/** Thick borders take a pixel above and below. */
	#borders(above: readonly XlsCell[] | undefined, own: readonly XlsCell[], below: readonly XlsCell[] | undefined): number {
		const has = (cells: readonly XlsCell[] | undefined, side: 'top' | 'bottom', styles: ReadonlySet<string>): boolean =>
			cells?.some(({ xf }) => styles.has(this.workbook.xfs[xf]?.border[side]?.style ?? '')) ?? false;
		const top = has(own, 'top', THICK) || has(above, 'bottom', THICK);
		const bottom = has(own, 'bottom', HEAVY) || has(below, 'top', HEAVY);
		return (top ? 1 : 0) + (bottom ? 1 : 0);
	}
}

function wrap(text: string, from: number, room: number, width: (start: number, end: number) => number): [number, number][] {
	const out: [number, number][] = [];
	let start = 0;
	while (start < text.length) {
		let end = start;
		let last = -1;
		// Spaces at the end of a line do not count.
		while (end < text.length) {
			const next = end + 1;
			const seen = text.slice(start, next).trimEnd().length;
			if (seen && width(from + start, from + start + seen) > room && seen > 1) break;
			end = next;
			if (/[\s-]/.test(text[end - 1]!) && end < text.length) last = end;
		}
		const stop = end >= text.length ? end : last > start ? last : Math.max(end, start + 1);
		out.push([from + start, from + stop]);
		start = stop;
	}
	return out;
}

function range(first: number, last: number): number[] {
	return Array.from({ length: Math.max(0, Math.min(last, 255) - first + 1) }, (_, i) => first + i);
}

/** Store the heights as what they are: worked out, not chosen. */
export function storeFittedRows(editor: XlsWorkbookEditor, tab: number, rows: readonly XlsFittedRow[]): void {
	for (const { row, height } of rows) {
		if (height === undefined) continue;
		const record = editor.table(tab).rowRecord(row);
		record.data = record.data.slice();
		viewOf(record.data).setUint16(6, Math.round(height * 20), true);
	}
}
