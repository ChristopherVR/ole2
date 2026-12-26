/**
 * Heights of rows that have none of their own. Excel works them out when it opens a file:
 * the row is as high as its highest cell needs at the screen resolution of the computer.
 * The rules here were found by comparing with Excel 16.
 *
 * @module legacy-excel-row-fit
 */
import { columnPixels } from './legacy-excel-anchor.js';
import { formatValue } from './legacy-excel-calc-format.js';
import { showsDate } from './legacy-excel-filter-rows.js';
import { fontLine, lineRoom, smallLine, type LineHeight, type XlsFontHeights } from './legacy-excel-font-heights.js';
import { overhang, SMALL_FONT, textWidth } from './legacy-excel-font-widths.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { viewOf } from './legacy-excel-stream-model.js';
import type { XlsCell, XlsFont, XlsSheet, XlsWorkbook, XlsXf } from './legacy-excel-workbook-types.js';

export interface XlsRowFitOptions {
	/** Screen resolution of the computer that opens the file: 96 at a scale of 100 %, 144 at 150 %. */
	dpi?: number;
	/** Width of a text without line breaks in pixels, for wrapped and turned texts in fonts whose widths this package does not know, or to use other widths. */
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

/** Highest text and highest row in points. */
const MAX_TEXT = 409.5;
const MAX_HEIGHT = 409.6;
/** Below this size in pixels bold text is not measured. */
const TINY_BOLD = 5;
/** Rotation of text whose letters stand above each other. */
const STACKED = 255;
const MAX_SIZE = 1 << 24;
/** An indent is as wide as three spaces of the default font. */
const INDENT_SPACES = 3;
const WRAPS = new Set(['justify', 'distributed']);
const THICK = new Set(['thick', 'double']);
const HEAVY = new Set(['thick', 'double', 'medium', 'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot']);

export function fitRows(workbook: XlsWorkbook, sheet: XlsSheet, options: XlsRowFitOptions = {}): XlsFittedRow[] {
	return new RowFit(workbook, sheet, options).run();
}

class RowFit {
	readonly #dpi: number;
	readonly #maxText: number;
	readonly #lines = new Map<number, LineHeight | undefined>();
	#reason: XlsFittedRow['reason'];

	constructor(
		private readonly workbook: XlsWorkbook,
		private readonly sheet: XlsSheet,
		private readonly options: XlsRowFitOptions,
	) {
		this.#dpi = options.dpi ?? 96;
		if (!Number.isFinite(this.#dpi) || this.#dpi < 48 || this.#dpi > 960) throw new RangeError('dpi');
		this.#maxText = Math.floor((MAX_TEXT * this.#dpi) / 72);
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
			const turned = format.alignment.rotation !== 0 && cell.value !== null && cell.value !== '' && !merged.has(cell);
			const lines = this.#cellLines(cell, format, merged.has(cell) || turned);
			if (!lines) return undefined;
			if (turned) {
				const height = this.#turned(cell, format, lines[0]!);
				if (height === undefined) return undefined;
				block = Math.max(block, Math.min(this.#maxText, height));
				continue;
			}
			const sum = lines.reduce((sum, line) => sum + line.up + line.down, 0);
			const height = lines.length > 1 ? Math.min(this.#maxText, sum) : sum;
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
			let line: LineHeight | undefined;
			if (known) {
				const { font, pixels } = known;
				const own = this.options.fontHeights?.(font, pixels);
				line = smallLine(pixels, this.#dpi) ?? (own ? lineRoom(own, pixels) : fontLine(font.name, pixels, isBold(font), font.italic));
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
		const wraps = !single && wrapsText(format);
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

	#fontRuns({ value, richText = [] }: XlsCell, font: number, text = value as string): { start: number; end: number; font: number }[] {
		const { length } = text;
		const runs = [{ start: 0, font }, ...richText].sort((a, b) => a.start - b.start);
		return runs.map((run, i) => ({ ...run, end: runs[i + 1]?.start ?? length + 1 })).filter((run) => run.end > run.start);
	}

	/** Start and end of every line of a wrapped text. */
	#breaks(text: string, fonts: readonly { start: number; end: number; font: number }[], cell: XlsCell, format: XlsXf): (readonly [number, number])[] | undefined {
		const out: (readonly [number, number])[] = [];
		const width = this.#widths(text, fonts);
		let start = 0;
		for (const paragraph of text.split('\n')) {
			const end = start + paragraph.length;
			// Text of a single character per line at most needs no measure.
			if (paragraph.length > 1) {
				const fits = this.#room(cell, format);
				const all = width(start, end);
				if (all === undefined || !fits) {
					// Without the width of every character only the breaks in the text are known.
					this.#reason = 'wrapped-text';
					return undefined;
				}
				this.#reason ??= 'wrapped-text';
				if (!fits(all)) {
					out.push(...wrap(paragraph, start, (from, to) => fits(width(from, to)!)));
					start = end + 1;
					continue;
				}
			}
			out.push([start, end]);
			start = end + 1;
		}
		return out;
	}

	/** Measures a part of a text in the fonts of its runs. */
	#widths(text: string, fonts: readonly { start: number; end: number; font: number }[]): (start: number, end: number) => number | undefined {
		return (start, end) => {
			let sum = 0;
			for (const run of fonts) {
				const part = text.slice(Math.max(start, run.start), Math.min(end, run.end));
				const known = part && this.#font(run.font);
				const width = known ? this.#width(part, known) : 0;
				if (width === undefined) return undefined;
				sum += width;
			}
			return sum;
		};
	}

	#width(text: string, { font, pixels }: Known): number | undefined {
		// The width of tiny bold letters does not follow from the measures of Windows.
		if (smallLine(pixels, this.#dpi)) return isBold(font) && pixels < TINY_BOLD ? undefined : textWidth(text, SMALL_FONT, pixels, isBold(font), font.italic);
		return this.options.measureText?.(text, font, pixels) ?? textWidth(text, font.name, pixels, isBold(font), font.italic);
	}

	/** Width of the widest digit, in which Excel counts columns and margins. */
	#digit(known: Known | undefined): number | undefined {
		if (!known) return undefined;
		const widths = Array.from('0123456789', (digit) => this.#width(digit, known));
		return widths.includes(undefined) ? undefined : Math.max(...widths.map((width) => Math.round(width!)));
	}

	/** Margin on each side of a text, and what slanted letters add to its width. */
	#margins(font: number): { margin: number; slant: number } | undefined {
		const own = this.#font(font);
		const digit = this.#digit(own);
		if (!own || digit === undefined) return undefined;
		const { font: face, pixels } = own;
		const small = smallLine(pixels, this.#dpi) !== undefined;
		const ascent = small ? undefined : this.options.fontHeights?.(face, pixels)?.ascent;
		const known = ascent === undefined ? overhang(small ? SMALL_FONT : face.name, pixels, isBold(face), face.italic) : undefined;
		return { margin: Math.ceil(digit / 4), slant: known ?? (face.italic ? Math.floor((ascent ?? pixels) / 5) : 0) };
	}

	/**
	 * What Excel wants beside a line of text: its margins, the room for slanted letters, and for long
	 * lines a pixel for every four digits of the default font after the first twelve.
	 */
	#extra(font: number, turned = false): ((width: number) => number) | undefined {
		const margins = this.#margins(font);
		const usual = this.#digit(this.#font(this.workbook.xfs[0]?.font ?? 0));
		if (!margins || !usual) return undefined;
		const { margin, slant } = margins;
		const steps = (width: number): number => (turned ? Math.floor(width / (4 * usual)) + 1 : Math.ceil(width / (4 * usual)));
		return (width) => (turned ? 2 : 1) * slant + 2 * margin + 3 + Math.max(0, steps(width + slant) - 3);
	}

	#column(col: number, digit: number): number {
		const info = this.sheet.columns.find(({ firstCol, lastCol }) => col >= firstCol && col <= lastCol);
		const width = info?.width ?? this.sheet.standardWidth;
		return width === undefined
			? Math.ceil(((this.sheet.defaultColWidth ?? 8) * digit + 2 * Math.ceil(digit / 4) + 1) / 8) * 8
			: columnPixels(Math.round(width * 256), digit);
	}

	/** Whether a line of a width fits in the column of a cell. */
	#room({ col }: XlsCell, { font, alignment }: XlsXf): ((width: number) => boolean) | undefined {
		const usual = this.#font(this.workbook.xfs[0]?.font ?? 0);
		const digit = this.#digit(usual);
		const extra = this.#extra(font);
		const space = usual && this.#width(' ', usual);
		if (digit === undefined || space === undefined || !extra) return undefined;
		const pixels = this.#column(col, digit);
		return (text) => text + extra(text) + alignment.indent * INDENT_SPACES * Math.round(space) <= pixels;
	}

	/** What a cell shows; undefined for a number format that is not known well enough to measure its text. */
	#shown({ value }: XlsCell, { numFmt }: XlsXf): string | undefined {
		if (typeof value === 'string' && (numFmt === 'General' || numFmt === '@')) return value.replaceAll('\r\n', ' \n');
		if (typeof value === 'boolean') return String(value).toUpperCase();
		if (typeof value === 'object') return value?.error;
		if (/[_*?]/.test(numFmt)) return undefined;
		try {
			return formatValue(value, numFmt, this.workbook.date1904);
		} catch {
			return undefined;
		}
	}

	/** Height of a turned text; 0 where it does not make its row higher. */
	#turned(cell: XlsCell, format: XlsXf, line: Line): number | undefined {
		const { font, alignment } = format;
		const text = this.#shown(cell, format);
		if (text === undefined) {
			this.#reason = 'turned-text';
			return undefined;
		}
		const high = line.up + line.down;
		const stacked = alignment.rotation === STACKED;
		const degrees = alignment.rotation > 90 ? alignment.rotation - 90 : alignment.rotation;
		// Only text is divided into lines, but nothing that should wrap counts at a slant.
		const divided = wrapsText(format);
		const wraps = divided && typeof cell.value === 'string';
		this.#reason ??= 'turned-text';
		if (stacked && !wraps) return high * text.length + 2;
		if (divided && !stacked && degrees !== 90) return 0;
		const width = this.#widths(text.replaceAll('\n', ' '), this.#fontRuns(cell, font, text));
		const extra = this.#extra(font, true);
		const margins = this.#margins(font);
		// What Excel makes of a line break in a text that does not wrap depends on the font.
		if ((!wraps && text.includes('\n')) || width(0, text.length) === undefined || !extra || !margins) {
			this.#reason = 'turned-text';
			return undefined;
		}
		const fits = (size: number) => (from: number, to: number): boolean => {
			const own = width(from, to)!;
			return own + extra(own) <= size;
		};
		if (wraps) {
			if (text.length < 2 && stacked) return 0;
			const usual = this.#digit(this.#font(this.workbook.xfs[0]?.font ?? 0))!;
			const margin = 2 * margins.margin + (stacked ? 3 : 1);
			const columns = Math.floor((this.#column(cell.col, usual) - margin) / high);
			const paragraphs = text.split('\n');
			if (stacked) return high * narrowest(paragraphs, columns, (size) => (from, to) => to - from <= size) + 2;
			return columns < paragraphs.length ? 0 : narrowest(paragraphs, columns, fits);
		}
		const across = width(0, text.length)!;
		if (degrees === 90) return across + extra(across);
		const angle = (degrees * Math.PI) / 180;
		const sides = 2 * Math.floor(margins.margin * Math.sin(angle) + 0.5 + 1e-9);
		// A slanted number takes two pixels more, a date does not.
		const number = typeof cell.value === 'number' && !showsDate(format.numFmt) ? 2 : 0;
		return Math.floor((across + margins.slant) * Math.sin(angle) + high * Math.cos(angle) + 1.5) + sides + number;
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

interface Known {
	font: XlsFont;
	pixels: number;
}

const wrapsText = ({ alignment }: XlsXf): boolean =>
	alignment.horizontal !== 'fill' && (alignment.wrap || WRAPS.has(alignment.horizontal) || WRAPS.has(alignment.vertical));

const isBold = ({ weight }: XlsFont): boolean => weight > 500;

/** Lines break after spaces and hyphens, and anywhere in a word that is longer than a line. */
function wrap(text: string, from: number, fits: (start: number, end: number) => boolean): [number, number][] {
	const out: [number, number][] = [];
	let start = 0;
	while (start < text.length) {
		let end = start;
		let last = -1;
		while (end < text.length) {
			const next = end + 1;
			// Spaces at the end of a line do not count, and neither does one hyphen.
			let seen = text.slice(start, next).trimEnd().length;
			if (seen > 1 && start + seen < text.length && text[start + seen - 1] === '-') seen--;
			if (seen > 1 && !fits(from + start, from + start + seen)) break;
			end = next;
			if (/[\s-]/.test(text[end - 1]!) && end < text.length) last = end;
		}
		const stop = end >= text.length ? end : last > start ? last : Math.max(end, start + 1);
		out.push([from + start, from + stop]);
		start = stop;
	}
	return out;
}

/** The smallest size of a line with which paragraphs take no more lines than there is room for; 1 when there never is. */
function narrowest(paragraphs: readonly string[], lines: number, fits: (size: number) => (from: number, to: number) => boolean): number {
	if (lines < paragraphs.length) return 1;
	const starts = paragraphs.map((_, i) => paragraphs.slice(0, i).reduce((sum, text) => sum + text.length + 1, 0));
	const enough = (size: number): boolean => {
		let count = 0;
		for (const [i, text] of paragraphs.entries()) {
			count += text ? wrap(text, starts[i]!, fits(size)).length : 1;
			if (count > lines) return false;
		}
		return true;
	};
	let low = 1;
	let high = 2;
	while (!enough(high) && high < MAX_SIZE) high *= 2;
	while (low < high) {
		const middle = (low + high) >> 1;
		if (enough(middle)) high = middle;
		else low = middle + 1;
	}
	return low;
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
