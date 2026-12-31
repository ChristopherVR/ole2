/**
 * Create and delete tables and columns, resize, merge and split cells. Every
 * operation rewrites whole paragraphs of one table and lists the position
 * changes that go with them ([MS-DOC] 2.4.3).
 *
 * @module doc-edit-tables
 */
import { placeBookmarks } from './doc-edit-bookmarks.js';
import type { CpEdit } from './doc-edit-cp.js';
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { borderOperand, characterEdits, integer, paragraphEdits } from './doc-edit-format.js';
import type { DocBorderInput, DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import {
	cellBlock, characterContext, checkRemoval, depth, editableText, INNER_CELL, insertParagraphAfter, moveOf, namedLevel, sliceRuns, startedCell, storyAt, styleParagraphProps, tableRole,
} from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, editGrpprl, filterPrls, inheritableChpx, inheritablePapx, prl, prl16, splitPrls } from './doc-edit-prl.js';
import { paragraphAt, paragraphIndexAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditSource } from './doc-edit-source.js';
import {
	alignTop, copyCell, MAX_COLUMNS, MAX_WIDTH, membership, newTap, readTap, setVerticalMerge, setWidth, tableWidthRecord, verticalMerge, writeTap,
} from './doc-edit-tap.js';
import type { Tap, TapCell, VerticalMerge } from './doc-edit-tap.js';
import type { DocFormatParagraph } from './doc-formatting.js';
import { columnWidth, sectionAt } from './doc-edit-field-entries.js';
import { EMPTY, fieldMarksIn, joinBlocks, writeParts } from './doc-edit-parts.js';
import type { Part } from './doc-edit-parts.js';
import { chain } from './doc-edit-text.js';
import { findSprm, sprmUint } from './doc-sprm.js';
import { headerRows } from './doc-table-style-text.js';
import { applyLook, styleLook } from './doc-edit-table-styles.js';
import type { DocApplyTableStyleOptions } from './doc-edit-table-styles.js';
import { LOOK_BITS, readTableLook } from './doc-table-styles.js';
import type { DocTableStyleOptions } from './doc-table-styles.js';
import { gridBoundaries } from './doc-tables.js';
import type { DocTable, DocTableCell, DocTableRow } from './doc-tables.js';

/** A new table. */
export interface DocNewTableOptions {
	rows: number;
	/** 1 to 63. */
	columns: number;
	/** Column widths in twips; equal columns over the text width when left out. */
	widthsTwips?: readonly number[] | undefined;
	/** Cell text by row and column; a line break starts another paragraph in the cell. */
	texts?: ReadonlyArray<readonly string[]> | undefined;
	/** One line for all borders, or `null` for none. A single half-point line when left out. */
	borders?: DocBorderInput | null | undefined;
	/** Table style (istd). */
	styleId?: number | undefined;
	/** Formatting of the cell text; the paragraphs use the Normal style when no `styleId` is given. */
	paragraphFormat?: DocParagraphFormatChange | undefined;
	characterFormat?: DocCharacterFormatChange | undefined;
}

export interface DocNewColumnOptions {
	/** Width in twips; that of the neighbour when left out. */
	widthTwips?: number | undefined;
	/** Cell texts from the first row down. */
	texts?: readonly string[] | undefined;
}

const NO_BYTES = new Uint8Array(0);
const GAP = 108;
const widthOf = (tap: Tap) => tap.cells.reduce((n, c) => n + c.width, 0);
/** Left and right margin of the cells of a row together. */
function sideMargins(tap: Tap): number {
	let left = GAP, right = GAP;
	for (const b of tap.row.values()) {
		const code = b[0]! | (b[1]! << 8);
		if (code === 0x9602) left = right = b[2]! | (b[3]! << 8);
		else if (code === 0xd634 && b[6] === 3) {
			const value = b[7]! | (b[8]! << 8);
			if (b[5]! & 2) left = value;
			if (b[5]! & 8) right = value;
		}
	}
	return left + right;
}

interface OpenRow {
	readonly row: DocTableRow;
	/** Absolute positions. */
	readonly start: number;
	readonly end: number;
	readonly tap: Tap;
	/** Sum of the cell widths before the edit. */
	readonly width: number;
	/** Formatting of the row-end mark without its row properties. */
	readonly mark: EditBlock;
}

export class TableEditor {
	readonly #src: EditSource;
	readonly #table: DocTable;
	readonly #base: number;

	constructor(src: EditSource, table: DocTable) {
		this.#src = src;
		this.#table = table;
		this.#base = src.ctx.extents[table.story].start;
	}

	#open(row: DocTableRow): OpenRow {
		if (!row.props) return refuse('unreadable-row');
		const end = this.#base + row.end;
		const mark = readBlock(this.#src, end - 1, end);
		const [paragraph] = mark.paragraphs;
		const tap = readTap(this.#src, (paragraph!.expanded ?? paragraph!).grpprl, row.cells.length);
		return { row, start: this.#base + row.start, end, mark, tap, width: widthOf(tap) };
	}

	/** The row-end mark with new row properties after a change of whole columns: like Word, a width in percent follows the cells, and a new column fixes an automatic one. */
	#closeResized(open: OpenRow, added = false): Part {
		const width = widthOf(open.tap);
		let known = false;
		for (const [seq, b] of open.tap.row) {
			if (b[0] !== 0x14 || b[1] !== 0xf6) continue;
			known = true;
			if (b[2] === 2) open.tap.row.set(seq, tableWidthRecord(this.#percent(open, width, b[3]! | (b[4]! << 8)), 2));
			else if (b[2] === 1 && added) open.tap.row.set(seq, tableWidthRecord(width));
		}
		if (!known && added) open.tap.row.set(Math.max(...open.tap.places.keys()) + 1, tableWidthRecord(width));
		return this.#close(open);
	}

	/** Width in fiftieths of a percent of the text column with the margins of the cells, where Word takes up to 5 % more for 100 %. */
	#percent(open: OpenRow, width: number, value: number): number {
		const main = this.#table.story === 'main' && this.#table.level === 1;
		const section = main ? sectionAt(this.#src, this.#base + this.#table.start) : undefined;
		if (!section || (section.columnCount > 1 && !section.columnsEvenlySpaced)) return open.width > 0 ? Math.min(0x7fff, Math.round(value * width / open.width)) : value;
		const share = Math.round(width / (columnWidth(section) + sideMargins(open.tap)) * 5000);
		return share > 5000 && share <= 5250 ? 5000 : Math.min(0x7fff, share);
	}

	#close(open: OpenRow): Part {
		return { from: open.end - 1, to: open.end, block: this.#markBlock(open.mark, open.tap) };
	}

	/** The same for an additional row, which is no tracked change even if the other row is one. */
	#newMark(open: OpenRow): EditBlock {
		const mark = this.#markBlock(open.mark, open.tap);
		return { ...mark, runs: mark.runs.map((r) => ({ ...r, grpprl: inheritableChpx(r.grpprl) })) };
	}

	#markBlock(mark: EditBlock, tap: Tap): EditBlock {
		const width = widthOf(tap);
		for (const [seq, bytes] of tap.row) {
			if (bytes[0] === 0x14 && bytes[1] === 0xf6 && bytes[2] === 3) tap.row.set(seq, tableWidthRecord(width));
		}
		const [paragraph] = mark.paragraphs;
		return { ...mark, paragraphs: [{ length: 1, istd: (paragraph!.expanded ?? paragraph!).istd, grpprl: writeTap(tap) }] };
	}

	#cell(open: OpenRow, index: number): { from: number; to: number; mark: number; block: EditBlock } {
		const cell = open.row.cells[index]!;
		const from = this.#base + cell.start;
		const to = this.#base + cell.end;
		return { from, to, mark: to - 1, block: readBlock(this.#src, from, to) };
	}

	/** An additional cell with the given text, formatted like the last paragraph of `model` (a cell's paragraphs) and its mark. */
	#newCell(model: EditBlock, text: unknown): EditBlock {
		const last = model.paragraphs.at(-1)!;
		return cellBlock(model, last.expanded ?? last, inheritableChpx(model.runs.at(-1)!.grpprl), text);
	}

	get boundaries(): readonly number[] { return gridBoundaries(this.#table.rows); }

	get columnCount(): number {
		return Math.max(0, ...this.#table.rows.flatMap((r) => r.cells.map((c) => c.gridColumn + c.columnSpan)));
	}

	remove(): EditOutcome {
		this.#checkTable();
		return writeParts(this.#src, [this.#emptied(0, this.#table.rows.length - 1)]);
	}

	/** Refuse when the table cannot go. */
	#checkTable(): void {
		const src = this.#src;
		const start = this.#base + this.#table.start;
		const end = this.#base + this.#table.end;
		if (this.#table.rows.some((r) => !r.props)) refuse('unreadable-row');
		checkRemoval(src, start, end, true);
		const previous = src.paragraphs[paragraphIndexAt(src, start) - 1];
		const next = src.paragraphs[paragraphIndexAt(src, end - 1) + 1];
		if (previous && next && previous.cpEnd > this.#base && tableRole(previous) === 'row' && depth(previous) === this.#table.level && depth(next) >= this.#table.level) refuse('adjacent-tables');
	}

	insertColumn(index: number, options: DocNewColumnOptions): EditOutcome {
		integer(index, 0, this.columnCount);
		const { texts = [] } = options;
		if (!Array.isArray(texts) || texts.length > this.#table.rows.length) refuse('invalid-cells');
		const parts: Part[] = [];
		this.#table.rows.forEach((row, r) => {
			const open = this.#open(row);
			const { cells } = row;
			const spanning = cells.findIndex((c) => c.gridColumn < index && c.gridColumn + c.columnSpan > index);
			if (spanning >= 0) {
				const cell = open.tap.cells[spanning]!;
				setWidth(cell, cell.width + this.#columnWidth(options.widthTwips, cell), open.tap.places);
				if (texts[r]) refuse('merged-cells');
			} else {
				const before = cells.findIndex((c) => c.gridColumn >= index);
				const at = before < 0 ? cells.length : before;
				// Like Word, take the formatting and the width of the cell that moves to the right, or of the last cell.
				const model = Math.min(at, cells.length - 1);
				const cell = copyCell(open.tap.cells[model]!);
				setVerticalMerge(cell, undefined);
				alignTop(cell, open.tap.places);
				setWidth(cell, this.#columnWidth(options.widthTwips, cell), open.tap.places);
				open.tap.cells.splice(at, 0, cell);
				const position = at < cells.length ? this.#base + cells[at]!.start : open.end - 1;
				const block = startedCell(this.#cell(open, model).block, texts[r]);
				parts.push({ from: position, to: position, block, change: { at: position, removed: 0, inserted: block.text.length } });
			}
			parts.push(this.#closeResized(open, true));
		});
		return { ...writeParts(this.#src, parts), columns: true };
	}

	#columnWidth(value: number | undefined, neighbour: TapCell): number {
		return value === undefined ? neighbour.width : integer(value, 1, MAX_WIDTH);
	}

	/** Absolute positions of the cells that go with a column. */
	columnRanges(index: number): [number, number][] {
		return this.#table.rows.flatMap((r) => r.cells.filter((c) => c.gridColumn === index && c.columnSpan === 1).map((c): [number, number] => [this.#base + c.start, this.#base + c.end]));
	}

	deleteColumn(index: number): EditOutcome {
		integer(index, 0, this.columnCount - 1);
		if (this.columnCount === 1) refuse('only-column');
		const grid = this.boundaries;
		const parts: Part[] = [];
		for (const row of this.#table.rows) {
			const at = row.cells.findIndex((c) => c.gridColumn <= index && c.gridColumn + c.columnSpan > index);
			if (at < 0) continue;
			const open = this.#open(row);
			const cell = open.tap.cells[at]!;
			if (row.cells[at]!.columnSpan > 1) {
				setWidth(cell, cell.width - (grid[index + 1]! - grid[index]!), open.tap.places);
			} else {
				if (row.cells.length === 1) refuse('only-cell');
				open.tap.cells.splice(at, 1);
				const { from, to } = this.#cell(open, at);
				checkRemoval(this.#src, from, to, true);
				parts.push({ from, to, block: EMPTY, change: { at: from, removed: to - from, inserted: 0 } });
			}
			parts.push(this.#closeResized(open));
		}
		return { ...writeParts(this.#src, parts), columns: true };
	}

	setColumnWidths(widths: readonly number[]): EditOutcome {
		if (!Array.isArray(widths) || widths.length !== this.columnCount) refuse('invalid-widths');
		widths.forEach((w) => integer(w, 1, MAX_WIDTH));
		return writeParts(this.#src, this.#table.rows.map((row) => {
			const open = this.#open(row);
			row.cells.forEach((c, i) => setWidth(
				open.tap.cells[i]!, widths.slice(c.gridColumn, c.gridColumn + c.columnSpan).reduce((n, w) => n + w, 0), open.tap.places,
			));
			return this.#closeResized(open);
		}));
	}

	/** Apply a table style to every row. */
	setStyle(styleId: number): EditOutcome {
		if (this.#src.formatting.styles[styleId]?.type !== 'table') refuse('unknown-style');
		return writeParts(this.#src, this.#table.rows.map((row) => {
			const open = this.#open(row);
			// Replace the record in its place: it resets the properties before it.
			const seq = [...open.tap.row].find(([, b]) => b[0] === 0x3a && b[1] === 0x56)?.[0];
			open.tap.row.set(seq ?? open.tap.places.get(-1)! + 0.5, prl16(0x563a, styleId));
			return this.#close(open);
		}));
	}

	/** Use a style, and write the borders and shading it gives each cell into the rows. */
	applyStyle(options: DocApplyTableStyleOptions): EditOutcome {
		const { rows } = this.#table;
		const { styleId, replaceText, ...parts } = options ?? refuse('invalid-formatting');
		for (const [key, value] of Object.entries(parts)) if (!Object.hasOwn(LOOK_BITS, key) || (value !== undefined && typeof value !== 'boolean')) refuse('invalid-formatting');
		const istd = styleId ?? this.styleId;
		const style = styleLook(this.#src, istd);
		const look = { ...this.look, ...Object.fromEntries(Object.entries(parts).filter(([, v]) => v !== undefined)) };
		// Rows marked as headers count as the first row, from the top.
		const headers = headerRows(rows);
		return writeParts(this.#src, rows.flatMap((row, r) => {
			const open = this.#open(row);
			applyLook(open.tap, row.cells.map((c, cell) => ({
				row: r, rows: rows.length, header: r < headers, headers, cell, cells: row.cells.length, column: c.gridColumn,
			})), istd, look, style);
			const text = replaceText && style.text.size ? row.cells.flatMap((c, i): Part[] => {
				if (c.nestedTables.length) return [];
				const { from, to, block } = this.#cell(open, i);
				const plain = (grpprl: Uint8Array) => filterPrls(grpprl, (op) => !style.text.has(op));
				return [{ from, to, block: {
					text: block.text,
					runs: block.runs.map((run) => ({ ...run, grpprl: plain(run.grpprl) })),
					paragraphs: block.paragraphs.map((p) => ({ length: p.length, istd: (p.expanded ?? p).istd, grpprl: plain((p.expanded ?? p).grpprl) })),
				} }];
			}) : [];
			return [...text, this.#close(open)];
		}));
	}

	get styleId(): number {
		const [row] = this.#table.rows;
		const own = row?.props && findSprm(row.props.sprms, 0x563a);
		// Newer versions of Word name the style where they keep the row for themselves.
		return own ? sprmUint(own) : this.#src.formatting.styles.find((s) => s?.sti === 105)?.istd ?? 11;
	}

	get look(): DocTableStyleOptions { return readTableLook(this.#table.rows[0]?.props?.sprms ?? []); }

	/** Resize one cell; the cells right of it in its row move. */
	setCellWidth(row: DocTableRow, cell: DocTableCell, width: unknown): EditOutcome {
		const open = this.#open(row);
		setWidth(open.tap.cells[row.cells.indexOf(cell)]!, integer(width, 1, MAX_WIDTH), open.tap.places);
		return writeParts(this.#src, [this.#close(open)]);
	}

	/** Join a cell with the `count` cells on its right; their paragraphs follow each other. */
	mergeRight(row: DocTableRow, cell: DocTableCell, count: number): EditOutcome {
		const first = row.cells.indexOf(cell);
		integer(count, 1, MAX_COLUMNS);
		if (first + count >= row.cells.length) refuse('no-such-cell');
		const open = this.#open(row);
		const merged = open.tap.cells.slice(first, first + count + 1);
		if (merged.some((c) => verticalMerge(c))) refuse('merged-cells');
		setWidth(merged[0]!, merged.reduce((n, c) => n + c.width, 0), open.tap.places);
		open.tap.cells.splice(first + 1, count);
		const cells = merged.map((_, i) => this.#cell(open, first + i));
		// Empty cells leave nothing behind; the last cell with text keeps its mark as the mark of the joined cell.
		const filled = cells.filter((c) => c.block.text.length > 1);
		const last = filled.at(-1) ?? cells.at(-1)!;
		const parts = cells.flatMap((c): Part[] => {
			if (c === last) return [];
			if (c.block.text.length === 1) return [{ from: c.from, to: c.to, block: EMPTY, change: { at: c.from, removed: 1, inserted: 0 } }];
			const block = this.#openEnd(c.block);
			const short = block.text.length < c.block.text.length;
			return [{ from: c.from, to: c.to, block, ...(block.text === c.block.text ? {} : { change: { at: c.mark, removed: 1, inserted: short ? 0 : 1 } }) }];
		});
		return writeParts(this.#src, [...parts, this.#close(open)]);
	}

	/**
	 * Take the end of a cell away, as Word does with a tracked one: its text goes to the start of the next cell,
	 * which keeps its own width. The last cell goes only when it is empty. Undefined where the cell has to stay.
	 */
	dropCellEnd(row: DocTableRow, cell: DocTableCell): EditOutcome | undefined {
		const index = row.cells.indexOf(cell);
		const open = this.#open(row);
		const own = this.#cell(open, index);
		const { text } = own.block;
		const isLast = index === row.cells.length - 1;
		if (row.cells.length < 2 || verticalMerge(open.tap.cells[index]!) || (isLast && text.length > 1)) return undefined;
		open.tap.cells.splice(index, 1);
		const mark = this.#closeResized(open);
		const change = { at: own.mark, removed: 1, inserted: 0 };
		if (text.length === 1) return writeParts(this.#src, [{ from: own.from, to: own.to, block: EMPTY, change }, mark]);
		// The last paragraph becomes the start of the first one of the next cell.
		const from = paragraphAt(this.#src, own.mark).cpStart;
		const next = paragraphAt(this.#src, own.to);
		if (depth(next) !== depth(paragraphAt(this.#src, own.mark))) return undefined;
		const head = readBlock(this.#src, from, own.to), tail = readBlock(this.#src, next.cpStart, next.cpEnd);
		const [paragraph] = tail.paragraphs;
		return writeParts(this.#src, [{
			from, to: next.cpEnd, change,
			block: {
				text: head.text.slice(0, -1) + tail.text,
				runs: [...sliceRuns(head.runs, 0, head.text.length - 1), ...tail.runs],
				paragraphs: [{ ...paragraph!, length: head.text.length - 1 + tail.text.length }],
			},
		}, mark]);
	}

	/** A cell's paragraphs with the cell mark turned into a paragraph mark. Like in Word, an empty paragraph at the end goes. */
	#openEnd(block: EditBlock): EditBlock {
		if (block.paragraphs.length > 1 && block.paragraphs.at(-1)!.length === 1 && this.#ownMark(block)) {
			return { text: block.text.slice(0, -1), runs: sliceRuns(block.runs, 0, block.text.length - 1), paragraphs: block.paragraphs.slice(0, -1) };
		}
		const last = block.paragraphs.at(-1)!;
		const full = last.expanded ?? last;
		return {
			text: `${block.text.slice(0, -1)}\r`,
			runs: block.runs,
			paragraphs: [...block.paragraphs.slice(0, -1), { length: last.length, istd: full.istd, grpprl: filterPrls(full.grpprl, (op) => op !== 0x244b) }],
		};
	}

	/** Merge a cell with the cells of the `count` rows below it. Their text moves into this cell. */
	mergeDown(row: DocTableRow, cell: DocTableCell, count: number): EditOutcome {
		const { rows } = this.#table;
		const top = rows.indexOf(row);
		integer(count, 1, rows.length);
		if (cell.props?.vertMerge === 'continue') refuse('merged-cells');
		const from = top + cell.rowSpan;
		const limit = from + count;
		if (limit > rows.length) refuse('no-such-cell');
		const below = rows.slice(top + 1, limit).map((r) => {
			const at = r.cells.findIndex((c) => c.gridColumn === cell.gridColumn && c.columnSpan === cell.columnSpan);
			return at < 0 ? refuse('merged-cells') : { open: this.#open(r), at };
		});
		const lastSpan = below.at(-1)!;
		const next = rows[limit]?.cells.find((c) => c.gridColumn === cell.gridColumn);
		if (lastSpan.open.row.cells[lastSpan.at]!.rowSpan > 1 || next?.props?.vertMerge === 'continue') refuse('merged-cells');
		const open = this.#open(row);
		const own = row.cells.indexOf(cell);
		setVerticalMerge(open.tap.cells[own]!, 'restart');
		const target = this.#cell(open, own);
		const moved: EditBlock[] = [];
		const sources: (readonly [from: number, mark: number])[] = [];
		const parts: Part[] = [];
		for (const b of below) {
			const c = this.#cell(b.open, b.at);
			setVerticalMerge(b.open.tap.cells[b.at]!, 'continue');
			const length = c.block.text.length - 1;
			if (length > 0) {
				// Notes, drawings and nested tables have positions of their own that cannot move past each other. Pictures in the text have none.
				if (/[\u0000\u0002-\u0008\u000c\u000e-\u0012\u0016-\u001d]/u.test(c.block.text.slice(0, -1))) refuse('protected-content');
				if (b.open.row.cells[b.at]!.nestedTables.length) refuse('protected-content');
				moved.push(c.block);
				sources.push([c.from, c.mark]);
				const kept = this.#newCell(c.block, '');
				parts.push({ from: c.from, to: c.to, block: kept, change: { at: c.from, removed: length, inserted: 0 } });
			}
			parts.push(this.#close(b.open));
		}
		const head: Part[] = [];
		if (moved.length) {
			const blocks = target.block.text.length > 1 ? [target.block, ...moved] : moved;
			const block = joinBlocks(blocks.map((b, i) => (i < blocks.length - 1 ? this.#openEnd(b) : b)));
			// The mark of the cell stays; only its paragraph is the moved one.
			block.runs = [...sliceRuns(block.runs, 0, block.text.length - 1), ...sliceRuns(target.block.runs, target.block.text.length - 1, target.block.text.length)];
			let place = target.from;
			// Where each text goes, and whether its last paragraph gets a mark of its own there.
			const spans = blocks.map((b, i) => {
				const from = sources[i - (blocks.length - moved.length)] ?? [target.from, target.mark] as const;
				const length = i < blocks.length - 1 ? this.#openEnd(b).text.length : b.text.length - 1;
				const span = { start: from[0], mark: from[1], by: place - from[0], added: length === b.text.length ? 1 : 0 };
				place += length;
				return span;
			});
			const fieldMarks = spans.slice(blocks.length - moved.length).flatMap(({ start, mark, by }) => (
				fieldMarksIn(this.#src, start, mark).map((m) => ({ ...m, offset: m.offset + start + by - target.mark }))));
			head.push({ from: target.from, to: target.to, block, change: {
				at: target.mark, removed: 0, inserted: block.text.length - target.block.text.length, ...(fieldMarks.length ? { fieldMarks } : {}),
			} });
			const bookmarks = this.#src.bookmarks.flatMap((b) => {
				const { name, cpStart, cpEnd } = b, point = cpStart === cpEnd;
				// As in Word a bookmark up to the mark of a cell takes the new paragraph mark, and a point there stays in its cell.
				if (point && cpStart === target.mark) return [{ name, start: cpStart, end: cpEnd }];
				const span = spans.find((s) => cpStart >= s.start && cpEnd <= s.mark);
				if (!span || (point && cpStart === span.mark)) return [];
				return [{ name, start: cpStart + span.by, end: cpEnd + span.by + (cpEnd === span.mark ? span.added : 0) }];
			});
			if (bookmarks.length) {
				return chain(this.#src, [(s) => writeParts(s, [...head, this.#close(open), ...parts]), (s) => placeBookmarks(s, bookmarks)]);
			}
		}
		return writeParts(this.#src, [...head, this.#close(open), ...parts]);
	}

	/** Undo a vertical merge: every row gets a cell of its own again. */
	unmerge(row: DocTableRow, cell: DocTableCell): EditOutcome {
		const { rows } = this.#table;
		if (cell.rowSpan < 2) refuse('not-merged');
		const top = rows.indexOf(row);
		return writeParts(this.#src, rows.slice(top, top + cell.rowSpan).map((r) => {
			const open = this.#open(r);
			setVerticalMerge(open.tap.cells[r.cells.findIndex((c) => c.gridColumn === cell.gridColumn)]!, undefined);
			return this.#close(open);
		}));
	}

	/** Whether the paragraph before the last one of a cell belongs to the cell, not to a table in it. */
	#ownMark(block: EditBlock): boolean {
		const [a, b] = block.paragraphs.slice(-2).map((p) => namedLevel((p.expanded ?? p).grpprl));
		return a === b;
	}

	/** Divide a cell into `columns` cells of about the same width. Like in Word its paragraphs are spread over them. */
	splitColumns(row: DocTableRow, cell: DocTableCell, columns: number): EditOutcome {
		integer(columns, 2, MAX_COLUMNS);
		const { rows } = this.#table;
		const top = rows.indexOf(row);
		if (cell.props?.vertMerge === 'continue') refuse('merged-cells');
		return writeParts(this.#src, rows.slice(top, top + cell.rowSpan).flatMap((r): Part[] => {
			const open = this.#open(r);
			const at = r.cells.findIndex((c) => c.gridColumn === cell.gridColumn);
			const old = open.tap.cells[at]!;
			const { width } = old;
			if (width < columns) refuse('table-width');
			const share = Math.floor(width / columns);
			const cells = Array.from({ length: columns }, (_, i) => {
				const c = copyCell(old);
				setWidth(c, i ? share : width - share * (columns - 1), open.tap.places);
				return c;
			});
			open.tap.cells.splice(at, 1, ...cells);
			return [...this.#spread(this.#cell(open, at), columns, r.cells[at]!), this.#close(open)];
		}));
	}

	/** The paragraphs of a cell as the text of `columns` cells: as many in each as in the next, or one more. Cells without any are added after it. */
	#spread({ from, to, block }: { from: number; to: number; block: EditBlock }, columns: number, cell: DocTableCell): Part[] {
		// A nested table counts as a part of the text that cannot be divided.
		const count = cell.nestedTables.length ? 1 : block.paragraphs.length;
		const used = Math.min(columns, count);
		const parts: Part[] = [];
		const last = block.paragraphs.at(-1)!;
		const inner = splitPrls((last.expanded ?? last).grpprl).filter((x) => x.opcode === INNER_CELL).map((x) => x.bytes);
		const ends: number[] = [];
		for (let i = 0, index = 0; i < used - 1; i++) {
			index += Math.ceil((count - index) / (columns - i));
			ends.push(index);
		}
		let at = 0;
		block.paragraphs.forEach((p, i) => {
			const start = at;
			at += p.length;
			if (!ends.includes(i + 1)) return;
			this.#checkDivision(from, from + at, to);
			const full = p.expanded ?? p;
			const text = block.text.slice(start, at - 1) + block.text.at(-1)!;
			parts.push({
				from: from + start, to: from + at,
				block: { text, runs: sliceRuns(block.runs, start, at), paragraphs: [{ length: p.length, istd: full.istd, grpprl: concatBytes([full.grpprl, ...inner]) }] },
				...(text.at(-1) === block.text[at - 1] ? {} : { change: { at: from + at - 1, removed: 1, inserted: 1 } }),
			});
		});
		if (used < columns) {
			const added = joinBlocks(Array.from({ length: columns - used }, () => this.#newCell(block, '')));
			parts.push({ from: to, to, block: added, change: { at: to, removed: 0, inserted: added.text.length } });
		}
		return parts;
	}

	/** Refuse to end a cell inside a field. */
	#checkDivision(start: number, at: number, end: number): void {
		const { text } = this.#src.ctx;
		let open = 0;
		for (let i = start; i < at && i < end; i++) {
			if (text[i] === '\u0013') open++;
			else if (text[i] === '\u0015') open--;
		}
		if (open) refuse('field-structure');
	}

	/** Divide a cell into `count` cells below each other: rows are added in which the other cells are merged. */
	splitRows(row: DocTableRow, cell: DocTableCell, count: number): EditOutcome {
		integer(count, 2, 256);
		if (cell.props?.vertMerge) refuse('merged-cells');
		const open = this.#open(row);
		const at = row.cells.indexOf(cell);
		const others = (to: VerticalMerge) => open.tap.cells.forEach((c, i) => {
			if (i !== at && !(to === 'restart' && verticalMerge(c))) setVerticalMerge(c, to);
		});
		const heights = this.#shareHeight(open, count);
		others('restart');
		heights(0);
		const first = this.#close(open);
		others('continue');
		const cells = row.cells.map((_, i) => startedCell(this.#cell(open, i).block, ''));
		const added = joinBlocks(Array.from({ length: count - 1 }, (_, i) => { heights(i + 1); return [...cells, this.#newMark(open)]; }).flat());
		return writeParts(this.#src, [first, { from: open.end, to: open.end, block: added, change: { at: open.end, removed: 0, inserted: added.text.length } }]);
	}

	/** Divide a height that is set, which Word rounds to 15 twips, over the rows; they may grow after that. */
	#shareHeight({ tap }: OpenRow, count: number): (index: number) => void {
		const [seq, record] = [...tap.row].filter(([, b]) => b[0] === 0x07 && b[1] === 0x94).at(-1) ?? [];
		if (seq === undefined || !record) return () => undefined;
		const height = Math.round(Math.abs(((record[2]! | (record[3]! << 8)) << 16) >> 16) / 15) * 15;
		return (index) => { if (height) tap.row.set(seq, prl16(0x9407, Math.floor(height / count) + (index < height % count ? 1 : 0))); };
	}

	/** Add a copy of a row without its text. Cells merged across the new row stay merged. */
	insertRow(row: DocTableRow, after: boolean, texts: readonly unknown[]): EditOutcome {
		if (!Array.isArray(texts) || texts.length > row.cells.length) refuse('invalid-cells');
		const open = this.#open(row);
		const next = this.#table.rows[this.#table.rows.indexOf(row) + 1];
		row.cells.forEach((c, i) => {
			const continued = next?.cells.some((n) => n.gridColumn === c.gridColumn && n.props?.vertMerge === 'continue');
			const merge = c.props?.vertMerge;
			setVerticalMerge(open.tap.cells[i]!, (after ? merge && continued : merge === 'continue') ? 'continue' : undefined);
			if (verticalMerge(open.tap.cells[i]!) && texts[i]) refuse('merged-cells');
		});
		const at = after ? open.end : open.start;
		const block = joinBlocks([...row.cells.map((_, i) => startedCell(this.#cell(open, i).block, texts[i])), this.#newMark(open)]);
		return writeParts(this.#src, [{ from: at, to: at, block, change: { at, removed: 0, inserted: block.text.length } }]);
	}

	/** Delete a row. A merge that starts in it starts in the next row instead. */
	deleteRow(row: DocTableRow): EditOutcome {
		if (!row.props) refuse('unreadable-row');
		checkRemoval(this.#src, this.#base + row.start, this.#base + row.end, true);
		return writeParts(this.#src, this.#withoutRows(new Set([this.#table.rows.indexOf(row)])));
	}

	/** The parts of one edit that deletes these rows, or the table when they are all of it. Rows that cannot go are left out. */
	removal(wanted: ReadonlySet<number>): Part[] {
		const { rows } = this.#table;
		if (wanted.size === rows.length && allowed(() => this.#checkTable())) return [this.#emptied(0, rows.length - 1)];
		const gone = new Set<number>();
		const free = (first: number, last: number) => allowed(() => checkRemoval(this.#src, this.#base + rows[first]!.start, this.#base + rows[last]!.end, true));
		for (const [first, last] of blocksOf(wanted)) {
			const list = Array.from({ length: last - first + 1 }, (_, i) => first + i);
			const together = list.every((n) => rows[n]!.props) && free(first, last);
			for (const n of list) if (together || (rows[n]!.props && free(n, n))) gone.add(n);
		}
		// A table that has to stay keeps its rows.
		if (gone.size === rows.length) return [];
		let parts: Part[] = [];
		allowed(() => { parts = this.#withoutRows(gone, true); });
		return parts;
	}

	#emptied(first: number, last: number): Part {
		const from = this.#base + this.#table.rows[first]!.start, to = this.#base + this.#table.rows[last]!.end;
		return { from, to, block: EMPTY, change: { at: from, removed: to - from, inserted: 0 } };
	}

	/**
	 * Parts that delete rows. A merge whose top row goes starts in the first row of it that stays, if two or more do.
	 * With `join`, what is left of it continues a merge that then stands right above, as in Word when changes are settled.
	 */
	#withoutRows(gone: ReadonlySet<number>, join = false): Part[] {
		const { rows } = this.#table;
		const blocks = blocksOf(gone);
		const parts = blocks.map(([first, last]) => this.#emptied(first, last));
		// The rows that stay on both sides of a gap, and the one after them.
		const near = (n: number, step: number) => { let i = n + step; while (gone.has(i)) i += step; return rows[i]; };
		const cellAt = (row: DocTableRow | undefined, c: DocTableCell) => row?.cells.find((x) => x.gridColumn === c.gridColumn);
		for (const [, last] of blocks) {
			const row = rows[last + 1];
			const above = near(last, -1), below = near(last + 1, 1);
			const tops = row?.cells.flatMap((c, i) => {
				if (c.props?.vertMerge !== 'continue') return [];
				// The merge it belongs to started in a row that goes.
				let top = last;
				while (top > 0 && gone.has(top) && cellAt(rows[top], c)?.props?.vertMerge === 'continue') top--;
				if (!gone.has(top)) return [];
				return join && cellAt(above, c)?.props?.vertMerge ? [] : [i];
			}) ?? [];
			if (!row || !tops.length) continue;
			const open = this.#open(row);
			for (const i of tops) setVerticalMerge(open.tap.cells[i]!, cellAt(below, row.cells[i]!)?.props?.vertMerge === 'continue' ? 'restart' : undefined);
			parts.push(this.#close(open));
		}
		return parts.sort((a, b) => a.from - b.from);
	}
}

/** Runs of neighbouring numbers, in order. */
function blocksOf(numbers: ReadonlySet<number>): [number, number][] {
	const out: [number, number][] = [];
	for (const n of [...numbers].sort((a, b) => a - b)) {
		const last = out.at(-1);
		if (last?.[1] === n - 1) last[1] = n;
		else out.push([n, n]);
	}
	return out;
}

/** Whether a check or a step goes through without a refusal. */
export function allowed(run: () => void): boolean {
	try {
		run();
		return true;
	} catch (error) {
		if (error instanceof DocEditRefusal) return false;
		throw error;
	}
}

/** Width available to text at a paragraph, in twips. */
function textWidth(src: EditSource, p: DocFormatParagraph): number {
	const { tables, sections } = src.structure;
	const level = depth(p);
	if (level) {
		const cells = (list: readonly DocTable[]): DocTableCell[] => list.flatMap((t) => t.rows.flatMap((r) => r.cells.flatMap((c) => {
			const base = src.ctx.extents[t.story].start;
			if (p.cpStart < base + c.start || p.cpStart >= base + c.end) return [];
			return t.level === level ? [c] : cells(c.nestedTables);
		})));
		const [cell] = cells(tables);
		if (cell?.props) return Math.max(200, cell.props.widthTwips - 2 * GAP);
	}
	const section = sections.find((s) => p.cpStart >= s.start && p.cpStart < s.end) ?? sections[0];
	if (!section) return 9000;
	const page = section.pageWidthTwips - section.marginLeftTwips - section.marginRightTwips - section.gutterTwips;
	return Math.max(200, Math.floor((page - section.columnSpacingTwips * (section.columnCount - 1)) / section.columnCount));
}

/** Where {@link insertTableAfter} puts the table. */
export function insertTableAfter(src: EditSource, p: DocFormatParagraph, options: DocNewTableOptions): { at: number; outcome: EditOutcome } {
	if (tableRole(p) === 'row') refuse('table-row-mark');
	const at = p.cpEnd;
	if (tableRole(p) !== 'none' || src.marks.has(p.cpEnd - 1)) {
		// A table cannot end a cell or story: the text after it needs a paragraph.
		return { at, outcome: chain(src, [(s) => insertParagraphAfter(s, paragraphAt(s, p.cpStart), '', {}), (s) => insertTable(s, paragraphAt(s, at), options)]) };
	}
	const next = paragraphAt(src, at);
	if (depth(next) > depth(p)) refuse('adjacent-tables');
	return { at, outcome: insertTable(src, next, options) };
}

/** Put a new table before a paragraph (nested when the paragraph is in a cell). */
export function insertTable(src: EditSource, p: DocFormatParagraph, options: DocNewTableOptions): EditOutcome {
	if (options === null || typeof options !== 'object') refuse('invalid-table');
	const columns = integer(options.columns, 1, MAX_COLUMNS);
	const rows = integer(options.rows, 1, 32767);
	const { texts = [] } = options;
	if (!Array.isArray(texts) || texts.length > rows || texts.some((r) => !Array.isArray(r) || r.length > columns)) refuse('invalid-cells');
	if (rows * (columns + 1) > src.ctx.limits.maxCells) refuse('resource-limit');
	if (tableRole(p) === 'row') refuse('table-row-mark');
	if (src.guards.has(p.cpStart)) refuse('closing-paragraph');
	const at = p.cpStart;
	const level = depth(p) + 1;
	if (level > src.ctx.limits.maxNesting) refuse('nesting-limit');
	const story = storyAt(src, at, at), base = src.ctx.extents[story].start;
	// A paragraph can be marked as part of a table that is not there.
	if (level > 1 && !src.structure.tables.some((t) => t.story === story && at >= base + t.start && at < base + t.end)) refuse('unreadable-table');
	const previous = src.paragraphs[paragraphIndexAt(src, at) - 1];
	if (previous && tableRole(previous) === 'row' && depth(previous) === level && previous.cpEnd > src.ctx.extents[storyAt(src, at, at)].start) refuse('adjacent-tables');

	const width = textWidth(src, p);
	const widths = options.widthsTwips === undefined
		? Array.from({ length: columns }, (_, i) => Math.floor((width * (i + 1)) / columns) - Math.floor((width * i) / columns))
		: options.widthsTwips;
	if (!Array.isArray(widths) || widths.length !== columns) refuse('invalid-widths');
	widths.forEach((w) => integer(w, 1, MAX_WIDTH));
	const { styleId } = options;
	if (styleId !== undefined && src.formatting.styles[styleId]?.type !== 'table') refuse('unknown-style');
	const line = options.borders === null ? undefined : borderOperand(options.borders ?? { type: 1, widthPt: 0.5 });
	const plainLook = styleId !== undefined && options.borders === undefined;
	const tap = newTap(widths, -GAP, [
		membership(level, 'row'), prl16(0x9602, GAP),
		...(styleId === undefined ? [] : [prl16(0x563a, styleId)]),
		...(line && !plainLook ? [prl(0xd613, 48, ...Array.from({ length: 6 }, () => line).flat())] : []),
		tableWidthRecord(widths.reduce((n, w) => n + w, 0)),
		prl(0xd634, 6, 0, 1, 10, 3, GAP, GAP >> 8),
	]);
	const rowProps = writeTap(tap);

	const fonts = new FontEditor(src.ctx);
	const run = options.characterFormat ? editGrpprl(NO_BYTES, characterEdits(options.characterFormat, characterContext(src, fonts))) : NO_BYTES;
	const istd = options.paragraphFormat?.styleId ?? 0;
	const own = options.paragraphFormat ? editGrpprl(NO_BYTES, paragraphEdits(options.paragraphFormat, {
		isParagraphStyle: (id) => src.formatting.styles[id]?.type === 'paragraph',
		listCount: src.formatting.lists.overrides.length,
		style: styleParagraphProps(src, istd),
	})) : NO_BYTES;
	const inner = concatBytes([membership(level, 'text'), own]);
	const last = concatBytes([membership(level, 'cell'), own]);
	const mark = level === 1 ? '\u0007' : '\r';
	const block: EditBlock = { text: '', runs: [], paragraphs: [] };
	const parts: string[] = [];
	for (let r = 0; r < rows; r++) {
		for (let c = 0; c < columns; c++) {
			const lines = editableText(texts[r]?.[c] ?? '').split('\r');
			parts.push(lines.join('\r'), mark);
			lines.forEach((l, i): void => void block.paragraphs.push({ length: l.length + 1, istd, grpprl: i === lines.length - 1 ? last : inner } satisfies EditParagraph));
		}
		parts.push(mark);
		block.paragraphs.push({ length: 1, istd: 0, grpprl: rowProps });
	}
	block.text = parts.join('');
	block.runs.push({ length: block.text.length, grpprl: run });
	if (src.ctx.text.length + block.text.length > src.ctx.limits.maxCharacters) refuse('resource-limit');
	const change: CpEdit = { at, removed: 0, inserted: block.text.length, story: storyAt(src, at, at), before: true, dirtyStart: at, dirtyEnd: at };
	const font = fonts.table();
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block }, change, tables: new Map(font ? [font] : []) }),
		text: src.ctx.text.slice(0, at) + block.text + src.ctx.text.slice(at),
		moves: [moveOf(src, at, 0, block.text.length, true)],
	};
}

