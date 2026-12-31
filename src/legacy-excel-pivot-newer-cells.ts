/**
 * The cells of a pivot table in the layouts of Excel 2007 and later: compact, outline
 * and tabular form without the lines that a classic table draws around its cells.
 *
 * @module legacy-excel-pivot-newer-cells
 */
import { isCompact, type NewerView } from './legacy-excel-pivot-newer.js';
import { BLANK_LINE, drawnView, FIELD_BITS, isBare, isClosed, keptPlaces, VALUES, type PivotLine, type PivotView } from './legacy-excel-pivot-view.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';

/** Format of a cell; borders and colors come from the style of the table. */
export interface PivotLook {
	align?: 'left' | 'center';
	/** Centered between the edges above and below, with line breaks. */
	middle?: boolean;
	indent?: number;
	numFmt?: number;
	button?: boolean;
}

export interface NewerCell {
	row: number;
	col: number;
	value: XlsCellValue;
	look: PivotLook;
	/** Last row and column of the merged cell that starts here. */
	to?: [number, number];
}
type Mergeable = Pick<NewerCell, 'row' | 'col' | 'to'>;

/** What the layout knows about its items and results. */
export interface PivotTexts {
	caption(field: number): string;
	label(field: number, item: number): { value: XlsCellValue; date?: boolean };
	total(axis: readonly number[], line: PivotLine): string;
	cell(row: PivotLine, column: PivotLine, value: number): XlsCellValue;
	/** The table shows a cube, whose results bring their number formats. */
	cube?: (row: PivotLine, column: PivotLine) => boolean;
}

const isProperty = ({ properties }: PivotView, field: number | undefined): boolean => properties?.some((one) => one.field === field) === true;

/** Column of each level of the row labels; a compact field shares its column with the next one, unless a property follows. */
export function labelColumns(view: PivotView, newer: NewerView): number[] {
	let next = 0;
	return view.rows.map((field, level) => (!isProperty(view, field) && isCompact(view, newer, field) && !isProperty(view, view.rows[level + 1]) ? next : next++));
}

/** Columns that the captions of the column fields need. */
export function captionColumns(table: PivotView, newer: NewerView): number {
	const view = drawnView(table);
	const { columns } = view;
	if (!columns.some((field) => field !== VALUES)) return 1;
	if (!newer.compact || table.columns.indexOf(VALUES) > 0) return columns.length;
	return columns.reduce((last, field, at) => (isProperty(view, field) ? at : last), 0) + 1;
}

/** Sizes the table: rows of captions and columns of labels. */
export function newerHead(table: PivotView, newer: NewerView): { heads: number; labels: number; firstHead: number } {
	const view = drawnView(table);
	const { rows, columns } = view;
	const real = columns.some((field) => field !== VALUES);
	const at = labelColumns(view, newer);
	const single = view.values.length === 1;
	const labels = rows.length ? at.at(-1)! + 1 : newer.classicGrid || (real && single) ? 1 : 0;
	if (real) {
		// The first line has the name of the only value and the captions of the columns.
		const line = newer.headers || newer.classicGrid || (single && rows.length > 0) ? 1 : 0;
		return { heads: columns.length + line, labels, firstHead: line };
	}
	// Excel 2007 has a line for the caption of the list of values.
	const plain = !columns.length && (rows.includes(VALUES) || !rows.length);
	const tall = (newer.classicGrid && !plain) || (columns.length > 0 && newer.version < 4 && newer.headers);
	// Captions of the rows alone would stand in the only line.
	if (!columns.length && !single && !newer.headers && !newer.classicGrid) return { heads: 0, labels, firstHead: 0 };
	return { heads: tall ? 2 : 1, labels, firstHead: columns.length ? (tall ? 1 : 0) : tall ? 2 : 1 };
}

export function newerCells(table: PivotView, newer: NewerView, texts: PivotTexts): NewerCell[] {
	const view = drawnView(table);
	const { row, col, rows, columns, values, firstData, firstDataCol, rowLines, columnLines, fields } = view;
	const out: NewerCell[] = [];
	const add = (r: number, c: number, value: XlsCellValue, look: PivotLook = {}): void => {
		if (value !== null || Object.keys(look).length) out.push({ row: r, col: c, value, look });
	};
	const format = (field: number | undefined, date?: boolean): PivotLook => {
		const numFmt = field === undefined || field === VALUES ? 0 : fields[field]!.numFmt;
		return numFmt ? { numFmt } : date ? { numFmt: 14 } : {};
	};
	const at = labelColumns(view, newer);
	const real = columns.some((field) => field !== VALUES);
	const last = firstData - 1;
	const button = { button: true };

	// Captions.
	const single = values.length > 1 ? undefined : values[0]!.name;
	if (real) {
		if (single !== undefined && (rows.length || newer.classicGrid)) add(row, col, single, button);
		if (newer.headers) {
			columns.forEach((field, level) => {
				if (level && newer.compact && !isProperty(view, field)) return;
				add(row, firstDataCol + level, newer.compact && !level ? newer.columnCaption : texts.caption(field), button);
			});
		}
	} else if (columns.length && last > row && newer.headers) add(row, firstDataCol, texts.caption(VALUES), button);
	if (newer.headers && rows.length) {
		if (rows.length === 1 && rows[0] === VALUES) add(last, col, texts.caption(VALUES), button);
		else
			rows.forEach((field, level) => {
				if (level === 0 || at[level] !== at[level - 1])
					add(last, col + at[level]!, newer.compact && !level ? newer.rowCaption : texts.caption(field), button);
			});
	}
	if (!columns.length) {
		if (single !== undefined) add(row, newer.classicGrid ? col : firstDataCol, single, newer.classicGrid ? button : {});
		if (newer.classicGrid && (single !== undefined || rows.includes(VALUES))) add(last, firstDataCol, 'Total');
	}

	// Labels of the columns.
	let before: number[] = [];
	columnLines.forEach((line, i) => {
		const { type, path } = line;
		if (!columns.length) return;
		let same = 0;
		while (same < path.length - 1 && before[same] === path[same]) same++;
		const top = last - columns.length + 1;
		const c = firstDataCol + i;
		if (type) {
			const level = type === 13 ? 0 : Math.max(1, path.length) - 1;
			add(top + level, c, texts.total(columns, line), format(columns[level]));
		} else
			for (let level = same; level < path.length; level++) {
				if (path[level]! < 0) continue;
				const { value, date } = texts.label(columns[level]!, path[level]!);
				add(top + level, c, value, format(columns[level], date));
			}
		before = type ? path.slice(0, -1) : path;
	});

	// A cube returns no place for a value that has no result anywhere in the row or column of its own.
	const inRows = rows.includes(VALUES);
	const known = new Map<PivotLine, boolean>();
	const returned = (line: PivotLine, column: PivotLine): boolean => {
		if (!texts.cube!(line, column)) return false;
		const own = inRows ? line : column;
		if (!inRows && !columns.includes(VALUES)) return true;
		let any = known.get(own);
		if (any === undefined) known.set(own, (any = (inRows ? table.columnLines : table.rowLines).some((other) => texts.cell(inRows ? own : other, inRows ? other : own, own.value) !== null)));
		return any;
	};

	// Labels of the rows, and the results.
	const compact = isLeft(view, newer);
	const left = (level: number): PivotLook => {
		if (!compact) return {};
		let depth = 0;
		while (level - depth > 0 && at[level - depth - 1] === at[level]) depth++;
		const indent = depth * newer.indent;
		return { align: 'left', ...(indent ? { indent } : {}) };
	};
	before = [];
	rowLines.forEach((line, i) => {
		const { type, path } = line;
		const r = firstData + i;
		let same = 0;
		if (texts.cube) same = keptPlaces(before, path, (level) => !isProperty(view, rows[level]));
		else while (same < path.length - 1 && before[same] === path[same]) same++;
		if (type === BLANK_LINE) {
			const level = path.length - 1;
			// So do places that differ from the line before it, when properties stand in the table.
			if (rows.length > table.rows.length) for (let open = same; open < level; open++) if (open && at[open] !== at[open - 1]) add(r, col + at[open]!, null, left(open));
			if (level >= 0) add(r, col + at[level]!, null, { ...format(rows[level]), ...left(level) });
		} else if (type) {
			const level = Math.max(1, path.length) - 1;
			// The first total over all outer items has an empty label for them.
			if (line.block && !rowLines[i - 1]?.block && compact && !newer.merged) for (let c = 0; c < at[level]!; c++) add(r, col + c, null, left(at.lastIndexOf(c)));
			if (rows.length) add(r, col + at[level]!, texts.total(rows, line), { ...format(rows[level]), ...left(level) });
		} else
			for (let level = same; level < path.length; level++) {
				if (path[level]! < 0) {
					const look = left(level);
					// The label of an outer item can stand in the same column.
					if (look.align && at[level] !== at[level - 1]) add(r, col + at[level]!, null, look);
					continue;
				}
				const { value, date } = texts.label(rows[level]!, path[level]!);
				add(r, col + at[level]!, value, { ...format(rows[level], date), ...left(level) });
			}
		if (!rows.length && firstDataCol > col) add(r, col, newer.classicGrid ? 'Total' : (single ?? null));
		const own = table.rowLines[i]!;
		const bare = isBare(table, table.rows, own);
		table.columnLines.forEach((column, c) => {
			const index = type === BLANK_LINE && rows.includes(VALUES) ? 0 : rows.includes(VALUES) ? line.value : columns.includes(VALUES) ? column.value : 0;
			add(r, firstDataCol + c, bare ? null : texts.cell(own, column, index), texts.cube && (bare || !returned(own, column)) ? { numFmt: 0 } : { numFmt: values[index]!.numFmt });
		});
		before = type && !(type === BLANK_LINE && rows.length > table.rows.length) ? path.slice(0, -1) : path;
	});
	return newer.merged ? mergeLabels(view, newer, out) : out;
}

/**
 * Runs of lines that share the item of a level; a total ends them. Excel does not look at the outer
 * items, so that a run goes on where the next group starts with the item that ended the last one.
 */
function runs(lines: readonly PivotLine[], level: number): [number, number][] {
	const out: [number, number][] = [];
	let start = -1;
	const end = (at: number): void => {
		if (start >= 0 && at - start > 1) out.push([start, at - 1]);
		start = -1;
	};
	lines.forEach(({ type, path }, i) => {
		const same = start >= 0 && path.length > (type ? level + 1 : level) && (type !== 0 || path.length > level + 1) && path[level] === lines[start]!.path[level];
		if (same) return;
		end(i);
		// The innermost items never merge.
		if ((!type && path.length > level + 1) || path[level] === -1) start = i;
	});
	end(lines.length);
	return out;
}

/** Whether the labels of the rows stand at the left, as in compact form. */
const isLeft = (view: PivotView, newer: NewerView): boolean => newer.compact && hasOutline(view, newer);

const hasOutline = (view: PivotView, newer: NewerView): boolean =>
	view.rows.some((field) => (field === VALUES ? newer.outlineData : !isProperty(view, field) && (view.fields[field]!.flags & FIELD_BITS.outline) !== 0));

/** Centers the captions and labels, and merges the cells that a label stands for. */
function mergeLabels(view: PivotView, newer: NewerView, cells: readonly NewerCell[]): NewerCell[] {
	const { row, col, rows, columns, firstData, firstDataCol, lastRow, lastCol, rowLines, columnLines } = view;
	const known = new Map(cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
	const out: NewerCell[] = [];
	const items: NewerCell[] = [];
	const labels = firstDataCol - col;
	const top = firstData - columns.length;
	const at = labelColumns(view, newer);
	const plain = (c: number): boolean => rows.every((field, level) => at[level] !== c || isProperty(view, field) || !isCompact(view, newer, field)) && at.filter((item) => item === c).length === 1;
	const results = cells.filter((cell) => cell.row >= firstData && cell.col >= firstDataCol);
	const outline = hasOutline(view, newer);
	const blocks = firstData + rowLines.findIndex(({ block }) => block);
	for (let r = row; r <= lastRow; r++)
		for (let c = col; c <= (r < firstData ? lastCol : firstDataCol - 1); c++) {
			const own = known.get(`${r},${c}`);
			const label = r >= firstData;
			// The first total over all outer items has an empty label for them.
			const empty = r === blocks && label && isLeft(view, newer) && at.indexOf(c - col) < rows.length - 1;
			const cell = own ?? { row: r, col: c, value: null, look: empty ? { align: 'left' as const } : {} };
			if (label && rows.length && (cell.look.align || (labels === 1 && !plain(0)))) {
				if (own || empty) out.push(cell);
				continue;
			}
			const item = label ? rows.length > 0 && !outline : c >= firstDataCol && r >= Math.max(top, row + 1);
			out.push({ ...cell, look: { ...cell.look, align: 'center', middle: item && cell.value !== null } });
			if (item) items.push(out.at(-1)!);
		}
	mergeRuns(view, out, outline ? [] : rows.map((_, level) => (plain(at[level]!) ? at[level]! : -1)));
	for (const [cell, middle] of middles(items)) cell.look = { ...cell.look, middle };
	return [...out, ...results];
}

/** Labels are centered from top to bottom as well: those that merge other cells, even without text, but not the merged ones. */
export function middles<T extends Mergeable & { value: unknown }>(items: readonly T[]): [T, boolean][] {
	const covered = new Set<string>();
	for (const { row, col, to } of items)
		if (to) for (let r = row; r <= to[0]; r++) for (let c = col; c <= to[1]; c++) if (r > row || c > col) covered.add(`${r},${c}`);
	return items.map((cell) => [cell, cell.to ? true : cell.value !== null && !covered.has(`${cell.row},${cell.col}`)]);
}

/**
 * Merges the cells that a label stands for: those of the columns, and those of each field of the
 * rows that has a column of its own.
 */
export function mergeRuns(view: PivotView, cells: readonly Mergeable[], places: readonly number[]): void {
	const { col, rows, columns, firstData, firstDataCol, rowLines, columnLines } = view;
	const top = firstData - columns.length;
	const byPlace = new Map(cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
	const merge = (r: number, c: number, r2: number, c2: number): void => {
		const cell = byPlace.get(`${r},${c}`);
		if (cell && (r2 > r || c2 > c)) cell.to = [r2, c2];
	};
	columns.forEach((_, level) => {
		for (const [from, to] of runs(columnLines, level)) merge(top + level, firstDataCol + from, top + level, firstDataCol + to);
	});
	columnLines.forEach((line, i) => {
		const level = Math.max(1, line.path.length) - 1;
		if (line.type || line.closed || isClosed(view, columns, line)) merge(top + level, firstDataCol + i, firstData - 1, firstDataCol + i);
	});
	places.forEach((at, level) => {
		if (at >= 0) for (const [from, to] of runs(rowLines, level)) merge(firstData + from, col + at, firstData + to, col + at);
	});
	rowLines.forEach((line, i) => {
		const level = Math.max(1, line.path.length) - 1;
		const at = places[level] ?? -1;
		if ((line.type || line.closed || isClosed(view, rows, line)) && at >= 0) merge(firstData + i, col + at, firstData + i, firstDataCol - 1);
	});
}
