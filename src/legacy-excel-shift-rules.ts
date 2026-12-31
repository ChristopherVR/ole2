/**
 * Conditional formats and data validations when cells are inserted or deleted. Their formulas
 * count from the cell they are used in, so a rule is divided where that distance changes for
 * some of its cells only, as Excel does.
 *
 * @module legacy-excel-shift-rules
 */
import { formulaSpans, ptgTokens } from './legacy-excel-ptg-rewrite.js';
import { acrossOf, alongOf, inLane, joinRanges, MAX_INDEX, moveReference, moveWith, rangeOf, type ShiftStep } from './legacy-excel-shift.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

const DV_COUNT = 0x01b2;
const DV = 0x01be;
const CONDFMT = 0x01b0;
const CF = 0x01b1;
const CONDFMT12 = 0x0879;
const CF12 = 0x087a;
const CFEX = 0x087b;
const MAX_RANGES = 432;
const MAX_PARTS = 4096;

/** Records whose formulas `shiftRules` changes. */
export const RULE_RECORDS: ReadonlySet<number> = new Set([DV, CF, CF12]);

const RELATIVE_ROW = 0x8000;
const RELATIVE_COL = 0x4000;

interface Corner {
	rowAt: number;
	colAt: number;
}
const cornersOf = (base: number, at: number): Corner[] =>
	base === 0x24 || base === 0x2c
		? [{ rowAt: at + 1, colAt: at + 3 }]
		: base === 0x25 || base === 0x2d
			? [{ rowAt: at + 1, colAt: at + 5 }, { rowAt: at + 3, colAt: at + 7 }]
			: [];

/** The column of a relative reference to the left, counted from the end. */
const isLeft = (flags: number): boolean => (flags & RELATIVE_COL) !== 0 && (flags & 0xff) > MAX_INDEX.col >> 1;

/**
 * The formulas of a rule for a cell that goes from one place to another. Excel does not divide a
 * rule for a relative reference to a column further left: `lead`, the first cell of those that
 * stay together, decides for all of them. With `together` it does so for every reference.
 */
function retarget(step: ShiftStep, record: XlsRec, tile: XlsRange, target: XlsRange, lead: XlsRange, together = false): Uint8Array {
	const data = record.data.slice();
	for (const { start, length } of formulaSpans(record)) {
		const rgce = data.subarray(start, start + length);
		const view = viewOf(rgce);
		for (const { at, ptg, base } of ptgTokens(rgce)) {
			if (base === 0x26 || base === 0x3a || base === 0x3b) refuse('rule-formula-not-supported');
			const corners = cornersOf(base, at);
			if (!corners.length) continue;
			const left = together || base >= 0x2c && corners.some(({ colAt }) => isLeft(view.getUint16(colAt, true)));
			const from = left ? lead : tile;
			const to = left ? { ...lead, firstRow: lead.firstRow + target.firstRow - tile.firstRow, firstCol: lead.firstCol + target.firstCol - tile.firstCol } : target;
			const cells = corners.map(({ rowAt, colAt }) => {
				const flags = view.getUint16(colAt, true);
				const [row, col] = [view.getUint16(rowAt, true), flags & 0xff];
				return {
					row: flags & RELATIVE_ROW && base >= 0x2c ? (row + from.firstRow) & 0xffff : row,
					col: flags & RELATIVE_COL && base >= 0x2c ? (col + from.firstCol) & 0xff : col,
					flags,
				};
			});
			const [a, b = a] = cells as [typeof cells[0], typeof cells[0]?];
			const next = moveReference(step, {
				firstRow: Math.min(a.row, b.row), lastRow: Math.max(a.row, b.row),
				firstCol: Math.min(a.col, b.col), lastCol: Math.max(a.col, b.col),
			}, corners.length > 1);
			if (!next) {
				view.setUint8(at, (ptg & 0x60) | (corners.length === 1 ? 0x0a : 0x0b));
				continue;
			}
			corners.forEach(({ rowAt, colAt }, i) => {
				const { row, col, flags } = cells[i]!;
				const other = cells[1 - i] ?? cells[i]!;
				const nextRow = row < other.row || (row === other.row && i === 0) ? next.firstRow : next.lastRow;
				const nextCol = col < other.col || (col === other.col && i === 0) ? next.firstCol : next.lastCol;
				view.setUint16(rowAt, flags & RELATIVE_ROW && base >= 0x2c ? (nextRow - to.firstRow) & 0xffff : nextRow, true);
				view.setUint16(colAt, (flags & 0xc000) | (flags & RELATIVE_COL && base >= 0x2c ? (nextCol - to.firstCol) & 0xff : nextCol), true);
			});
		}
	}
	return data;
}

/** Rows and columns where the cells of a rule start to see something else. */
function breaks(step: ShiftStep, records: readonly XlsRec[]): { along: Set<number>; across: Set<number> } {
	const { references, lane, axis } = step;
	const along = new Set([references.at, references.at + Math.max(0, -references.count)]);
	const across = new Set([lane[0], lane[1] + 1]);
	const sizes = { along: MAX_INDEX[axis] + 1, across: MAX_INDEX[axis === 'row' ? 'col' : 'row'] + 1 };
	for (const record of records)
		for (const { start, length } of formulaSpans(record)) {
			const rgce = record.data.subarray(start, start + length);
			const view = viewOf(rgce);
			for (const { at, base } of ptgTokens(rgce)) {
				if (base !== 0x2c && base !== 0x2d) continue;
				for (const { rowAt, colAt } of cornersOf(base, at)) {
					const flags = view.getUint16(colAt, true);
					const row = flags & RELATIVE_ROW ? view.getUint16(rowAt, true) : undefined;
					const col = flags & RELATIVE_COL ? flags & 0xff : undefined;
					if (isLeft(flags)) continue;
					const [down, side] = axis === 'row' ? [row, col] : [col, row];
					const wrap = (value: number, size: number): number => ((value % size) + size) % size;
					if (down !== undefined)
						for (const edge of [0, references.at, references.at + Math.max(0, -references.count)]) along.add(wrap(edge - down, sizes.along));
					if (side !== undefined) for (const edge of [0, lane[0], lane[1] + 1]) across.add(wrap(edge - side, sizes.across));
				}
			}
		}
	return { along, across };
}

/** Whether a rule has a relative reference to its own column or one further right. */
const looksRight = (record: XlsRec): boolean =>
	formulaSpans(record).some(({ start, length }) => {
		const rgce = record.data.subarray(start, start + length);
		const view = viewOf(rgce);
		return ptgTokens(rgce).some(({ at, base }) => base >= 0x2c && cornersOf(base, at).some(({ colAt }) => (view.getUint16(colAt, true) & RELATIVE_COL) !== 0 && !isLeft(view.getUint16(colAt, true))));
	});

/** `[first, last]` divided before each of the places. */
function divide([first, last]: readonly [number, number], places: ReadonlySet<number>): [number, number][] {
	const starts = [first, ...[...places].filter((at) => at > first && at <= last).sort((a, b) => a - b)];
	return starts.map((start, i) => [start, (starts[i + 1] ?? last + 1) - 1]);
}

interface Part {
	ranges: XlsRange[];
	/** New data of each record with formulas. */
	data: Uint8Array[];
}

/** The rules that one rule becomes; none when its cells were deleted. */
function partsOf(step: ShiftStep, ranges: readonly XlsRange[], records: readonly XlsRec[]): Part[] {
	const fixed = records.some(({ op }) => op !== DV) && records.every((record) => !looksRight(record));
	const { along, across } = breaks(step, records);
	const parts = new Map<string, Part>();
	let count = 0;
	const add = (tile: XlsRange, next: XlsRange, lead: XlsRange, area = next, together = false): void => {
		if (++count > MAX_PARTS) refuse('rule-limit');
		const data = records.map((record) => retarget(step, record, tile, next, lead, together));
		const key = data.map((bytes) => bytes.join()).join(';');
		const part = parts.get(key);
		if (part) part.ranges.push(area);
		else parts.set(key, { ranges: [area], data });
	};
	const { axis, references: cut } = step;
	const moved = cut.at + Math.max(0, -cut.count);
	for (const range of ranges) {
		const [from, to] = alongOf(axis, range);
		const [left, right] = acrossOf(axis, range);
		const piece = (tile: XlsRange): XlsRange => {
			const inside = inLane(step, tile);
			if (cut.count >= 0) return inside && alongOf(axis, tile)[0] >= moved ? rangeOf(axis, [Math.max(from, moved), to], [Math.max(left, step.lane[0]), right]) : range;
			if (right < step.lane[0] || left > step.lane[1]) return range;
			const at = ([first]: readonly [number, number], start: number, places: number[]): number => Math.max(start, ...places.filter((place) => place <= first));
			return rangeOf(axis, [at(alongOf(axis, tile), from, [cut.at, moved]), to], [at(acrossOf(axis, tile), left, [step.lane[0], step.lane[1] + 1]), right]);
		};
		for (const across1 of divide([left, right], across))
			for (const along1 of divide([from, to], along)) {
				const tile = rangeOf(axis, along1, across1);
				const next = moveWith(step, tile, cut);
				// A single cell beside the last row of a query keeps what it looks at, if the rule ends there.
				const beside = fixed && step.refilled !== undefined && cut.count > 0 && to === cut.at && along1[0] === to && !inLane(step, tile) && right >= step.lane[0] && left <= step.lane[1] && left >= step.lane[0] - 1 && right <= step.lane[1] + 1;
				if (next) add(tile, next, beside ? range : piece(tile), next, beside);
				// New cells get the rule of the cells before them.
				if (cut.count > 0 && along1[1] === cut.at - 1 && inLane(step, tile))
					add(tile, tile, range, rangeOf(axis, [cut.at, Math.min(MAX_INDEX[axis], cut.at + cut.count - 1)], across1));
			}
	}
	const out = [...parts.values()];
	for (const part of out) {
		part.ranges = joinRanges(part.ranges);
		if (part.ranges.length > MAX_RANGES) refuse('rule-limit');
	}
	return out;
}

const writeRef = (view: DataView, at: number, { firstRow, lastRow, firstCol, lastCol }: XlsRange): void =>
	[firstRow, lastRow, firstCol, lastCol].forEach((value, i) => view.setUint16(at + i * 2, value, true));

export function readRefs(data: Uint8Array, at: number, count: number): XlsRange[] {
	if (at + count * 8 > data.length) refuse('malformed-records');
	const view = viewOf(data);
	return Array.from({ length: count }, (_, i) => ({
		firstRow: view.getUint16(at + i * 8, true), lastRow: view.getUint16(at + 2 + i * 8, true),
		firstCol: view.getUint16(at + 4 + i * 8, true), lastCol: view.getUint16(at + 6 + i * 8, true),
	}));
}

export function refsBytes(ranges: readonly XlsRange[]): Uint8Array {
	const out = new Uint8Array(ranges.length * 8);
	ranges.forEach((range, i) => writeRef(viewOf(out), i * 8, range));
	return out;
}

const bounds = (ranges: readonly XlsRange[]): XlsRange => ({
	firstRow: Math.min(...ranges.map((range) => range.firstRow)), lastRow: Math.max(...ranges.map((range) => range.lastRow)),
	firstCol: Math.min(...ranges.map((range) => range.firstCol)), lastCol: Math.max(...ranges.map((range) => range.lastCol)),
});

/** Where the list of ranges of a validation starts: it ends the record. */
function validationRanges(record: XlsRec): number {
	const spans = lastFormulaEnd(record);
	if (spans + 2 > record.data.length) refuse('malformed-records');
	return spans;
}

/** Four texts, then two formulas with their size and two unused bytes. */
function lastFormulaEnd({ data }: XlsRec): number {
	const view = viewOf(data);
	try {
		let at = 4;
		for (let i = 0; i < 4; i++) at += 3 + view.getUint16(at, true) * (view.getUint8(at + 2) & 1 ? 2 : 1);
		for (let i = 0; i < 2; i++) at += 4 + view.getUint16(at, true);
		return at;
	} catch (error) {
		if (error instanceof RangeError) refuse('malformed-records');
		throw error;
	}
}

function shiftValidations(step: ShiftStep, records: XlsRec[]): void {
	let change = 0;
	for (let i = 0; i < records.length; i++) {
		const record = records[i]!;
		if (record.op !== DV) continue;
		const at = validationRanges(record);
		const count = viewOf(record.data).getUint16(at, true);
		const parts = partsOf(step, readRefs(record.data, at + 2, count), [record]);
		const next = parts.map(({ ranges, data }) =>
			rec(DV, new ByteWriter().bytes(data[0]!.subarray(0, at)).u16(ranges.length).bytes(refsBytes(ranges)).done()));
		records.splice(i, 1, ...next);
		i += next.length - 1;
		change += next.length - 1;
	}
	const head = records.findIndex(({ op }) => op === DV_COUNT);
	if (!change || head < 0 || records[head]!.data.length < 18) return;
	const data = records[head]!.data.slice();
	const total = viewOf(data).getUint32(14, true) + change;
	viewOf(data).setUint32(14, total, true);
	if (total > 0) records[head] = rec(DV_COUNT, data);
	else records.splice(head, 1);
}

const idAt = (op: number): number => (op === CONDFMT ? 2 : 14);
const idOf = ({ op, data }: XlsRec): number => viewOf(data).getUint16(idAt(op), true) >>> 1;

function headerFor(header: XlsRec, ranges: readonly XlsRange[], id: number): XlsRec {
	const at = idAt(header.op);
	const data = header.data.slice(0, at + 10);
	const view = viewOf(data);
	view.setUint16(at, (id << 1) | (view.getUint16(at, true) & 1), true);
	writeRef(view, at + 2, bounds(ranges));
	if (header.op === CONDFMT12) writeRef(view, 4, bounds(ranges));
	return rec(header.op, new ByteWriter().bytes(data).u16(ranges.length).bytes(refsBytes(ranges)).done());
}

/** The conditional formats of a sheet with the cells they are for. */
export function rangesOf(records: readonly XlsRec[]): { record: XlsRec; ranges: XlsRange[] }[] {
	return records.filter(({ op }) => op === CONDFMT || op === CONDFMT12).map((record) => {
		const at = idAt(record.op);
		if (record.data.length < at + 12) refuse('malformed-records');
		return { record, ranges: readRefs(record.data, at + 12, viewOf(record.data).getUint16(at + 10, true)) };
	});
}

/** The formulas of a rule for cells whose first one is given. Excel makes an error of a reference that would be above or left of the sheet there. */
function onSheet(record: XlsRec, { firstRow, firstCol }: XlsRange): Uint8Array {
	const data = record.data.slice();
	for (const { start, length } of formulaSpans(record)) {
		const rgce = data.subarray(start, start + length);
		const view = viewOf(rgce);
		for (const { at, ptg, base } of ptgTokens(rgce)) {
			if (base !== 0x2c && base !== 0x2d) continue;
			const off = cornersOf(base, at).some(({ rowAt, colAt }) => {
				const flags = view.getUint16(colAt, true);
				const row = view.getUint16(rowAt, true);
				return (flags & RELATIVE_ROW && row > MAX_INDEX.row >> 1 && firstRow + row <= MAX_INDEX.row) || (isLeft(flags) && firstCol + (flags & 0xff) <= MAX_INDEX.col);
			});
			if (off) view.setUint8(at, (ptg & 0x60) | (base === 0x2c ? 0x0a : 0x0b));
		}
	}
	return data;
}

const extensionsOf = (records: readonly XlsRec[], id: number): XlsRec[] => records.filter(({ op, data }) => op === CFEX && data.length >= 18 && viewOf(data).getUint16(16, true) === id);

/** What a conditional format does, apart from where. */
export function ruleContent(records: readonly XlsRec[], header: XlsRec): string {
	const id = idOf(header);
	const extensions = header.op === CONDFMT ? extensionsOf(records, id) : [];
	if (extensions.some(({ data }) => viewOf(data).getUint32(12, true) !== 0)) return `id ${id}`;
	// Without the area, the number of the group and the priority.
	const parts = extensions.map(({ data }) => `${data.subarray(18, 22).join()};${data.subarray(24).join()}`);
	for (let i = records.indexOf(header) + 1; [CF, CF12].includes(records[i]?.op ?? 0); i++) parts.push(records[i]!.op === CF ? records[i]!.data.join() : `id ${id}`);
	return parts.join(';');
}

/** Use a conditional format for other cells; without any it is removed. */
export function writeRanges(records: XlsRec[], header: XlsRec, ranges: readonly XlsRange[]): void {
	if (ranges.length > MAX_RANGES) refuse('rule-limit');
	const id = idOf(header);
	const start = records.indexOf(header);
	let end = start + 1;
	while ([CF, CF12].includes(records[end]?.op ?? 0)) end++;
	const extensions = header.op === CONDFMT ? extensionsOf(records, id) : [];
	const withArea = (record: XlsRec): XlsRec => {
		const data = RULE_RECORDS.has(record.op) ? onSheet(record, bounds(ranges)) : record.data.slice();
		if (record.op !== CF) writeRef(viewOf(data), 4, bounds(ranges));
		return rec(record.op, data);
	};
	for (const extension of extensions) {
		const at = records.indexOf(extension);
		const parts = viewOf(extension.data).getUint32(12, true) !== 0 && records[at + 1]?.op === CF12 ? 2 : 1;
		records.splice(at, parts, ...(ranges.length ? records.slice(at, at + parts).map(withArea) : []));
	}
	const own = records.slice(start + 1, end).map((record) => (ranges.length ? withArea(record) : record));
	records.splice(start, end - start, ...(ranges.length ? [headerFor(header, ranges, id), ...own] : []));
}

function shiftFormats(step: ShiftStep, records: XlsRec[]): void {
	const headers = records.filter(({ op }) => op === CONDFMT || op === CONDFMT12);
	if (!headers.length) return;
	let highest = Math.max(...headers.map(idOf));
	for (const header of headers) {
		const at = idAt(header.op);
		if (header.data.length < at + 12) refuse('malformed-records');
		const id = idOf(header);
		const start = records.indexOf(header);
		const own: XlsRec[] = [];
		while ([CF, CF12].includes(records[start + 1 + own.length]?.op ?? 0)) own.push(records[start + 1 + own.length]!);
		// What Excel 2007 added to the group: each extension, and the rule after it if it brings one.
		const added: { extension: XlsRec; rule?: XlsRec }[] = [];
		if (header.op === CONDFMT)
			records.forEach((record, i) => {
				if (record.op !== CFEX || record.data.length < 18 || viewOf(record.data).getUint16(16, true) !== id) return;
				const rule = viewOf(record.data).getUint32(12, true) !== 0 ? records[i + 1] : undefined;
				added.push({ extension: record, ...(rule?.op === CF12 ? { rule } : {}) });
			});
		const rules = [...own, ...added.flatMap(({ rule }) => (rule ? [rule] : []))];
		const parts = partsOf(step, readRefs(header.data, at + 12, viewOf(header.data).getUint16(at + 10, true)), rules);
		const ids = parts.map((_, i) => (i ? ++highest : id));
		if (highest > 0x7fff) refuse('rule-limit');
		const ruleFor = (rule: XlsRec, part: Part): XlsRec => {
			const data = part.data[rules.indexOf(rule)]!.slice();
			if (rule.op === CF12) writeRef(viewOf(data), 4, bounds(part.ranges));
			return rec(rule.op, data);
		};
		// From the end, so that the positions before stay.
		for (const { extension, rule } of [...added].reverse()) {
			const next = parts.flatMap((part, i) => {
				const data = extension.data.slice();
				writeRef(viewOf(data), 4, bounds(part.ranges));
				viewOf(data).setUint16(16, ids[i]!, true);
				return [rec(CFEX, data), ...(rule ? [ruleFor(rule, part)] : [])];
			});
			records.splice(records.indexOf(extension), rule ? 2 : 1, ...next);
		}
		records.splice(start, 1 + own.length, ...parts.flatMap((part, i) => [headerFor(header, part.ranges, ids[i]!), ...own.map((rule) => ruleFor(rule, part))]));
	}
}

export function shiftRules(step: ShiftStep, records: XlsRec[]): void {
	shiftValidations(step, records);
	shiftFormats(step, records);
}

/**
 * Rules for all rows of a list still are after its size changed without a move of cells. References
 * to all rows follow in conditional formats; Excel leaves those of validations alone.
 */
export function resizeRules(step: ShiftStep, records: XlsRec[]): void {
	const { whole } = step;
	if (!whole) return;
	const resized = (ranges: readonly XlsRange[]): XlsRange[] => joinRanges(ranges.map((range) => moveReference(step, range) ?? range));
	for (const { record, ranges } of rangesOf(records)) writeRanges(records, record, resized(ranges));
	records.forEach((record, i) => {
		if (record.op !== DV) return;
		const at = validationRanges(record);
		const ranges = resized(readRefs(record.data, at + 2, viewOf(record.data).getUint16(at, true)));
		records[i] = rec(DV, new ByteWriter().bytes(record.data.subarray(0, at)).u16(ranges.length).bytes(refsBytes(ranges)).done());
	});
	const cell = { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0 };
	records.forEach((record, i) => {
		if (record.op !== DV && RULE_RECORDS.has(record.op)) records[i] = rec(record.op, retarget(step, record, cell, cell, cell));
	});
}
