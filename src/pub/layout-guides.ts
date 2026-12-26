/**
 * Layout guides of a master page: the margins and the columns and rows
 * between them. They only help to place things and are never printed.
 *
 * @module pub/layout-guides
 */

import { setFields } from './edit-shapes.js';
import { fieldOf, FT, longField, numberOf, structField, trueField, withField, wordField, type PubField } from './fields.js';
import { refusePub } from './refusal.js';
import { PAGE, type PubSession } from './session.js';
import { EMU, isNumber } from './shape-look.js';

export interface PubLayoutGuides {
	/** Distance from the edges of the page, in points. */
	readonly margins: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
	readonly columns: number;
	readonly rows: number;
	/** Room between two columns and between two rows, in points. */
	readonly columnGapPoints: number;
	readonly rowGapPoints: number;
}
export interface PubLayoutGuidesChange {
	readonly margins?: Partial<PubLayoutGuides['margins']>;
	readonly columns?: number;
	readonly rows?: number;
	readonly columnGapPoints?: number;
	readonly rowGapPoints?: number;
}
/** Fields of the guides object. Half a gap is stored, and one line more than there are columns. */
export const GUIDES = { count: 1, list: 2, page: 3, columnGap: 4, rowGap: 5, columns: 6, rows: 7, position: 1 } as const;
/** Marks of a line: the first one, one in between and the last one. */
const MARKS = { first: 3, last: 2, edge: 4 } as const;
/** As many columns or rows as Publisher sets up. */
const MOST = 256;

/** Places of the lines along one side, as Publisher spreads them. */
export function guidePlaces(first: number, last: number, parts: number, half: number): number[] {
	const step = (last - first + 2 * half) / parts;
	return Array.from({ length: parts + 1 }, (_, i) => Math.round(i === 0 ? first : i === parts ? last : first + i * step - half));
}
const line = (at: number, i: number, all: readonly number[]): PubField =>
	structField(0, [longField(GUIDES.position, at), ...(i < all.length - 1 && i > 0 ? [trueField(MARKS.last), trueField(MARKS.first)] : [trueField(i ? MARKS.last : MARKS.first), trueField(MARKS.edge)])]);

/** Fields that hold the guides of a page of this size, in EMU. */
export function guideFields({ width, height }: { readonly width: number; readonly height: number }, guides: PubLayoutGuides): PubField[] {
	const emu = (points: number): number => Math.round(points * EMU);
	const { left, top, right, bottom } = guides.margins;
	const [columnGap, rowGap] = [emu(guides.columnGapPoints / 2), emu(guides.rowGapPoints / 2)];
	const lines = [guidePlaces(emu(left), width - emu(right), guides.columns, columnGap), guidePlaces(emu(top), height - emu(bottom), guides.rows, rowGap)].map((places) => places.map(line));
	return [
		longField(GUIDES.count, lines[0]!.length + lines[1]!.length), { id: GUIDES.list, type: FT.array, fields: lines.flat() }, structField(GUIDES.page, [longField(1, width), longField(2, height)]),
		longField(GUIDES.columnGap, columnGap), longField(GUIDES.rowGap, rowGap), wordField(GUIDES.columns, guides.columns + 1), wordField(GUIDES.rows, guides.rows + 1),
	];
}
/** The guides that the lines stand for; undefined when they do not make up at least one column and one row. */
export function guidesFrom(columns: readonly number[], rows: readonly number[], size: { readonly width: number; readonly height: number }, gaps: readonly [number, number]): PubLayoutGuides | undefined {
	if (columns.length < 2 || rows.length < 2) return undefined;
	const points = (value: number): number => Math.round((value / EMU) * 1000) / 1000;
	return Object.freeze({
		margins: Object.freeze({ left: points(columns[0]!), top: points(rows[0]!), right: points(size.width - columns.at(-1)!), bottom: points(size.height - rows.at(-1)!) }),
		columns: columns.length - 1,
		rows: rows.length - 1,
		columnGapPoints: points(2 * gaps[0]),
		rowGapPoints: points(2 * gaps[1]),
	});
}
export function readLayoutGuides(session: PubSession, page: number): PubLayoutGuides | undefined {
	const handle = numberOf(session.page(page).fields, PAGE.guides);
	if (handle === undefined) return undefined;
	const fields = session.fields(handle);
	const places = (fieldOf(fields, GUIDES.list)?.fields ?? []).map((item) => numberOf(item.fields, GUIDES.position) ?? 0);
	const columns = numberOf(fields, GUIDES.columns) ?? 0;
	return guidesFrom(places.slice(0, columns), places.slice(columns), session.pageSize, [numberOf(fields, GUIDES.columnGap) ?? 0, numberOf(fields, GUIDES.rowGap) ?? 0]);
}
export function setLayoutGuides(session: PubSession, page: number, change: PubLayoutGuidesChange): void {
	const handle = numberOf(session.page(page).fields, PAGE.guides);
	const now = readLayoutGuides(session, page);
	if (handle === undefined || !now) return refusePub('Only master pages have layout guides');
	const next: PubLayoutGuides = {
		margins: { ...now.margins, ...change.margins },
		columns: change.columns ?? now.columns,
		rows: change.rows ?? now.rows,
		columnGapPoints: change.columnGapPoints ?? now.columnGapPoints,
		rowGapPoints: change.rowGapPoints ?? now.rowGapPoints,
	};
	for (const count of [next.columns, next.rows]) if (!Number.isInteger(count) || count < 1 || count > MOST) refusePub(`Layout guides make 1 to ${MOST} columns and rows`);
	const { left, top, right, bottom } = next.margins;
	for (const value of [left, top, right, bottom, next.columnGapPoints, next.rowGapPoints]) if (!isNumber(value, 0, 17280)) refusePub('Margins and gaps must be 0 points or more');
	const { width, height } = session.pageSize;
	const room = (side: number, margins: number, count: number, gap: number): boolean => side / EMU - margins - (count - 1) * gap > 0;
	if (!room(width, left + right, next.columns, next.columnGapPoints) || !room(height, top + bottom, next.rows, next.rowGapPoints)) refusePub('The margins and gaps leave no room on the page');
	setFields(session, handle, (fields) => guideFields({ width, height }, next).reduce((list, field) => withField(list, field.id, field), fields));
}
