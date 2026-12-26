/**
 * Text formatting that cells get from the style of their table ([MS-DOC]
 * 2.4.6.6, part 1): the style itself, then the parts the cell belongs to. It
 * lies below the paragraph style.
 *
 * @module doc-table-style-text
 */
import { findSprm, parseGrpprl, sprmUint } from './doc-sprm.js';
import type { DocRawSprm } from './doc-sprm.js';
import type { StoryContext } from './doc-story.js';
import type { DocStyle } from './doc-styles.js';
import type { DocTable, DocTableRow } from './doc-tables.js';
import { COLUMN_BANDS, CONDITIONS, readTableLook, ROW_BANDS } from './doc-table-styles.js';
import type { DocTableStyleOptions } from './doc-table-styles.js';
import { markPartFont } from './doc-word-fonts.js';

/** Where a cell stands in its table. */
export interface CellPlace {
	readonly row: number;
	readonly rows: number;
	/** Rows marked as headers count as the first row. */
	readonly header: boolean;
	readonly headers: number;
	readonly cell: number;
	readonly cells: number;
	readonly column: number;
}

/** A part of the table a cell belongs to. */
export interface Region {
	readonly cnfc: number;
	/** Whether the neighbour on each side belongs to the same part. */
	readonly up: boolean;
	readonly down: boolean;
	readonly left: boolean;
	readonly right: boolean;
}

/** The number of the band, or `undefined` for a row or column that has formatting of its own. */
const band = (at: number, first: number, size: number, own: boolean) => (own ? undefined : Math.floor((at - first) / size));

/** Rows at the top that count as the first row. */
export function headerRows(rows: readonly DocTableRow[]): number {
	let headers = 1;
	while (headers < rows.length && rows[headers - 1]!.props?.isHeader && rows[headers]!.props?.isHeader) headers++;
	return headers;
}

/** Parts a cell belongs to, in the order they apply. A style without a band size (0) has no bands. */
export function tableRegions(place: CellPlace, look: DocTableStyleOptions, style: { readonly rows: number; readonly columns: number }): Region[] {
	const { row, rows, cell, cells, column, headers } = place;
	const top = look.firstRow && place.header;
	const isLast = (r: number) => look.lastRow && r === rows - 1 && !(look.firstRow && r < headers);
	const left = look.firstColumn && cell === 0;
	const right = look.lastColumn && cell === cells - 1 && !left;
	const out: Region[] = [];
	const wide = { left: cell > 0, right: cell < cells - 1 };
	const tall = { up: row > 0, down: row < rows - 1 };
	const firstBand = look.firstRow ? headers : 0;
	const rowBand = band(row, firstBand, style.rows, top || isLast(row));
	if (look.rowBands && style.rows && rowBand !== undefined) {
		const same = (r: number) => r >= firstBand && r < rows && band(r, firstBand, style.rows, isLast(r)) === rowBand;
		out.push({ cnfc: rowBand % 2 ? 0x80 : 0x40, ...wide, up: same(row - 1), down: same(row + 1) });
	}
	const firstColumn = look.firstColumn ? 1 : 0;
	const columnBand = band(column, firstColumn, style.columns, left || right);
	if (look.columnBands && style.columns && columnBand !== undefined) {
		const same = (c: number, i: number) => i >= firstColumn && i < cells && band(c, firstColumn, style.columns, look.lastColumn && i === cells - 1) === columnBand;
		out.push({ cnfc: columnBand % 2 ? 0x20 : 0x10, ...tall, left: same(column - 1, cell - 1), right: same(column + 1, cell + 1) });
	}
	if (left || right) out.push({ cnfc: left ? 4 : 8, ...tall, left: false, right: false });
	if (top) out.push({ cnfc: 1, ...wide, up: row > 0, down: row + 1 < headers });
	else if (isLast(row)) out.push({ cnfc: 2, ...wide, up: false, down: false });
	const corner = (top || isLast(row)) && (left || right);
	if (corner) out.push({ cnfc: top ? (left ? 0x200 : 0x100) : left ? 0x800 : 0x400, up: false, down: false, left: false, right: false });
	return out;
}

/** Text formatting of the cells of one part of one table. */
export interface TableTextLayer {
	readonly id: number;
	readonly paragraph: readonly DocRawSprm[];
	readonly character: readonly DocRawSprm[];
}

interface StyleText {
	readonly istd: number;
	readonly chain: readonly DocStyle[];
	readonly rows: number;
	readonly columns: number;
}

interface Segment {
	readonly start: number;
	readonly end: number;
	readonly layer: TableTextLayer;
}

/** Finds the layer below a paragraph by the CP of its mark. */
export function tableTextLayers(ctx: StoryContext, styles: readonly (DocStyle | undefined)[], tables: readonly DocTable[]): (cp: number) => TableTextLayer | undefined {
	const known = new Map<number, StyleText | undefined>();
	const styleText = (istd: number): StyleText | undefined => {
		if (known.has(istd)) return known.get(istd);
		const chain: DocStyle[] = [];
		for (let at: number | undefined = istd; at !== undefined && chain.length < 64; at = styles[at]?.basedOn) {
			const style = styles[at];
			if (style?.type !== 'table' || chain.includes(style)) break;
			chain.unshift(style);
		}
		const size = (opcode: number) => chain.reduce((n, s) => findSprm(s.tableSprms ?? [], opcode)?.operand[0] ?? n, 0);
		const text = chain.some((s) => s.paragraphSprms.length || s.characterSprms.length) ? { istd, chain, rows: size(ROW_BANDS), columns: size(COLUMN_BANDS) } : undefined;
		known.set(istd, text);
		return text;
	};
	const layers = new Map<string, TableTextLayer>();
	const layer = (style: StyleText, parts: readonly number[]): TableTextLayer => {
		const key = `${style.istd}:${parts.join()}`;
		let hit = layers.get(key);
		if (!hit) {
			const collect = (lists: readonly (readonly DocRawSprm[])[], opcode: number) => [
				...lists.flatMap((sprms) => sprms.filter((s) => s.opcode !== opcode)),
				...parts.flatMap((cnfc) => lists.flatMap((sprms) => sprms.flatMap((s) =>
					(s.opcode === opcode && s.operand.length > 2 && (s.operand[0]! | (s.operand[1]! << 8)) === cnfc ? parseGrpprl(s.operand.subarray(2), ctx.budget).map(markPartFont) : [])))),
			];
			hit = {
				id: layers.size + 1,
				paragraph: collect(style.chain.map((s) => s.paragraphSprms), CONDITIONS.paragraph),
				character: collect(style.chain.map((s) => s.characterSprms), CONDITIONS.character),
			};
			layers.set(key, hit);
		}
		return hit;
	};
	const segments: Segment[] = [];
	const visit = (table: DocTable): void => {
		const base = ctx.extents[table.story].start;
		const { rows } = table;
		const headers = headerRows(rows);
		rows.forEach((row, r) => {
			const sprms = row.props?.sprms ?? [];
			const own = findSprm(sprms, 0x563a);
			const style = own && styleText(sprmUint(own));
			const look = style && readTableLook(sprms);
			row.cells.forEach((cell, c) => {
				const found = style && layer(style, tableRegions({
					row: r, rows: rows.length, header: r < headers, headers, cell: c, cells: row.cells.length, column: cell.gridColumn,
				}, look!, style).map((x) => x.cnfc));
				let at = cell.start;
				const add = (end: number) => { if (found && end > at) segments.push({ start: base + at, end: base + end, layer: found }); };
				for (const nested of cell.nestedTables) {
					add(nested.start);
					visit(nested);
					at = nested.end;
				}
				add(cell.end);
			});
		});
	};
	tables.forEach(visit);
	segments.sort((a, b) => a.start - b.start);
	return (cp) => {
		let lo = 0, hi = segments.length;
		while (lo < hi) {
			const mid = (lo + hi) >>> 1;
			if (segments[mid]!.end <= cp) lo = mid + 1;
			else hi = mid;
		}
		const hit = segments[lo];
		return hit && hit.start <= cp ? hit.layer : undefined;
	};
}
