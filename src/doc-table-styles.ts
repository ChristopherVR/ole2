/**
 * Table styles: borders, shading and bands of the whole table, and the parts
 * (first row, corner, band, ...) that get formatting of their own
 * ([MS-DOC] 2.9.41 CNFOperand, 2.6.3, "Applying Properties" steps 7 to 9).
 *
 * @module doc-table-styles
 */
import { readBrc, readShd } from './doc-brc.js';
import type { DocBorder, DocShading } from './doc-brc.js';
import { applyCharSprms } from './doc-char-props.js';
import type { DocCharProps, DocFontNames, DocFontRefs } from './doc-char-props.js';
import { applyParaSprms } from './doc-para-props.js';
import type { DocParaProps } from './doc-para-props.js';
import { findSprm, parseGrpprl, u16, u8 } from './doc-sprm.js';
import type { DocRawSprm, SprmBudget } from './doc-sprm.js';
import type { DocStyle } from './doc-styles.js';
import { isPartFont, markPartFont, partFontName } from './doc-word-fonts.js';

/** Parts of a table in the order their formatting is applied, with their CNFC values. Later ones win. */
export const TABLE_PARTS = {
	oddRows: 0x40, evenRows: 0x80, oddColumns: 0x10, evenColumns: 0x20, lastColumn: 8, firstColumn: 4, lastRow: 2, firstRow: 1,
	bottomLeft: 0x800, bottomRight: 0x400, topRight: 0x100, topLeft: 0x200,
} as const;

export type DocTablePart = keyof typeof TABLE_PARTS;
export const EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const;
export type DocTableEdge = (typeof EDGES)[number];

/** Records for the edges of a part, in the order of {@link EDGES}. */
export const PART_BORDERS = [0xd47f, 0xd681, 0xd680, 0xd682, 0xd683, 0xd684] as const;
export const PART_SHADING = 0xd687;
export const BASE_BORDERS = 0xd613;
export const VERTICAL_ALIGN = 0x347c;
export const ROW_BANDS = 0x3488;
export const COLUMN_BANDS = 0x3489;
export const CONDITIONS = { table: 0xd66a, paragraph: 0xc666, character: 0xca85 } as const;

export interface DocTablePartFormat {
	/** `null` for an edge the part clears. */
	readonly borders: { readonly [K in DocTableEdge]?: DocBorder | null };
	readonly shading: DocShading | undefined;
	readonly verticalAlign: 'top' | 'center' | 'bottom' | undefined;
	readonly character: Readonly<DocCharProps>;
	readonly paragraph: Readonly<DocParaProps>;
}

/** What a table style itself says, without the styles it is based on. */
export interface DocTableStyleFormat {
	readonly borders: { readonly [K in DocTableEdge]?: DocBorder };
	readonly shading: DocShading | undefined;
	readonly verticalAlign: 'top' | 'center' | 'bottom' | undefined;
	/** Rows and columns in one band. */
	readonly rowsPerBand: number;
	readonly columnsPerBand: number;
	readonly parts: { readonly [K in DocTablePart]?: DocTablePartFormat };
}

const ALIGN = ['top', 'center', 'bottom'] as const;

/** Give the fonts of a property bag their names; numbers from the parts of a table style are no places in the font table. */
export function nameFonts(props: DocCharProps, nameOf: (id: number) => string | undefined): DocCharProps {
	const ids = props.fontIds;
	if (!ids) return props;
	const names: DocFontNames = {}, places: DocFontRefs = {};
	for (const slot of ['ascii', 'eastAsia', 'hAnsi', 'cs'] as const) {
		const id = ids[slot];
		if (id === undefined) continue;
		const name = isPartFont(id) ? partFontName(id) : nameOf(id);
		if (!isPartFont(id)) places[slot] = id;
		if (name) names[slot] = name;
	}
	if (Object.keys(places).length) props.fontIds = places;
	else delete props.fontIds;
	if (Object.keys(names).length) props.fonts = names;
	return props;
}

/** The records of one part, or `undefined` when the style does not mention it. */
function partSprms(sprms: readonly DocRawSprm[], opcode: number, cnfc: number, budget: SprmBudget): DocRawSprm[] {
	return sprms.flatMap((s) => (s.opcode === opcode && u16(s.operand) === cnfc ? parseGrpprl(s.operand.subarray(2), budget) : []));
}

export function readTableStyle(style: DocStyle, budget: SprmBudget): DocTableStyleFormat {
	const table = style.tableSprms ?? [];
	const look = (sprms: readonly DocRawSprm[]) => {
		const shd = findSprm(sprms, PART_SHADING);
		const align = findSprm(sprms, VERTICAL_ALIGN);
		return { shading: shd && readShd(shd.operand), verticalAlign: align && ALIGN[u8(align.operand) ?? 0] };
	};
	const base = findSprm(table, BASE_BORDERS);
	const borders: Partial<Record<DocTableEdge, DocBorder>> = {};
	EDGES.forEach((edge, i) => {
		const b = base && readBrc(base.operand, i * 8);
		if (b) borders[edge] = b;
	});
	const parts: Partial<Record<DocTablePart, DocTablePartFormat>> = {};
	for (const [name, cnfc] of Object.entries(TABLE_PARTS) as [DocTablePart, number][]) {
		const t = partSprms(table, CONDITIONS.table, cnfc, budget);
		const p = partSprms(style.paragraphSprms, CONDITIONS.paragraph, cnfc, budget);
		const c = partSprms(style.characterSprms, CONDITIONS.character, cnfc, budget);
		if (!t.length && !p.length && !c.length) continue;
		const edges: Partial<Record<DocTableEdge, DocBorder | null>> = {};
		EDGES.forEach((edge, i) => {
			const b = findSprm(t, PART_BORDERS[i]!);
			if (b) edges[edge] = readBrc(b.operand) ?? null;
		});
		const character: DocCharProps = {}, paragraph: DocParaProps = {};
		applyCharSprms(character, c.map(markPartFont));
		nameFonts(character, () => undefined);
		applyParaSprms(paragraph, p);
		parts[name] = { borders: edges, ...look(t), character, paragraph };
	}
	return {
		borders, ...look(table), parts,
		rowsPerBand: u8(findSprm(table, ROW_BANDS)?.operand ?? new Uint8Array(0)) ?? 1,
		columnsPerBand: u8(findSprm(table, COLUMN_BANDS)?.operand ?? new Uint8Array(0)) ?? 1,
	};
}

/** Which parts of its style a table uses (TLP.grfatl). */
export interface DocTableStyleOptions {
	readonly firstRow: boolean;
	readonly lastRow: boolean;
	readonly firstColumn: boolean;
	readonly lastColumn: boolean;
	readonly rowBands: boolean;
	readonly columnBands: boolean;
}

export const LOOK_BITS = { firstRow: 0x20, lastRow: 0x40, firstColumn: 0x80, lastColumn: 0x100, rowBands: 0x200, columnBands: 0x400 } as const;
/** The band bits switch their bands off. */
const INVERTED = 0x600;

export function readTableLook(sprms: readonly DocRawSprm[]): DocTableStyleOptions {
	const tlp = findSprm(sprms, 0x740a);
	// Without a record Word shows the bands and no special rows or columns.
	const bits = ((tlp && u16(tlp.operand, 2)) ?? 0) ^ INVERTED;
	return Object.fromEntries(Object.entries(LOOK_BITS).map(([key, bit]) => [key, (bits & bit) !== 0])) as unknown as DocTableStyleOptions;
}

export const tableLookBits = (look: DocTableStyleOptions): number =>
	(Object.entries(LOOK_BITS) as [keyof DocTableStyleOptions, number][]).reduce((n, [key, bit]) => n | (look[key] ? bit : 0), 0) ^ INVERTED;
