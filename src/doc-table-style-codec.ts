/**
 * The stored form of the built-in table styles in doc-table-style-data: the
 * property lists Word 16 writes, as hexadecimal digits. `A` to `Z` are colours,
 * one for each variant of a style, and the letters after `f` common parts.
 *
 * @module doc-table-style-codec
 */

/** Property lists of a table style without their style index. */
export interface TableStyleLists {
	readonly table: Uint8Array;
	readonly paragraph: Uint8Array;
	readonly character: Uint8Array;
}

export interface TableStyleFamily {
	readonly name: string;
	/** `sti` of the plain style, then of accents 1 to 6; 0 when another entry has the variant. */
	readonly ids: readonly number[];
	readonly priority: number;
	/** Shown in the gallery at once. */
	readonly shown: boolean;
	/** Table, paragraph and character properties, separated by `|`. */
	readonly lists: string;
	/** For each colour, its red, green and blue in every variant; `-` is the automatic colour. */
	readonly colors: string;
}

const AUTO = '000000ff';

function bytes(hex: string): Uint8Array {
	const out = new Uint8Array(hex.length / 2);
	for (let i = 0; i < out.length; i++) out[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
	return out;
}

/** The property lists of the style with the identifier `ids[variant]`. */
export function decodeTableStyle(family: TableStyleFamily, variant: number, parts: string): TableStyleLists {
	const common = parts.split('|');
	const columns = family.colors ? family.colors.split('|').map((column) => column.split(',')) : [];
	const text = family.lists
		.replace(/[g-z]/gu, (c) => common[c.charCodeAt(0) - 103]!)
		.replace(/[A-Z]/gu, (c) => {
			const column = columns[c.charCodeAt(0) - 65]!, color = column[variant]!;
			return color === '-' ? AUTO : `${color}00`;
		});
	const [table = '', paragraph = '', character = ''] = text.split('|');
	return { table: bytes(table), paragraph: bytes(paragraph), character: bytes(character) };
}
