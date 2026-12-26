/**
 * Fonts in the parts of a table style, such as its first row. Word 16 does not
 * write their place in the font table of the file but their number in a list
 * of its own, and reads them so. The numbers up to 43 are the same in every
 * session; later ones go to fonts in the order Word meets them, so that Word
 * itself shows another font when it opens such a file again.
 *
 * @module doc-word-fonts
 */
import { refuse } from './doc-edit-error.js';
import type { DocRawSprm } from './doc-sprm.js';

const WORD_FONTS: readonly string[] = [
	'Times New Roman', 'Arial', 'Courier New', 'Symbol', 'Helvetica', 'Courier', 'Tms Rmn', 'Helv',
	'New York', 'System', 'Wingdings', 'MS Mincho', 'Batang', 'SimSun', 'PMingLiU', 'MS Gothic',
	'Dotum', 'SimHei', 'MingLiU', 'Mincho', 'Gulim', 'Century', 'Angsana New', 'Cordia New',
	'Mangal', 'Latha', 'Sylfaen', 'Vrinda', 'Raavi', 'Shruti', 'Sendnya', 'Gautami',
	'Tunga', 'Estrangelo Edessa', 'Cambria Math', 'Yu Gothic', 'DengXian', 'Calibri', 'Calibri Light', 'Palatino Linotype',
	'Verdana', 'Arial Unicode MS', 'Aptos', 'Aptos Display',
];

/** Number of a font for a part of a table style. */
export function partFontNumber(name: unknown): number {
	if (typeof name !== 'string' || !name) return refuse('invalid-formatting');
	const at = WORD_FONTS.findIndex((f) => f.toLowerCase() === name.toLowerCase());
	return at < 0 ? refuse('unsupported-table-part-font') : at;
}

/** Set in the number of a font that comes from a part of a table style; a font table has fewer entries. */
const PART = 0x8000;
const FONT_SPRMS: ReadonlySet<number> = new Set([0x4a4f, 0x4a50, 0x4a51, 0x4a5e]);

/** A record of a part of a table style, with its font number marked for {@link partFontName}. */
export function markPartFont(sprm: DocRawSprm): DocRawSprm {
	if (!FONT_SPRMS.has(sprm.opcode) || sprm.operand.length < 2) return sprm;
	return { ...sprm, operand: Uint8Array.of(sprm.operand[0]!, sprm.operand[1]! | (PART >> 8)) };
}

export const isPartFont = (id: number): boolean => id >= PART;
export const partFontName = (id: number): string | undefined => WORD_FONTS[id - PART];
