/**
 * Macros of drawings in Excel 3 and 4. They are texts, as formulas would show them: a name or
 * cells of a macro sheet, which is a file of its own.
 *
 * @module legacy-excel-old-macros
 */
import { externalSheet } from './legacy-excel-external-books.js';
import { ByteWriter } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

const PLAIN = /^[\p{L}\p{N}_.]+$/u;
const NAME = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u;
/** Texts of macros, by position of the sheet and number of the drawing. */
export type OldMacros = ReadonlyMap<number, ReadonlyMap<number, string>>;

/** Always in this notation, whatever the settings of the sheet. */
const CELLS = /^R(\d+)C(\d+)(?::R(\d+)C(\d+))?$/i;

interface Target {
	path: string;
	sheet: string;
	/** Whether the text names the sheet, whose names it then means. */
	named?: boolean;
}

/** The file before the `!`, and its sheet. Without quotes only plain names are one. */
function target(text: string): Target | undefined {
	const quoted = /^'((?:[^']|'')+)'$/.exec(text);
	if (!quoted && !PLAIN.test(text.replace(/^\[([^\]]+)\]/, '$1'))) return undefined;
	const full = quoted ? quoted[1]!.replace(/''/g, "'") : text;
	const [, folder = '', book, sheet] = /^(.*?)\[([^\]]+)\](.+)$/.exec(full) ?? [];
	if (book && sheet) return { path: folder + book, sheet, named: true };
	const file = full.slice(Math.max(...['\\', '/', ':'].map((char) => full.lastIndexOf(char))) + 1);
	// The sheet of a file with one sheet has the name of the file.
	const title = file.replace(/\.[^.]*$/, '') || file;
	return file ? { path: full, sheet: title.slice(0, 31) } : undefined;
}

/** The tokens for a macro, or undefined for one that Excel 16 drops too. */
export function oldMacroTokens(editor: XlsWorkbookEditor, text: string): Uint8Array | undefined {
	const { references } = editor;
	const split = text.lastIndexOf('!');
	const macro = text.slice(split + 1);
	const file = split < 0 ? undefined : target(text.slice(0, split));
	if (split >= 0 && !file) return undefined;
	const cells = CELLS.exec(macro);
	if (!cells && (!NAME.test(macro) || macro.length > 255)) return undefined;
	// Excel looks for a file without a folder among those that are open.
	const own = file && externalSheet(editor.stream.globals, file.path, file.sheet, !/[\\/:]/.test(file.path));
	if (cells) {
		const [r1, c1, r2, c2] = [1, 2, 3, 4].map((i) => (cells[i] === undefined ? undefined : Number(cells[i]) - 1)) as [number, number, number?, number?];
		const [lastRow, lastCol] = [r2 ?? r1, c2 ?? c1];
		if (!file || r1 < 0 || c1 < 0 || lastRow < r1 || lastCol < c1 || lastRow > 16383 || lastCol > 255) return undefined;
		const xti = references.sheets({ book: file.path, first: file.sheet, last: file.sheet })!;
		const out = new ByteWriter().u8(r2 === undefined ? 0x3a : 0x3b).u16(xti).u16(r1);
		return (r2 === undefined ? out.u16(c1) : out.u16(lastRow).u16(c1).u16(lastCol)).done();
	}
	if (own) {
		const { ixti, index } = references.bookName(own.book, macro, file?.named ? own.sheet + 1 : 0);
		return new ByteWriter().u8(0x39).u16(ixti).u16(index).u16(0).done();
	}
	const known = references.name(macro);
	return new ByteWriter().u8(0x23).u32(known && known.ixti === undefined ? known.index : references.macroName(macro)).done();
}
