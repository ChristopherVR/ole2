/**
 * Which names of sheets and workbooks stand in quotes in formula text. The rules were found by naming
 * a sheet in Excel 16 and reading a formula that refers to it: 2,600 names of letters, digits, `_` and
 * `.`, and every character from U+0080 to U+FFFF.
 *
 * @module legacy-excel-sheet-quote
 */

/** Ranges of characters from U+0080 on that need quotes, as distances in base 36: `gap` or `gap-length`. */
const QUOTED =
	'0-w 2-1 2-1 3 2-1 2 d jh-1 5-5 4 4 2 l aq-c 13-1 2-6 14-8 1a 2 3 3 2-7 s-4 4-c 5-1 4-1 2-1 e-3 2 1r b-3 2v ' +
	'18-e 1p-1 2u-d 1k-2 2-79 1m-1 j-1 6-2 d-1 b 3-7 6 4 9-1 3-1 n 8 2-2 5-1 a-1 3-1 5-7 2-3 3 6-1 m-5 4 7-3 3-1 ' +
	'n 8 3 3 3-1 2 6-3 3-1 4-2 2-6 5 2-6 h-a 4 a 4 n 8 3 6-1 b 4 4-1 2-e 5-1 b 2-e 4 9-1 3-1 n 8 3 6-1 a-1 3-1 ' +
	'4-7 3-3 3 6-1 d-f 3 7-2 4 5-2 3 2 3-2 3-2 4-2 d-3 6-2 4 5-1 2-5 2-d m-5 4 9 4 o b 6-2 9 4 5-6 3 3-5 5-1 b-7 ' +
	'9-1 3 9 4 o b 6-1 a 4 5-6 3-6 2 5-1 b 3-e 3 9 4 o h-2 9 4 5-8 2-7 5-1 h-2 8-1 3 j-2 p a 2-1 8-2 2-3 7 2 9-h ' +
	'3-c 1n-3 h b-12 3 2-1 3 2-1 2-5 5 8 4 2 2-1 3 e 4-1 6 2 7-1 b-1 3-x 5-e 14-3 b 11-3 l 7-3 9 11 g 3-1b 23-5 ' +
	'23-3 15-9 18 2-2 2j-4 1x-4 2b-5 22 5-1 8 2 5-1 16 5-1 y 5-1 8 2 5-1 g 1m 5-1 1w-3 3-7 l-2 r-5 2e-b h9-1 9-8 ' +
	's-4 24-2 4-e e 8-a m-a l-b e 4 3-b 2d-2 2-2 4-1 b-5 b-g 5 b-5 2h-7 18-2c u-2 d-3 d-3 2-4 15-1 6-a 17-5 r-5 ' +
	'b-5 1p-6b 25-3 b-6 t-2 18-2 d-1x 1l-7 b-2 1e-3l 6g-m 7t-1 7-1 13-1 7-1 9 2 2 2 w-1 1i g f-1 7 k-1 4 a i-1 5 ' +
	'3-1 3-1 3-2 d 3 2-4 2-7 2-c 2-b 7-4 9-1 a-1 f-2 6-a n-p y-e 29-2 1j-6 be-1 5a-n 14-o c-k fz-1 u-2 5-1o 5 5-1 ' +
	't 10 2 5-2 2 8-1 8-d w-2 p f 6-1 5 2-2 n-9 b8-l 1s-3 x-1 9c-2 6-4q 1c 1c h e-1 30-h 2-1 13-9 1j-8 2-f o-8 8 ' +
	'8 8 8 8 8 8 8 x-1a 2-27 r 2i-b 69-f 15-4 k d 3 2f-1 8 2o-4 16-2 2n 15-7 11-b 1c 11-b 4w mfi-2 1k-1k 7i-2 t-j ' +
	'x-1 i-8 3 q-2v 3y-31 1e-j 1h-b 1y-a b-11 1c 11-4r 1k-8 f-1 b-bp 8md-2j 6r3-1 1o-4 2z-11 8-b 6-4 r 6 2 3 3 ' +
	'31-w a4-h 1t-1 1j-13 f-1 h-f 8-8 3 j-3 b 5 f 5-3 6 3s-1 2 2n-1 2n-2 7-1 7-1 7-1 4-2 8 8-9 6-1';

let quoted: RegExp | undefined;
/** Finds a character that needs quotes wherever it is. */
const special = (): RegExp => {
	if (quoted) return quoted;
	const hex = (code: number): string => `\\u${code.toString(16).padStart(4, '0')}`;
	let at = 0x80;
	let set = '';
	for (const item of QUOTED.split(' ')) {
		const [gap = '0', length = '0'] = item.split('-');
		const from = at + parseInt(gap, 36);
		at = from + parseInt(length, 36);
		set += `${hex(from)}-${hex(at)}`;
	}
	return (quoted = new RegExp(`[^\\w.\\u0080-\\uffff]|[${set}]`));
};

/** Whether formula text can have a character in a name without quotes. */
export const isBare = (char: string): boolean => char.length === 1 && !special().test(char);

const within = (digits: string, limit: number): boolean => digits === '' || (Number(digits) >= 1 && Number(digits) <= limit);
const [ROWS, COLUMNS] = [1048576, 16384];

/** Names that begin like a cell in either notation, `TRUE` and `FALSE`. */
function looksLikeReference(name: string): boolean {
	if (/^(true|false)$/i.test(name)) return true;
	const cell = /^([a-z]{1,3})(\d+)$/i.exec(name);
	if (cell) {
		const column = [...cell[1]!.toUpperCase()].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
		if (column <= COLUMNS && within(cell[2]!, ROWS)) return true;
	}
	const whole = /^(?:r(\d*))?(?:c(\d*))?$/i.exec(name);
	if (whole && within(whole[1] ?? '', ROWS) && within(whole[2] ?? '', COLUMNS)) return true;
	const row = /^r(\d+)(?![\d.])/i.exec(name);
	if (row && within(row[1]!, ROWS)) return true;
	const column = /^r?c(\d+)(?![\d.])/i.exec(name);
	return column !== null && within(column[1]!, COLUMNS);
}

const quote = (text: string): string => `'${text.replace(/'/g, "''")}'`;

/** Quote a sheet name for a formula when Excel would (spaces, punctuation, cell-like names). */
export function quoteSheetName(name: string): string {
	return name === '' || /^[\d.]/.test(name) || special().test(name) || looksLikeReference(name) ? quote(name) : name;
}

/** `[Book.xls]Sheet`, with the folder in front, as it stands before the `!`. Names like cells need no quotes here. */
export function quoteBookSheet(folder: string, book: string, sheet: string): string {
	const bare = folder === '' && !special().test(book) && sheet !== '' && !/^[\d.]/.test(sheet) && !special().test(sheet);
	const text = `${folder}[${book}]${sheet}`;
	return bare ? text : quote(text);
}
