/**
 * Insert, unlink and delete fields. A field is its three marks in the text
 * plus entries in the story's field table ([MS-DOC] 2.8.25, 2.9.88 to 2.9.90).
 *
 * @module doc-edit-fields
 */
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits } from './doc-edit-format.js';
import type { DocCharacterFormatChange } from './doc-edit-format-types.js';
import { characterContext, checkRemoval, editableText, neighbourFormatting, replaceText, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import type { Splice } from './doc-edit-parts.js';
import { concatBytes, editGrpprl, filterPrls, prl } from './doc-edit-prl.js';
import { locate, u32 } from './doc-edit-pictures.js';
import { paragraphAt, readBlock } from './doc-edit-source.js';
import type { DataStore, EditSource } from './doc-edit-source.js';
import { parseFieldInstruction } from './doc-field-instruction.js';
import type { DocField } from './doc-objects-types.js';

export interface DocNewFieldOptions {
	/** Formatting of the result. */
	characterFormat?: DocCharacterFormatChange | undefined;
}

export interface DocNewHyperlinkOptions extends DocNewFieldOptions {
	/** Address of a web page or file. */
	url?: string | undefined;
	/** Bookmark in the target, or in this document without `url`. */
	anchor?: string | undefined;
	tooltip?: string | undefined;
	target?: string | undefined;
	/** Text of a link added at a position. */
	text?: string | undefined;
}

/** Field types ([MS-DOC] 2.9.90) by the name that starts the field code. */
const TYPES: ReadonlyMap<string, number> = new Map(Object.entries({
	REF: 0x03, SET: 0x06, IF: 0x07, INDEX: 0x08, STYLEREF: 0x0a, SEQ: 0x0c, TOC: 0x0d, INFO: 0x0e, TITLE: 0x0f,
	SUBJECT: 0x10, AUTHOR: 0x11, KEYWORDS: 0x12, COMMENTS: 0x13, LASTSAVEDBY: 0x14, CREATEDATE: 0x15, SAVEDATE: 0x16,
	PRINTDATE: 0x17, REVNUM: 0x18, EDITTIME: 0x19, NUMPAGES: 0x1a, NUMWORDS: 0x1b, NUMCHARS: 0x1c, FILENAME: 0x1d,
	TEMPLATE: 0x1e, DATE: 0x1f, TIME: 0x20, PAGE: 0x21, '=': 0x22, QUOTE: 0x23, PAGEREF: 0x25, ASK: 0x26, FILLIN: 0x27,
	NEXT: 0x29, NEXTIF: 0x2a, SKIPIF: 0x2b, MERGEREC: 0x2c, PRINT: 0x30, EQ: 0x31, GOTOBUTTON: 0x32, MACROBUTTON: 0x33,
	AUTONUMOUT: 0x34, AUTONUMLGL: 0x35, AUTONUM: 0x36, SYMBOL: 0x39, MERGEFIELD: 0x3b, USERNAME: 0x3c, USERINITIALS: 0x3d,
	USERADDRESS: 0x3e, DOCVARIABLE: 0x40, SECTION: 0x41, SECTIONPAGES: 0x42, INCLUDEPICTURE: 0x43, INCLUDETEXT: 0x44,
	FILESIZE: 0x45, NOTEREF: 0x48, TOA: 0x49, MERGESEQ: 0x4b, AUTOTEXT: 0x4f, COMPARE: 0x50, ADVANCE: 0x54,
	DOCPROPERTY: 0x55, HYPERLINK: 0x58, AUTOTEXTLIST: 0x59, LISTNUM: 0x5a, BIDIOUTLINE: 0x5c, ADDRESSBLOCK: 0x5d, GREETINGLINE: 0x5e,
}));

const HAS_SEPARATOR = 0x80;
const SPECIAL = prl(0x0855, 1);
/** Look of a new link: blue and underlined. */
const LINK: DocCharacterFormatChange = { color: '0000FF', underline: 'single' };

function fieldCode(value: unknown): { text: string; type: number } {
	const text = editableText(value).trim();
	if (text.includes('\r')) refuse('invalid-text');
	const { name } = parseFieldInstruction(text);
	const type = TYPES.get(name.startsWith('=') ? '=' : name);
	return type === undefined ? refuse('unsupported-field-type') : { text: ` ${text} `, type };
}

export interface FieldCode {
	text: string;
	type: number;
	/** Record in the `Data` stream for a data character at the end of the code. */
	data?: { offset: number; store: DataStore } | undefined;
	endFlags?: number;
	/** Storage and preview of an embedded object. */
	object?: { id: number; picture: number; store: DataStore } | undefined;
}

/** Marks and code of a field around the text `[start, end)`, or around `result` at a position. */
export function wrapField(src: EditSource, start: number, end: number, code: FieldCode, result: string, options: DocNewFieldOptions): EditOutcome {
	const story = storyAt(src, start, end);
	const p = paragraphAt(src, start);
	if (end > p.cpEnd - 1) refuse('spans-paragraphs');
	if (tableRole(p) === 'row') refuse('table-row-mark');
	if (src.ctx.text[start] === '\u0005' && story === 'comments') refuse('comment-reference');
	if (result.includes('\r')) refuse('invalid-text');
	if (end > start) checkRemoval(src, start, end, false);
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const base = neighbourFormatting(block, start - p.cpStart, end - p.cpStart);
	const fonts = new FontEditor(src.ctx);
	const look = options.characterFormat ? editGrpprl(base, characterEdits(options.characterFormat, characterContext(src, fonts))) : base;
	const mark = concatBytes([filterPrls(base, (op) => op !== 0x0855), SPECIAL]);
	const { data } = code;
	const head = `\u0013${code.text}${data ? '\u0001' : ''}\u0014`;
	const opening = [{ length: 1, grpprl: mark }, { length: code.text.length, grpprl: base }, ...(data ? [{ length: 1, grpprl: locate(base, data.offset, true) }] : []), { length: 1, grpprl: mark }];
	const begin = [{ offset: 0, ch: 0x13, value: code.type }, { offset: head.length - 1, ch: 0x14, value: 0xff }];
	const closing = { ch: 0x15, value: HAS_SEPARATOR | (code.endFlags ?? 0) };
	const font = fonts.table();
	const tables = new Map(font ? [font] : []);
	if (end === start) {
		const { object } = code;
		const text = `${head}${object ? '\u0001' : result}\u0015`;
		const shown = object ? { length: 1, grpprl: locate(base, object.picture) } : { length: result.length, grpprl: look };
		// The separator of an object names its storage: sprmCPicLocation, sprmCFOle2 and sprmCFObj.
		if (object) opening[opening.length - 1] = { length: 1, grpprl: concatBytes([mark, prl(0x6a03, ...u32(object.id)), prl(0x080a, 1), prl(0x0856, 1)]) };
		const store = object?.store ?? data?.store;
		return writeSplices(src, [{
			start, end, text, runs: [...opening, shown, { length: 1, grpprl: mark }],
			fieldMarks: [...begin, { offset: text.length - 1, ...closing }],
		}], tables, store && { data: store.data!, hasPictures: object !== undefined });
	}
	return writeSplices(src, [
		{ start, end: start, text: head, runs: opening, fieldMarks: begin },
		{ start: end, end, text: '\u0015', runs: [{ length: 1, grpprl: mark }], fieldMarks: [{ offset: 0, ...closing }] },
	], tables);
}

/** Add a field with a stored result at a position. */
export function insertField(src: EditSource, at: number, instruction: unknown, result: unknown, options: DocNewFieldOptions): EditOutcome {
	return wrapField(src, at, at, fieldCode(instruction), editableText(result), options);
}

const ENTRY_FIELDS = new Set(['XE', 'TC', 'RD']);
/** sprmCFFldVanish with the value Word gives the text of these fields. */
const VANISH = prl(0x0802, 0x81);

/** Add an entry for an index or a table of contents. Word lists these fields in no table. */
export function insertEntryField(src: EditSource, at: number, instruction: unknown): EditOutcome {
	const code = editableText(instruction).trim();
	if (code.includes('\r')) refuse('invalid-text');
	if (!ENTRY_FIELDS.has(parseFieldInstruction(code).name)) refuse('unsupported-field-type');
	storyAt(src, at, at);
	const p = paragraphAt(src, at);
	if (tableRole(p) === 'row') refuse('table-row-mark');
	const text = `\u0013 ${code} \u0015`;
	const base = concatBytes([neighbourFormatting(readBlock(src, p.cpStart, p.cpEnd), at - p.cpStart, at - p.cpStart), VANISH]);
	const mark = { length: 1, grpprl: concatBytes([base, prl(0x6a03, ...u32(0)), SPECIAL]) };
	return writeSplices(src, [{ start: at, end: at, text, runs: [mark, { length: text.length - 2, grpprl: base }, mark] }]);
}

const quoted = (value: unknown): string => {
	const text = editableText(value);
	if (text === '' || /["\r]/u.test(text)) refuse('invalid-text');
	return `"${text.replaceAll('\\', '\\\\')}"`;
};

/** Make existing text a link, or add a link with its own text. */
export function insertHyperlink(src: EditSource, start: number, end: number, options: DocNewHyperlinkOptions): EditOutcome {
	const { url, anchor, tooltip, target, text } = options;
	if (url === undefined && anchor === undefined) refuse('invalid-hyperlink');
	const code = ['HYPERLINK', ...(url === undefined ? [] : [quoted(url)]),
		...([['l', anchor], ['o', tooltip], ['t', target]] as const).flatMap(([key, value]) => (value === undefined ? [] : [`\\${key} ${quoted(value)}`]))].join(' ');
	if (end === start) return wrapField(src, start, end, fieldCode(code), editableText(text ?? url ?? anchor), { characterFormat: options.characterFormat ?? LINK });
	if (text !== undefined) refuse('invalid-hyperlink');
	return wrapField(src, start, end, fieldCode(code), '', {});
}

/** Look given to text that becomes a link. */
export const linkFormat = (options: DocNewHyperlinkOptions): DocCharacterFormatChange => options.characterFormat ?? LINK;

/** Delete a field with its code and result. */
export function removeField(src: EditSource, field: DocField): EditOutcome {
	return replaceText(src, field.cpBegin, field.cpEnd + 1, '');
}

/** Keep only the result of a field, as ordinary text. */
export function unlinkField(src: EditSource, field: DocField): EditOutcome {
	if (field.cpSeparator === undefined) return refuse('field-without-result');
	// Pictures and objects in the code part go with it.
	checkRemoval(src, field.cpBegin + 1, field.cpSeparator, false);
	const cut = (start: number, end: number): Splice => ({ start, end, text: '', runs: [], fieldMarks: [] });
	return writeSplices(src, [cut(field.cpBegin, field.cpSeparator + 1), cut(field.cpEnd, field.cpEnd + 1)]);
}
