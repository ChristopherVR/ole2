/**
 * Work out field results: references to bookmarks, dates, sequence numbers,
 * formulas, comparisons and document properties, and with the help of the
 * caller page numbers, included files and answers of a reader. Tables of
 * contents, indexes and other results with formatting are built in
 * `doc-edit-field-structures.ts`.
 *
 * @module doc-edit-field-results
 */
import { defaultNumber, datePicture, FieldValueError, generalFormat, numberPicture, skip } from './doc-field-format.js';
import { evaluateFormula, textValue } from './doc-field-formula.js';
import type { FormulaScope } from './doc-field-formula.js';
import { documentPlace, mainPosition, pageText } from './doc-edit-field-entries.js';
import type { DocFieldLayout } from './doc-edit-field-entries.js';
import { buildStructures, countDocument } from './doc-edit-field-structures.js';
import { insertField } from './doc-edit-fields.js';
import { replaceText, sliceRuns } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import type { Splice } from './doc-edit-parts.js';
import { inheritableChpx } from './doc-edit-prl.js';
import { openEditSource, paragraphAt, readBlock } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain, setText } from './doc-edit-text.js';
import { parseFieldCode } from './doc-field-code.js';
import type { FieldWord, ParsedField } from './doc-field-code.js';
import { rangeOf } from './doc-import-content.js';
import type { ImportRequest } from './doc-import-content.js';
import { firstDifference, listPlaces, referenceNumber } from './doc-list-numbers.js';
import type { ListPlace } from './doc-list-numbers.js';
import { decodeDttm } from './doc-notes.js';
import type { DocField } from './doc-objects-types.js';
import type { DocTable, DocTableRow } from './doc-tables.js';
import { unlistedFields } from './doc-unlisted-fields.js';
import { readVariables } from './doc-variables.js';
import { readOleDocumentProperties } from './ole-document-properties.js';
import type { OleBuiltInPropertyName, OleDocumentPropertyValues } from './ole-document-properties.js';

export interface DocUpdateFieldOptions {
	/** Time for DATE and TIME fields. Default: now. */
	now?: Date;
	/** Picture for dates without one of their own. Word uses the short date of the system. Default `M/d/yyyy`. */
	datePicture?: string;
	/** Picture for TIME fields without one of their own. Default `h:mm AM/PM`. */
	timePicture?: string;
	/** Language of month and day names, as a BCP 47 tag. Default `en-US`. */
	locale?: string;
	/** Name for FILENAME fields; they are left alone without it. */
	fileName?: string;
	/** Field names to update, such as `REF`; all that can be worked out when left out. */
	kinds?: readonly string[];
	/**
	 * Page numbers for PAGE, NUMPAGES, SECTIONPAGES and PAGEREF fields, tables of contents and indexes.
	 * Without it only those of them are built that show no page number.
	 */
	layout?: DocFieldLayout;
	/** Content of the file an INCLUDETEXT, INCLUDEPICTURE or LINK field names. `undefined` keeps the result. */
	include?(request: DocIncludeRequest): DocIncludedContent | undefined;
	/** Answer to the question of an ASK or FILLIN field. `undefined` keeps the result. */
	answer?(question: DocFieldQuestion): string | undefined;
	/** Give REF results the formatting of the text they refer to, as Word does. Default false: they look like the old result. */
	referenceFormatting?: boolean;
}

/** What an INCLUDETEXT, INCLUDEPICTURE or LINK field asks for. */
export interface DocIncludeRequest {
	readonly field: 'INCLUDETEXT' | 'INCLUDEPICTURE' | 'LINK';
	/** File name or address, as the field gives it. */
	readonly source: string;
	/** Bookmark of an included text, or the range or item of a link. */
	readonly item: string | undefined;
	/** Class of a linked object, such as `Excel.Sheet.8`. */
	readonly progId: string | undefined;
	readonly instruction: string;
}

/** Text, with `\n` or `\r` between paragraphs, a document, or the bytes of a picture that `addPicture` takes. */
export type DocIncludedContent = { readonly text: string } | DocIncludedDocument | DocIncludedPicture;

/**
 * A document for INCLUDETEXT: its main text, or the bookmark the field names, comes with formatting, styles, lists,
 * tables, pictures and fields. Text with notes, comments, drawings, embedded objects or section breaks is left out
 * and the field skipped.
 */
export interface DocIncludedDocument {
	/** A Word 97-2003 file. */
	readonly document: Uint8Array;
}

export interface DocIncludedPicture {
	readonly picture: Uint8Array;
	/** Size; that of the present picture, or of the file, when left out. */
	readonly widthTwips?: number;
	readonly heightTwips?: number;
}

export interface DocFieldQuestion {
	readonly field: 'ASK' | 'FILLIN';
	readonly prompt: string;
	/** Answer the field suggests. */
	readonly suggestion: string | undefined;
	/** Bookmark an ASK field stores the answer in. */
	readonly bookmark: string | undefined;
	readonly current: string;
}

export interface DocFieldUpdate {
	readonly instruction: string;
	readonly story: DocField['story'];
	/** Where the field begins after the update. */
	readonly cpBegin: number;
	readonly status: 'updated' | 'unchanged' | 'skipped';
	readonly result: string;
	/** Why a field was left as it is. */
	readonly reason?: string;
}

const TEXT_PROPERTIES: Readonly<Record<string, OleBuiltInPropertyName>> = {
	TITLE: 'title', SUBJECT: 'subject', AUTHOR: 'author', KEYWORDS: 'keywords', COMMENTS: 'comments', LASTSAVEDBY: 'lastAuthor', REVNUM: 'revision',
};
const DATE_PROPERTIES: Readonly<Record<string, number>> = { CREATEDATE: 20, SAVEDATE: 24, PRINTDATE: 28 };
/** Names DOCPROPERTY and INFO know, beside those of custom properties. */
const NAMED: Readonly<Record<string, OleBuiltInPropertyName>> = {
	title: 'title', subject: 'subject', author: 'author', keywords: 'keywords', comments: 'comments', lastsavedby: 'lastAuthor', revision: 'revision', revisionnumber: 'revision', revnum: 'revision',
	category: 'category', manager: 'manager', company: 'company', template: 'template', nameofapplication: 'application', createtime: 'created', createdate: 'created',
	lastsavedtime: 'lastSaved', savedate: 'lastSaved', lastprinted: 'lastPrinted', printdate: 'lastPrinted', totaleditingtime: 'editingTime', edittime: 'editingTime',
};
const LOCKED = 0x10;
const MAX_RESULT = 65_536;

export interface FieldValue {
	readonly text: string;
	readonly number?: number;
	/** The result is more than plain text, or depends on the other results: it is built once those are stored. */
	readonly later?: true;
}
type Value = FieldValue;
const LATER: Value = { text: '', later: true };

const CELL = /^([a-z]{1,2})(\d{1,5})$/iu;
const column = (name: string) => [...name.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

export class Updater {
	readonly #src: EditSource;
	readonly #options: DocUpdateFieldOptions;
	readonly #now: Date;
	/** New results by the CP a field begins at. */
	readonly results = new Map<number, string>();
	/** Fields in order, with those in an instruction before the field that holds them. */
	readonly #byStart: readonly DocField[];
	/** With the index and table entries, which show nothing. */
	readonly #shownFields: readonly Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>[];
	readonly #sequences = new Map<string, number>();
	readonly #headings: { cp: number; level: number }[] = [];
	#properties: OleDocumentPropertyValues | undefined;
	readonly #references: readonly number[];
	/** Values that SET and ASK fields gave to bookmarks, by their names in small letters. */
	readonly assigned = new Map<string, { name: string; text: string; field: DocField }>();
	/** Pictures the caller gave for a field. */
	readonly included = new Map<number, DocIncludedPicture | ImportRequest>();

	constructor(src: EditSource, options: DocUpdateFieldOptions) {
		this.#src = src;
		this.#options = options;
		this.#now = options.now ?? new Date();
		this.#byStart = [...src.fields].sort((a, b) => a.cpBegin - b.cpBegin);
		this.#shownFields = [...src.fields, ...unlistedFields(src)].sort((a, b) => a.cpBegin - b.cpBegin);
		const { footnotes, endnotes, comments } = src.structure;
		this.#references = [...footnotes, ...endnotes, ...comments].map((n) => n.refCp);
		const { start, length } = src.ctx.extents.main;
		if (src.fields.some((f) => /^\s*SEQ\b.*\\s/iu.test(f.instruction))) {
			for (const p of src.paragraphs) {
				const sti = src.formatting.styles[p.style]?.sti ?? 0;
				if (p.cpStart >= start && p.cpEnd <= start + length && sti >= 1 && sti <= 9) this.#headings.push({ cp: p.cpStart, level: sti });
			}
		}
	}

	get #picture() { return this.#options.datePicture ?? 'M/d/yyyy'; }
	get #clock() { return this.#options.timePicture ?? 'h:mm AM/PM'; }

	/** Text of `[start, end)` with fields as their results show. */
	#visible(start: number, end: number): string {
		let out = '', at = start;
		for (const f of this.#shownFields) {
			if (f.cpBegin < at || f.cpBegin >= end || f.cpEnd >= end) continue;
			out += this.#src.ctx.text.slice(at, f.cpBegin) + this.#shown(f);
			at = f.cpEnd + 1;
			if (out.length > MAX_RESULT) return skip('result-too-long');
		}
		return out + this.#src.ctx.text.slice(at, Math.max(at, end));
	}

	#shown(f: Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>): string {
		return this.results.get(f.cpBegin) ?? (f.cpSeparator === undefined ? '' : this.#visible(f.cpSeparator + 1, f.cpEnd));
	}

	parse(f: Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>): ParsedField {
		const parts: (string | { value: string })[] = [];
		const end = f.cpSeparator ?? f.cpEnd;
		let at = f.cpBegin + 1;
		for (const inner of this.#byStart) {
			if (inner.cpBegin < at || inner.cpBegin >= end) continue;
			parts.push(this.#src.ctx.text.slice(at, inner.cpBegin), { value: this.#shown(inner) });
			at = inner.cpEnd + 1;
		}
		parts.push(this.#src.ctx.text.slice(at, end));
		return parseFieldCode(parts);
	}

	#bookmark(name: string) {
		return this.#src.bookmarks.find((b) => b.name.toLowerCase() === name.toLowerCase());
	}

	#bookmarkText(name: string): string | undefined {
		const b = this.#bookmark(name);
		return this.assigned.get(name.toLowerCase())?.text ?? (b && withoutMarks(this.#visible(b.cpStart, b.cpEnd)));
	}

	/** Innermost table around a position, with the row and cell it is in. */
	#cellAt(cp: number): { table: DocTable; row: number; cell: number; base: number } | undefined {
		let found: { table: DocTable; row: number; cell: number; base: number } | undefined;
		const visit = (tables: readonly DocTable[]) => {
			for (const table of tables) {
				const base = this.#src.ctx.extents[table.story].start;
				if (cp < base + table.start || cp >= base + table.end) continue;
				table.rows.forEach((r, row) => r.cells.forEach((c, cell) => {
					if (cp < base + c.start || cp >= base + c.end) return;
					found = { table, row, cell, base };
					visit(c.nestedTables);
				}));
			}
		};
		visit(this.#src.structure.tables);
		return found;
	}

	#scope(f: DocField): FormulaScope {
		const place = this.#cellAt(f.cpBegin);
		const textOf = (row: DocTableRow | undefined, cell: number) => {
			const c = row?.cells[cell];
			return c && place ? [this.#visible(place.base + c.start, place.base + c.markCp)] : [];
		};
		return {
			bookmark: (name) => this.#bookmarkText(name),
			cells: (reference) => {
				if (!place) return undefined;
				const { rows } = place.table;
				const [from, to = from] = reference.split(':') as [string, string?];
				const a = CELL.exec(from), b = CELL.exec(to);
				const whole = a ? undefined : /^\d/u.test(from) ? 'row' : 'column';
				const top = a ? Number(a[2]) - 1 : whole === 'row' ? Number(from) - 1 : 0;
				const bottom = b ? Number(b[2]) - 1 : whole === 'row' ? Number(to) - 1 : rows.length - 1;
				const left = a ? column(a[1]!) : whole === 'column' ? column(from) : 0;
				const right = b ? column(b[1]!) : whole === 'column' ? column(to) : 63;
				if (top > bottom || left > right || top < 0) return skip('formula-error');
				if (a && (bottom >= rows.length || rows[top]!.cells.length <= left)) return skip('not-in-the-table');
				return rows.slice(top, bottom + 1).flatMap((r) => r.cells.slice(left, right + 1).flatMap((_, i) => textOf(r, left + i)));
			},
			side: (where) => {
				if (!place) return undefined;
				const { row, cell, table: { rows } } = place;
				if (where === 'above') return rows.slice(0, row).reverse().flatMap((r) => textOf(r, cell));
				if (where === 'below') return rows.slice(row + 1).flatMap((r) => textOf(r, cell));
				const cells = rows[row]!.cells.map((_, i) => i);
				return (where === 'left' ? cells.slice(0, cell).reverse() : cells.slice(cell + 1)).flatMap((i) => textOf(rows[row], i));
			},
		};
	}

	#sequence(f: DocField, p: ParsedField): Value {
		const name = p.args[0]?.text.toLowerCase() ?? skip('bad-instruction');
		if (f.story !== 'main') skip('outside-main-text');
		if (p.args[1]) {
			const b = this.#bookmark(p.args[1].text) ?? skip('missing-bookmark');
			const before = this.#byStart.filter((x) => x.cpBegin < b.cpStart && x.story === 'main').map((x) => [x, this.parse(x)] as const).filter(([, x]) => x.name === 'SEQ' && x.args[0]?.text.toLowerCase() === name && !x.args[1]).at(-1);
			const value = before ? this.#counts.get(before[0].cpBegin) ?? skip('unsupported-field') : 0;
			return { text: String(value), number: value };
		}
		const level = Number(p.switches.get('s') ?? NaN);
		let value = this.#sequences.get(name) ?? 0;
		if (level) {
			const heading = this.#headings.filter((h) => h.cp <= f.cpBegin && h.level <= level).at(-1)?.cp ?? -1;
			if (this.#restarts.get(name) !== heading) value = 0;
			this.#restarts.set(name, heading);
		}
		if (p.switches.has('r')) value = Number(p.switches.get('r') || NaN);
		else if (!p.switches.has('c')) value++;
		if (!Number.isSafeInteger(value)) skip('bad-instruction');
		this.#sequences.set(name, value);
		this.#counts.set(f.cpBegin, value);
		return p.switches.has('h') && !p.formats.length ? { text: '' } : { text: String(value), number: value };
	}
	/** The number a sequence has reached before `cp`, leaving out the fields inside `own`. */
	sequenceBefore(name: string, cp: number, own: DocField): number {
		const wanted = name.toLowerCase();
		this.#sequences.delete(wanted);
		this.#restarts.delete(wanted);
		for (const f of this.#byStart) {
			if (f.cpBegin >= cp || f.story !== 'main' || (f.cpBegin >= own.cpBegin && f.cpEnd <= own.cpEnd)) continue;
			const p = this.parse(f);
			if (p.name === 'SEQ' && p.args[0]?.text.toLowerCase() === wanted && !p.args[1]) this.#sequence(f, p);
		}
		return this.#sequences.get(wanted) ?? 0;
	}
	readonly #counts = new Map<number, number>();
	readonly #restarts = new Map<string, number>();

	#date(p: ParsedField, date: Date, fallback: string): Value {
		for (const key of ['s', 'h', 'u']) if (p.switches.has(key)) skip('unsupported-calendar');
		return { text: datePicture(date, p.switches.get('@') || fallback, this.#options.locale ?? 'en-US') };
	}

	#reference(f: DocField, name: string, p: ParsedField): Value {
		if (p.switches.has('f')) skip('unsupported-switch');
		const assigned = this.assigned.get(name.toLowerCase());
		if (assigned && ![...'nrwp'].some((key) => p.switches.has(key))) return { text: assigned.text, number: textValue(assigned.text) };
		const b = this.#bookmark(name) ?? skip('missing-bookmark');
		const side = b.cpStart < f.cpBegin ? 'above' : 'below';
		if (['n', 'r', 'w'].some((key) => p.switches.has(key))) {
			const text = this.#number(f, b.cpStart, p);
			return p.switches.has('p') ? { text: `${text} ${side}` } : { text, number: textValue(text) };
		}
		if (p.switches.has('p')) return { text: side };
		if (b.cpStart <= f.cpBegin && b.cpEnd > f.cpBegin) skip('refers-to-itself');
		const text = withoutMarks(this.#visible(b.cpStart, b.cpEnd));
		// Pictures and tables are copied with their formatting.
		if ((this.#options.referenceFormatting && !p.formats.some((x) => x.toUpperCase() !== 'MERGEFORMAT')) || /[\u0001\u0007]/u.test(text)) return p.formats.some((x) => !/^(?:MERGE|CHAR)FORMAT$/iu.test(x)) || p.switches.has('#') ? skip('unsupported-format') : LATER;
		return { text, number: textValue(text) };
	}

	/** Page a position is on, in the format of the section at `place`. */
	#page(cp: number, place: number | undefined): Value {
		const { layout } = this.#options;
		if (!layout) return skip('no-layout');
		return pageText(this.#src, layout, cp, place ?? -1) ?? skip('no-page-number');
	}

	#pageReference(f: DocField, p: ParsedField): Value {
		const b = this.#bookmark(p.args[0]?.text ?? skip('bad-instruction')) ?? skip('missing-bookmark');
		const page = this.#page(b.cpStart, mainPosition(this.#src, b.cpStart));
		if (!p.switches.has('p')) return page;
		const own = this.#page(f.cpBegin, documentPlace(this.#src, f.cpBegin));
		return { text: own.text === page.text ? (b.cpStart < f.cpBegin ? 'above' : 'below') : `on page ${page.text}` };
	}

	#question(f: DocField, name: 'ASK' | 'FILLIN', p: ParsedField): Value {
		const [bookmark, prompt] = name === 'ASK' ? [p.args[0]?.text ?? skip('bad-instruction'), p.args[1]?.text] : [undefined, p.args[0]?.text];
		const text = this.#options.answer?.({ field: name, prompt: prompt ?? '', suggestion: p.switches.get('d'), bookmark, current: f.result }) ?? skip('no-answer');
		if (typeof text !== 'string') return skip('invalid-answer');
		return bookmark === undefined ? { text, number: textValue(text) } : this.#assign(f, bookmark, text);
	}

	#assign(f: DocField, name: string, text: string): Value {
		if (!/^[\p{L}_][\p{L}\p{M}\p{N}_]{0,39}$/u.test(name)) skip('invalid-bookmark-name');
		this.assigned.set(name.toLowerCase(), { name, text, field: f });
		return { text };
	}

	#include(f: DocField, name: DocIncludeRequest['field'], p: ParsedField): Value {
		const [progId, source, item] = name === 'LINK' ? p.args.map((a) => a.text) : [undefined, p.args[0]?.text, p.args[1]?.text];
		const content = this.#options.include?.({ field: name, source: source ?? skip('bad-instruction'), item, progId, instruction: f.instruction }) ?? skip('no-content');
		if ('picture' in content) {
			this.included.set(f.cpBegin, content);
			return LATER;
		}
		if ('document' in content) {
			if (name !== 'INCLUDETEXT') return skip('invalid-content');
			const looks = p.formats.map((x) => x.toUpperCase());
			if (p.switches.has('#') || p.switches.has('@') || looks.length > 1 || looks.some((x) => x !== 'MERGEFORMAT' && x !== 'CHARFORMAT')) return skip('unsupported-format');
			const request: ImportRequest = { other: this.#open(content.document), item: item || undefined, look: looks[0] as ImportRequest['look'] };
			rangeOf(request);
			this.included.set(f.cpBegin, request);
			return LATER;
		}
		if (name === 'INCLUDEPICTURE' || typeof content.text !== 'string') return skip('invalid-content');
		return { text: content.text, number: textValue(content.text) };
	}

	readonly #opened = new Map<Uint8Array, EditSource>();
	#open(bytes: unknown): EditSource {
		if (!(bytes instanceof Uint8Array)) return skip('invalid-content');
		const known = this.#opened.get(bytes);
		if (known) return known;
		try {
			const source = openEditSource(bytes);
			this.#opened.set(bytes, source);
			return source;
		} catch {
			return skip('invalid-content');
		}
	}

	/** Paragraph number of `cp`: alone (`\n`), with all levels above it (`\w`) or with those that differ here (`\r`). */
	#number(f: DocField, cp: number, p: ParsedField): string {
		const places = listPlaces(this.#src.formatting);
		const place = places.get(paragraphAt(this.#src, cp).cpStart);
		if (!place) return '0';
		// The place of the field in the list is that of the last paragraph of the list up to it.
		const here = (): ListPlace | undefined => {
			let last: ListPlace | undefined;
			for (const [at, other] of places) if (at <= f.cpBegin && other.lsid === place.lsid && this.#src.ctx.storyOf(at) === f.story) last = other;
			return last;
		};
		const from = p.switches.has('w') ? 0 : p.switches.has('r') ? firstDifference(place, here()) : place.level;
		return referenceNumber(place, from, p.switches.has('t')) ?? skip('unsupported-number-format');
	}

	#property(name: string, p: ParsedField): Value {
		this.#properties ??= readOleDocumentProperties(this.#src.bytes);
		const { builtIn, custom } = this.#properties;
		const own = custom.find((c) => c.name.toLowerCase() === name.toLowerCase());
		const key = NAMED[name.toLowerCase().replaceAll(/\s/gu, '')];
		const value = own ? own.value : key ? builtIn[key] : skip('unknown-property');
		if (own && value === undefined) return skip('unsupported-property');
		if (value === undefined) return { text: '' };
		if (value instanceof Date) return this.#date(p, value, own ? this.#picture : `${this.#picture} ${this.#clock}`);
		if (typeof value === 'boolean') return { text: value ? 'Y' : 'N' };
		if (key === 'editingTime') return minutes(value as number);
		if (typeof value === 'number') return { text: String(value), number: value };
		return { text: String(value), number: textValue(String(value)) };
	}

	#compare(args: readonly FieldWord[]): { result: boolean; rest: readonly FieldWord[] } {
		const [left, op, right] = args;
		if (!left || !op || !right || !/^(?:=|<>|<|>|<=|>=)$/u.test(op.text)) return skip('bad-instruction');
		// A bare word can name a bookmark.
		const operand = (w: FieldWord) => (w.quoted ? undefined : this.#bookmarkText(w.text)) ?? w.text;
		const l = operand(left), r = operand(right);
		const numeric = (t: string) => (/^\s*[-$(]*\.?\d/u.test(t) ? textValue(t) : undefined);
		const a = numeric(l), b = numeric(r);
		let order: number;
		if (a !== undefined && b !== undefined) order = a - b;
		else if ((op.text === '=' || op.text === '<>') && /[*?]/u.test(r)) order = Number(!wildcard(l, r));
		else order = l === r ? 0 : new Intl.Collator(this.#options.locale ?? 'en-US', { sensitivity: 'variant' }).compare(l, r) || 1;
		const result = { '=': order === 0, '<>': order !== 0, '<': order < 0, '>': order > 0, '<=': order <= 0, '>=': order >= 0 }[op.text]!;
		return { result, rest: args.slice(3) };
	}

	#value(f: DocField, p: ParsedField): Value {
		const { name } = p, { args } = p;
		if (name === '=') {
			const { value, look } = evaluateFormula(p.formula, this.#scope(f));
			return { text: defaultNumber(value, look), number: value };
		}
		if (DATE_PROPERTIES[name]) {
			// Word takes these from the DOP ([MS-DOC] 2.7.2) before the document properties.
			const at = this.#src.ctx.pair(31), offset = DATE_PROPERTIES[name]!;
			const t = this.#src.ctx.table.subarray(at.fc + offset, at.fc + Math.min(at.lcb, offset + 4));
			const date = t.length === 4 ? decodeDttm((t[0]! | (t[1]! << 8) | (t[2]! << 16) | (t[3]! << 24)) >>> 0) : undefined;
			this.#properties ??= readOleDocumentProperties(this.#src.bytes);
			const { created, lastSaved, lastPrinted } = this.#properties.builtIn;
			const stored = date ? new Date(date) : { CREATEDATE: created, SAVEDATE: lastSaved, PRINTDATE: lastPrinted }[name];
			return stored ? this.#date(p, stored, `${this.#picture} ${/s/iu.test(this.#clock) ? this.#clock : this.#clock.replace(/mm?/u, '$&:ss')}`) : skip('property-not-set');
		}
		if (TEXT_PROPERTIES[name]) return args.length ? skip('sets-a-property') : this.#property(TEXT_PROPERTIES[name] === 'lastAuthor' ? 'lastsavedby' : TEXT_PROPERTIES[name]!, p);
		switch (name) {
			case 'REF': return this.#reference(f, args[0]?.text ?? skip('bad-instruction'), p);
			case 'DATE': return this.#date(p, this.#now, this.#picture);
			case 'TIME': return this.#date(p, this.#now, this.#clock);
			case 'SEQ': return this.#sequence(f, p);
			case 'IF': {
				const { result, rest } = this.#compare(args);
				const text = rest[result ? 0 : 1]?.text ?? '';
				return { text, number: textValue(text) };
			}
			case 'COMPARE': { const n = Number(this.#compare(args).result); return { text: String(n), number: n }; }
			case 'QUOTE': {
				const text = args.map((a) => (!a.quoted && /^(?:\d{1,5}|0x[\da-f]{1,4})$/iu.test(a.text) ? String.fromCharCode(Number(a.text)) : a.text)).join('');
				return { text, number: textValue(text) };
			}
			case 'DOCPROPERTY': case 'INFO': return args.length > 1 ? skip('sets-a-property') : this.#property(args[0]?.text ?? skip('bad-instruction'), p);
			case 'DOCVARIABLE': {
				const wanted = args[0]?.text.toLowerCase();
				const v = readVariables(this.#src).find((x) => x.name.toLowerCase() === wanted) ?? skip('unknown-variable');
				return { text: v.value, number: textValue(v.value) };
			}
			case 'FILENAME': return p.switches.has('p') || !this.#options.fileName ? skip('file-name-not-known') : { text: this.#options.fileName };
			case 'EDITTIME': return this.#property('edittime', p);
			case 'TOC': case 'INDEX': return LATER;
			case 'NUMWORDS': case 'NUMCHARS': {
				// Inside another field the count is needed at once; elsewhere it includes the new results.
				if (!this.#byStart.some((x) => x.cpBegin < f.cpBegin && x.cpEnd > f.cpEnd)) return LATER;
				const count = countDocument(this.#src)[name === 'NUMWORDS' ? 'words' : 'characters'];
				return { text: String(count), number: count };
			}
			case 'PAGE': return this.#page(f.cpBegin, documentPlace(this.#src, f.cpBegin));
			case 'PAGEREF': return this.#pageReference(f, p);
			case 'NUMPAGES': {
				const count = this.#options.layout ? this.#options.layout.pageCount ?? skip('no-page-number') : skip('no-layout');
				return Number.isSafeInteger(count) && count > 0 ? { text: String(count), number: count } : skip('invalid-page-number');
			}
			case 'SECTION': case 'SECTIONPAGES': {
				const place = documentPlace(this.#src, f.cpBegin), index = place === undefined ? -1 : this.#src.structure.sections.findIndex((s) => place >= s.start && place < s.end);
				// A header shows the section of the page it is on, which is not always the one it is stored with.
				if (index < 0 || (f.story === 'headers' && this.#src.structure.sections.length > 1)) return skip('depends-on-the-page');
				const { layout } = this.#options;
				const n = name === 'SECTION' ? index + 1 : layout ? layout.sectionPageCount?.(index) ?? skip('no-page-number') : skip('no-layout');
				return Number.isSafeInteger(n) && n > 0 ? { text: String(n), number: n } : skip('invalid-page-number');
			}
			case 'SET': return this.#assign(f, args[0]?.text ?? skip('bad-instruction'), args[1]?.text ?? '');
			case 'ASK': case 'FILLIN': return this.#question(f, name, p);
			case 'INCLUDETEXT': case 'INCLUDEPICTURE': case 'LINK': return this.#include(f, name, p);
			default: return this.#bookmark(name) ? this.#reference(f, name, p) : skip('unsupported-field');
		}
	}

	/** The text of a field, or undefined when it is built after the others. */
	compute(f: DocField): string | undefined {
		const p = this.parse(f);
		const wanted = this.#options.kinds?.map((k) => k.toUpperCase());
		// Counting goes on over sequence fields that are left alone.
		if (wanted && !wanted.includes(p.name) && p.name !== 'SEQ') skip('not-selected');
		if (f.formField) skip('form-field');
		const value = this.#value(f, p);
		if (wanted && !wanted.includes(p.name)) skip('not-selected');
		if (f.endFlags & LOCKED) skip('locked');
		if (value.later) return this.#byStart.some((x) => x.cpBegin < f.cpBegin && x.cpEnd > f.cpEnd) ? skip('inside-a-field') : undefined;
		return this.finish(f, p, value);
	}

	#language(f: DocField): number | undefined {
		const at = f.cpBegin + 1;
		return paragraphAt(this.#src, at).runs.find((r) => r.cpStart <= at && at < r.cpEnd)?.props.languageId;
	}

	/** Apply the formats of the field and check that the result can be stored. */
	finish(f: DocField, p: ParsedField, value: Value): string {
		const picture = p.switches.get('#');
		let { text } = value;
		if (picture) text = numberPicture(value.number ?? skip('unsupported-format'), picture);
		text = generalFormat(text, value.number, p.formats, this.#language(f)).replaceAll(/\r\n?|\n/gu, '\r');
		// A picture, note mark or table cannot be copied as text.
		if (/[\u0000-\u0008\u000c\u000e-\u001d]/u.test(text)) skip('unsupported-content');
		// An empty result is stored without its separator; the field is written anew to hold one.
		if (text && f.cpSeparator === undefined && this.#byStart.some((x) => x.cpBegin > f.cpBegin && x.cpEnd < f.cpEnd)) skip('field-without-result');
		// Notes, comments and drawings anchored in the old result would be lost with it.
		const from = f.cpSeparator ?? f.cpEnd, old = this.#src.ctx.text.slice(from + 1, f.cpEnd);
		if (text !== old && (/[\u0002\u0005\u0007\u0008\u000c]/u.test(old) || this.#references.some((cp) => cp > from && cp < f.cpEnd))) skip('result-holds-references');
		return text.length > MAX_RESULT ? skip('result-too-long') : text;
	}

	/** Update order: as fields stand in the text, those inside an instruction first. */
	order(): DocField[] {
		const out: DocField[] = [];
		const open: DocField[] = [];
		const close = (before: number) => { while (open.length && (open.at(-1)!.cpSeparator ?? open.at(-1)!.cpEnd) < before) out.push(open.pop()!); };
		for (const f of this.#byStart) {
			close(f.cpBegin);
			open.push(f);
		}
		close(Infinity);
		return out;
	}
}

/** The marks of notes, comments and drawings do not come along with a text. */
const withoutMarks = (text: string) => text.replaceAll(/[\u0002\u0005\u0008]/gu, '');

const minutes = (ms: number): Value => ({ text: String(Math.floor(ms / 60_000)), number: Math.floor(ms / 60_000) });

/** `?` for one character and `*` for any number, compared without backtracking over the whole pattern. */
function wildcard(text: string, pattern: string): boolean {
	let t = 0, p = 0, star = -1, from = 0;
	while (t < text.length) {
		if (pattern[p] === '*') { star = p++; from = t; }
		else if (p < pattern.length && (pattern[p] === '?' || pattern[p] === text[t])) { p++; t++; }
		else if (star >= 0) { p = star + 1; t = ++from; }
		else return false;
	}
	while (pattern[p] === '*') p++;
	return p === pattern.length;
}

/** Work out the results of all fields, or of the one that begins at `only`, and store those that changed. */
export function updateFields(src: EditSource, options: DocUpdateFieldOptions, only?: number): { outcome: EditOutcome; updates: DocFieldUpdate[] } {
	const updater = new Updater(src, options);
	const updates: (DocFieldUpdate & { readonly field: DocField })[] = [];
	const later: DocField[] = [];
	for (const f of updater.order()) {
		const about = { field: f, instruction: f.instruction, story: f.story, cpBegin: f.cpBegin };
		try {
			const result = updater.compute(f);
			if (only !== undefined && f.cpBegin !== only) continue;
			if (result === undefined) { later.push(f); continue; }
			updater.results.set(f.cpBegin, result);
			updates.push({ ...about, result, status: result === (f.cpSeparator === undefined ? '' : src.ctx.text.slice(f.cpSeparator + 1, f.cpEnd)) ? 'unchanged' : 'updated' });
		} catch (error) {
			if (!(error instanceof FieldValueError)) throw error;
			if (only === undefined || f.cpBegin === only) updates.push({ ...about, result: f.result, status: 'skipped', reason: error.message });
		}
	}
	updates.sort((a, b) => a.cpBegin - b.cpBegin);
	const changed = updates.filter((u) => u.status === 'updated');
	// A result that is replaced takes the fields inside it along.
	const lost = (u: { field: DocField }) => changed.some((o) => o.field !== u.field && o.field.cpSeparator !== undefined && u.field.cpBegin > o.field.cpSeparator && u.field.cpEnd < o.field.cpEnd);
	const kept = changed.filter((u) => !lost(u));
	const outcome = store(src, kept);
	const moved = (cp: number) => kept.reduce((n, u) => n + (u.field.cpEnd < cp ? u.result.length - (u.field.cpSeparator === undefined ? -1 : u.field.cpEnd - u.field.cpSeparator - 1) : 0), cp);
	const simple = updates.filter((u) => u.status !== 'updated' || kept.includes(u)).map(({ field: _, ...u }) => ({ ...u, cpBegin: moved(u.cpBegin) }));
	const names = [...updater.assigned.values()].filter((x) => updater.results.has(x.field.cpBegin)).map((x) => ({ name: x.name, cpBegin: moved(x.field.cpBegin) }));
	if (!later.length && !names.length) return { outcome, updates: simple };
	return buildStructures(src, outcome, simple, {
		fields: later.map((f) => ({ cpBegin: moved(f.cpBegin), included: updater.included.get(f.cpBegin) })), names, options,
		create: (s) => new Updater(s, options),
	});
}

/** Plain results of one story are written together, from the last to the first. */
export function store(src: EditSource, updates: readonly (DocFieldUpdate & { readonly field: DocField })[]): EditOutcome {
	const steps: ((s: EditSource) => EditOutcome)[] = [];
	let batch: { story: string; splices: Splice[] } | undefined;
	// By the place of the result: that of a field inside an instruction comes before the one of the field around it.
	for (const { field, result } of [...updates].sort((a, b) => b.field.cpEnd - a.field.cpEnd)) {
		if (field.cpSeparator === undefined) {
			batch = undefined;
			steps.push((s) => replaceText(s, field.cpBegin, field.cpEnd + 1, ''), (s) => insertField(s, field.cpBegin, src.ctx.text.slice(field.cpBegin + 1, field.cpEnd), result, {}));
			continue;
		}
		const start = field.cpSeparator + 1, end = field.cpEnd;
		const simple = !/[\u0000-\u0008\u000c-\u001d]/u.test(src.ctx.text.slice(start, end) + result) && !/\r/u.test(src.ctx.text.slice(start, end) + result);
		if (!simple) {
			batch = undefined;
			steps.push((s) => setText(s, start, end, result));
			continue;
		}
		const p = paragraphAt(src, start);
		const from = Math.max(p.cpStart, start - (end > start ? 0 : 1));
		const [look] = sliceRuns(readBlock(src, p.cpStart, p.cpEnd).runs, from - p.cpStart, from - p.cpStart + 1);
		const splice: Splice = { start, end, text: result, runs: result ? [{ length: result.length, grpprl: inheritableChpx(look!.grpprl) }] : [] };
		if (batch?.story !== field.story) {
			const added = { story: field.story as string, splices: [] as Splice[] };
			batch = added;
			steps.push((s) => writeSplices(s, added.splices));
		}
		batch!.splices.unshift(splice);
	}
	return steps.length ? chain(src, steps) : { bytes: src.bytes, text: src.ctx.text, moves: [] };
}
