/**
 * Reading a merge list that is a text file: a table with the names of the
 * columns in its first line and a comma, semicolon, tab or bar between values.
 *
 * @module pub/merge-list
 */

import { refusePub } from './refusal.js';

export interface PubMergeListOptions {
	/** Sign between two values. Without it, the one that the first line has most often. */
	readonly delimiter?: string;
	/** Name of the encoding, such as `windows-1250`. Without it UTF-8 or UTF-16 when the file is that, otherwise `windows-1252`. */
	readonly encoding?: string;
}
export interface PubMergeList {
	/** Names of the columns, in their order. */
	readonly columns: readonly string[];
	/** Values by the name of their column, as `publication.merge()` takes them. */
	readonly records: readonly Readonly<Record<string, string>>[];
}
const DELIMITERS = [',', ';', '\t', '|'];
const MAX_COLUMNS = 255;
const MAX_ROWS = 1_000_000;

function textIn(data: Uint8Array, encoding: string | undefined): string {
	const decode = (label: string, fatal = false): string => {
		try {
			return new TextDecoder(label, { fatal }).decode(data);
		} catch {
			return refusePub(fatal ? 'The merge list is damaged' : `The encoding ${label} is not known`);
		}
	};
	if (encoding !== undefined) return decode(encoding);
	if (data[0] === 0xff && data[1] === 0xfe) return decode('utf-16le');
	if (data[0] === 0xfe && data[1] === 0xff) return decode('utf-16be');
	try {
		return new TextDecoder('utf-8', { fatal: true }).decode(data);
	} catch {
		return decode('windows-1252');
	}
}

/** Values of all lines. Quotes keep the delimiter, line breaks and, doubled, quotes. */
function* linesOf(text: string, delimiter: string): Generator<string[]> {
	let values: string[] = [];
	for (let at = 0; at <= text.length; ) {
		let value = '';
		const quoted = text[at] === '"';
		if (quoted) {
			for (at++; ; at++) {
				const end = text.indexOf('"', at);
				if (end < 0) refusePub('The merge list has a quote without an end');
				value += text.slice(at, end);
				at = end + 1;
				if (text[at] !== '"') break;
				value += '"';
			}
		}
		const start = at;
		while (at < text.length && text[at] !== delimiter && text[at] !== '\n' && text[at] !== '\r') at++;
		value += text.slice(start, at);
		values.push(value);
		if (text[at] === delimiter) {
			at++;
			continue;
		}
		if (values.length > 1 || value || quoted) yield values;
		values = [];
		at += text[at] === '\r' && text[at + 1] === '\n' ? 2 : 1;
	}
}
function mostUsed(text: string): string {
	const [first = ''] = /^(?:"(?:[^"]|"")*"|[^"\r\n])*/u.exec(text) ?? [];
	const plain = first.replace(/"(?:[^"]|"")*"/gu, '');
	const count = (sign: string): number => plain.split(sign).length;
	return DELIMITERS.reduce((best, sign) => (count(sign) > count(best) ? sign : best));
}

/** Read a list from the text or the bytes of a CSV or tab-separated file. */
export function readMergeList(data: Uint8Array | string, { delimiter, encoding }: PubMergeListOptions = {}): PubMergeList {
	if (typeof data !== 'string' && !(data instanceof Uint8Array)) refusePub('A merge list must be text or bytes');
	if (delimiter !== undefined && (typeof delimiter !== 'string' || delimiter.length !== 1 || /["\r\n]/u.test(delimiter))) refusePub('The delimiter of a merge list must be one character, not a quote or line break');
	const text = (typeof data === 'string' ? data : textIn(data, encoding)).replace(/^\ufeff/u, '');
	const lines = linesOf(text, delimiter ?? mostUsed(text));
	const columns = (lines.next().value as string[] | undefined)?.map((name) => name.trim());
	if (!columns || columns.length > MAX_COLUMNS) refusePub(`A merge list needs 1 to ${MAX_COLUMNS} columns`);
	const names = new Set(columns.map((name) => name.toLowerCase()));
	if (names.has('') || names.size < columns.length) refusePub('Every column of a merge list needs a name of its own');
	const records: Readonly<Record<string, string>>[] = [];
	for (const values of lines) {
		if (records.length === MAX_ROWS) refusePub(`A merge list can have at most ${MAX_ROWS} records`);
		if (values.length > columns.length) refusePub(`Record ${records.length + 1} of the merge list has more values than there are columns`);
		records.push(Object.freeze(Object.fromEntries(columns.map((name, i) => [name, values[i] ?? '']))));
	}
	return Object.freeze({ columns: Object.freeze(columns), records: Object.freeze(records) });
}
