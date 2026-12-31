/**
 * Hyperlinks and fields of a story (TOKN chunks) and the cell ends of a table
 * (TCD chunks). Both are filed under the position of the story in the list.
 *
 * @module pub/tokens
 */

import { encodeBlock, joinBytes, longField, numberOf, PubFormatError, sameBytes, encodeFields, withField, type PubField } from './fields.js';
import { chunkOf, readBlocks, readTable, withChunk, writeTable, type PubQuill } from './quill.js';
import { itemText, readList, writeList } from './text-format.js';

const LINK = 0x08c0;
/** Links in the text of a bar for web navigation. */
const BAR_LINK = 0x03f0;
/** Fields of a token: what it is, its length and its kind. */
const TOKEN = { family: 0, length: 1, kind: 2 } as const;

export interface QuillToken {
	/** Position in the story. */
	readonly start: number;
	readonly length: number;
	readonly fields: readonly PubField[];
	readonly extra: readonly PubField[];
	/** Stored string: an address, a date format or a page reference. */
	readonly value?: Uint8Array;
}
export interface TokenTable {
	readonly tokens: readonly QuillToken[];
	/** Header of the string list, kept because it holds a time stamp. */
	readonly strings?: Uint8Array;
	readonly flags: number;
}

/** Each record only states what differs from the one before it. */
function inherit(blocks: readonly (readonly PubField[])[]): PubField[][] {
	let current: PubField[] = [];
	return blocks.map((block) => {
		for (const field of block) current = withField(current, field.id, field);
		return current;
	});
}
function difference(blocks: readonly (readonly PubField[])[]): PubField[][] {
	return blocks.map((block, i) =>
		block.filter((field) => {
			const before = blocks[i - 1]?.find((other) => other.id === field.id);
			return !before || !sameBytes(encodeFields([before]), encodeFields([field]));
		}),
	);
}

export function readTokens(quill: PubQuill, story: number): TokenTable | undefined {
	const chunk = chunkOf(quill, 'TOKN', story);
	if (!chunk) return undefined;
	const { positions, rest, size, flags } = readTable(chunk.data);
	const count = positions.length - 1;
	const length = quill.stories[story]!.end - quill.stories[story]!.start;
	if (size !== 12) throw new PubFormatError('Unknown Quill field table');
	const first = readBlocks(rest, count);
	const second = readBlocks(rest.subarray(first.end), count);
	const tail = rest.subarray(first.end + second.end);
	const strings = tail.length >= 20 ? readList(tail) : [];
	const extras = inherit(second.blocks);
	const tokens = inherit(first.blocks).map((fields, i): QuillToken => {
		const start = positions[i]!;
		const span = numberOf(fields, TOKEN.length) ?? 0;
		if (start < (i ? positions[i - 1]! : 0) || start + span > length) throw new PubFormatError('Invalid Quill field position');
		const index = numberOf(extras[i], 0);
		return { start, length: span, fields, extra: extras[i]!, value: index === undefined ? undefined : strings[index] };
	});
	return { tokens, flags, ...(tail.length >= 20 ? { strings: tail } : {}) };
}

export function writeTokens(quill: PubQuill, story: number, table: TokenTable | undefined): PubQuill {
	if (!table?.tokens.length) return withChunk(quill, 'TOKN', story, undefined);
	const strings: Uint8Array[] = [];
	const extras = table.tokens.map((token) => {
		const index = token.value ? strings.push(token.value) - 1 : 0xffffffff;
		return withField(token.extra, 0, longField(0, index, 0x22));
	});
	const fields = table.tokens.map((token) => withField(token.fields, TOKEN.length, longField(TOKEN.length, token.length, 0x22)));
	const { start, end } = quill.stories[story]!;
	const data = writeTable({
		size: 12,
		flags: table.flags,
		positions: [...table.tokens.map((token) => token.start), end - start],
		rest: joinBytes([
			...difference(fields).map(encodeBlock),
			...difference(extras).map(encodeBlock),
			...(strings.length ? [writeList(table.strings, strings)] : []),
		]),
	});
	return withChunk(quill, 'TOKN', story, data);
}

export type PubFieldKind = 'pageNumber' | 'date' | 'merge' | 'phonetic' | 'horizontalInVertical' | 'sample' | 'businessInformation' | 'other';
/** A sample is text of a wizard that waits for text of the user, who replaces all of it by typing. */
export const TOKEN_KIND = { pageNumber: -5, phonetic: -4, horizontalInVertical: -3, merge: 0, date: 6, sample: 7, businessInformation: 9 } as const;
export const fieldToken = (kind: number, length: number): PubField[] => [
	longField(TOKEN.family, 0, 0x22),
	longField(TOKEN.length, length, 0x22),
	longField(TOKEN.kind, kind, 0x22),
];
export const tokenKind = (token: QuillToken): number => (numberOf(token.fields, TOKEN.kind) ?? 0) | 0;
export const isLink = (token: QuillToken): boolean => [LINK, BAR_LINK].includes(numberOf(token.fields, TOKEN.family) ?? 0);
export const linkFields = (kind: number, length: number): PubField[] => [
	longField(TOKEN.family, LINK, 0x22),
	longField(TOKEN.length, length, 0x22),
	longField(TOKEN.kind, kind, 0x22),
];
export const tokenText = (token: QuillToken): string | undefined => token.value && itemText(token.value).text;

/** End of each table cell: the position of its last paragraph mark. */
export function readCellEnds(quill: PubQuill, story: number): number[] | undefined {
	const chunk = chunkOf(quill, 'TCD', story);
	if (!chunk) return undefined;
	const { positions } = readTable(chunk.data);
	const length = quill.stories[story]!.end - quill.stories[story]!.start;
	if (positions.at(-1) !== length || positions.some((at, i) => i > 0 && at <= positions[i - 1]!))
		throw new PubFormatError('Invalid table cell positions');
	return [...positions.slice(0, -1), length - 1];
}
export function writeCellEnds(quill: PubQuill, story: number, ends: readonly number[]): PubQuill {
	if (ends.length < 2) return withChunk(quill, 'TCD', story, undefined);
	const chunk = chunkOf(quill, 'TCD', story);
	const { size, flags, rest } = chunk ? readTable(chunk.data) : { size: 0, flags: 0xff00, rest: new Uint8Array() };
	const data = writeTable({ size, flags, rest, positions: [...ends.slice(0, -1), ends.at(-1)! + 1] });
	return withChunk(quill, 'TCD', story, data);
}
