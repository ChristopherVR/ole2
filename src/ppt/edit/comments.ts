/**
 * Review comments of PowerPoint 2002 and 2003 ([MS-PPT] 2.4.19 and 2.5.25).
 * They are kept in the version 10 extension of a slide; the document counts
 * the comments of each author there as well.
 *
 * @module ppt/edit/comments
 */

import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { documentList, PPT10, readTag, writeTag } from './prog-tags.js';
import { atom, childOf, container, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { refuse } from './text-body.js';

const RT_COMMENT = 0x2ee0;
const RT_COMMENT_ATOM = 0x2ee1;
const RT_AUTHOR = 0x2ee4;
const RT_AUTHOR_ATOM = 0x2ee5;
/** Records that stand before the comments, or the authors, in their tags. */
const RT_TEXT_STYLE = 0x0fb2;
const BEFORE_AUTHORS: ReadonlySet<number> = new Set([0x07d6, RT_TEXT_STYLE, 0x0fb4, 0x040d, RT_AUTHOR]);

export interface PptComment {
	readonly author: string;
	readonly initials: string;
	readonly text: string;
	/** Number that is shown with the initials. */
	readonly number: number;
	/** Local time in ISO notation without a zone, such as 2003-05-20T14:30:00; undefined when not valid. */
	readonly date?: string;
	/** Slide position in master units. */
	readonly x: number;
	readonly y: number;
}
export interface PptCommentOptions {
	readonly author: string;
	/** First letters of the author's names by default. */
	readonly initials?: string;
	readonly text: string;
	/** Local time; the current time by default. */
	readonly date?: Date;
	readonly x?: number;
	readonly y?: number;
}
const stringOf = (owner: PptNode, instance: number): string => {
	const data = owner.children!.find((node) => node.type === RT.CString && node.instance === instance)?.data ?? new Uint8Array();
	const view = viewOf(data);
	return Array.from({ length: data.length >> 1 }, (_, i) => String.fromCharCode(view.getUint16(i * 2, true))).join('');
};
const pad = (value: number, length = 2): string => String(value).padStart(length, '0');
function readComment(node: PptNode): PptComment | undefined {
	const data = node.children && childOf(node, RT_COMMENT_ATOM)?.data;
	if (data?.length !== 28) return undefined;
	const view = viewOf(data);
	const [year, month, , day, hour, minute, second] = [4, 6, 8, 10, 12, 14, 16].map((at) => view.getUint16(at, true)) as [number, number, number, number, number, number, number];
	const valid = year >= 1601 && month >= 1 && month <= 12 && day >= 1 && day <= 31 && hour < 24 && minute < 60 && second < 60;
	return Object.freeze({
		author: stringOf(node, 0),
		initials: stringOf(node, 2),
		text: stringOf(node, 1).replace(/\r\n?|\n/g, '\r'),
		number: view.getInt32(0, true),
		...(valid ? { date: `${pad(year, 4)}-${pad(month)}-${pad(day)}T${pad(hour)}:${pad(minute)}:${pad(second)}` } : {}),
		x: view.getInt32(20, true),
		y: view.getInt32(24, true),
	});
}
const commentsOf = (records: readonly PptNode[]): PptNode[] => records.filter((node) => node.type === RT_COMMENT && readComment(node));
export const readComments = (slide: PptNode): PptComment[] => commentsOf(readTag(slide, PPT10) ?? []).map((node) => readComment(node)!);

const string = (value: unknown, what: string, instance: number, most: number): PptNode => {
	if (typeof value !== 'string' || value.length > most || /[\0-\x08\x0b\x0c\x0e-\x1f]/.test(value)) refuse(`${what} must be text of at most ${most} characters`);
	return atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance);
};
const commentText = (text: string): PptNode => string(typeof text === 'string' ? text.replace(/\r\n?|\n/g, '\r\n') : text, 'Comment text', 1, 32000);
const coordinate = (value: number): number => (Number.isSafeInteger(value) && Math.abs(value) <= 0x7fffffff ? value : refuse('Comments must be placed at integer master units'));

/** Number for the next comment of an author, who is added to the document when new. */
function nextNumber(session: EditSession, author: string): number {
	const document = session.editDocument();
	const list = documentList(document);
	const records = readTag(list, PPT10) ?? [];
	const authors = records.filter((node) => node.type === RT_AUTHOR && node.children);
	const known = authors.find((node) => stringOf(node, 0) === author);
	const counter = known && childOf(known, RT_AUTHOR_ATOM);
	let number = 1;
	if (counter?.data?.length === 8) {
		number = viewOf(counter.data).getInt32(4, true) + 1;
		if (number < 1 || number > 0x7ffffffe) refuse('Author has no free comment numbers');
		patched(counter, (view) => view.setInt32(4, number, true));
	} else {
		const entry = known ?? container(RT_AUTHOR, [atom(RT.CString, new ByteWriter().utf16(author).toBytes())]);
		entry.children = [...entry.children!.filter((node) => node !== counter), atom(RT_AUTHOR_ATOM, new ByteWriter().u32(authors.length).u32(number).toBytes())];
		if (!known) {
			let at = 0;
			while (at < records.length && BEFORE_AUTHORS.has(records[at]!.type)) at++;
			records.splice(at, 0, entry);
		}
	}
	writeTag(list, PPT10, records);
	return number;
}
export function addComment(session: EditSession, slide: PptNode, options: PptCommentOptions): void {
	const { author, text, date = new Date(), x = 0, y = 0 } = options;
	if (typeof author !== 'string' || !author || author.length > 52) refuse('Comment author must be a name of 1 to 52 characters');
	const initials = options.initials ?? (author.match(/(?<![\p{L}\p{N}])[\p{L}\p{N}]/gu) ?? []).slice(0, 9).join('');
	const parts = [string(author, 'Comment author', 0, 52), commentText(text), string(initials, 'Comment initials', 2, 52)];
	if (!(date instanceof Date) || !(date.getFullYear() >= 1601 && date.getFullYear() <= 30827)) refuse('Comment date is not valid');
	const w = new ByteWriter().u32(0);
	for (const value of [date.getFullYear(), date.getMonth() + 1, date.getDay(), date.getDate(), date.getHours(), date.getMinutes(), date.getSeconds(), date.getMilliseconds()]) w.u16(value);
	const data = w.i32(coordinate(x)).i32(coordinate(y)).toBytes();
	viewOf(data).setInt32(0, nextNumber(session, author), true);
	const records = readTag(slide, PPT10) ?? [];
	let at = 0;
	while (at < records.length && (records[at]!.type === RT_TEXT_STYLE || records[at]!.type === RT_COMMENT)) at++;
	records.splice(at, 0, container(RT_COMMENT, [...parts, atom(RT_COMMENT_ATOM, data)]));
	writeTag(slide, PPT10, records);
}
/** Change the text or place of a comment, or remove it with `null`. */
export function editComment(slide: PptNode, index: number, change: { readonly text?: string; readonly x?: number; readonly y?: number } | null): void {
	const records = readTag(slide, PPT10) ?? [];
	const comment = Number.isInteger(index) ? commentsOf(records)[index] : undefined;
	if (!comment) refuse('Slide has no such comment');
	if (!change) {
		writeTag(slide, PPT10, records.filter((node) => node !== comment));
		return;
	}
	const { text, x, y } = change;
	if (text !== undefined) {
		const next = commentText(text);
		const old = comment.children!.findIndex((node) => node.type === RT.CString && node.instance === 1);
		if (old >= 0) comment.children![old] = next;
		else comment.children!.splice(1, 0, next);
	}
	patched(childOf(comment, RT_COMMENT_ATOM)!, (view) => {
		if (x !== undefined) view.setInt32(20, coordinate(x), true);
		if (y !== undefined) view.setInt32(24, coordinate(y), true);
	});
	writeTag(slide, PPT10, records);
}
