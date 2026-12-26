/**
 * One text body: a TextHeaderAtom and the records that describe its text, in
 * a client text box or in the outline ([MS-PPT] 2.9.76, 2.4.14.3).
 *
 * The body is decoded once, edited in character positions, and written back
 * with every dependent count and range moved: paragraph, character, language
 * and master-level runs, field markers, bookmarks and hyperlink ranges.
 *
 * @module ppt/edit/text-body
 */

import { PptParseError } from '../record-stream.js';
import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { atom, cloneNode, viewOf, type PptNode } from './record-node.js';
import {
	attachProp9,
	cfKey,
	detachProp9,
	levelKey,
	mergeRuns,
	pfKey,
	readLevelRuns,
	readSiRuns,
	readStyleRuns,
	runAt,
	siKey,
	spliceRuns,
	splitRuns,
	writeLevelRuns,
	writeSiRuns,
	writeStyleRuns,
	type CfProps,
	type CfRun,
	type LevelRun,
	type PfRun,
	type SiRun,
} from './text-props.js';

export const RT_TEXT_RULER = 0x0fa6;
const RT_TEXT_BOOKMARK = 0x0fa7;
/** Markers of generated text; each starts with the position of its placeholder character. */
const FIELD_TYPES = {
	slideNumber: 0x0fd8,
	date: 0x0ff7,
	/** The date chosen for the slide's date placeholder. */
	placeholderDate: 0x0ff8,
	header: 0x0ff9,
	footer: 0x0ffa,
	/** A date with its own format string. */
	formattedDate: 0x1015,
} as const;
const FIELD_ATOMS = new Set<number>(Object.values(FIELD_TYPES));
const DATE_FORMATS = 14;
export type PptFieldKind = keyof typeof FIELD_TYPES;
export interface PptField {
	readonly kind: PptFieldKind;
	/** PowerPoint's date format list, 0 to 13; only for kind 'date'. */
	readonly format?: number;
	/** Picture string such as 'yyyy-MM-dd'; only for kind 'formattedDate'. */
	readonly pattern?: string;
}
export interface PptTextField extends PptField {
	/** Position of the placeholder character in the text. */
	readonly position: number;
}
function readField(node: PptNode): PptTextField | undefined {
	const kind = (Object.keys(FIELD_TYPES) as PptFieldKind[]).find((key) => FIELD_TYPES[key] === node.type);
	const data = node.data;
	if (!kind || !data || data.length < 4) return undefined;
	const view = viewOf(data);
	let pattern = '';
	for (let at = 4; kind === 'formattedDate' && at + 1 < data.length && view.getUint16(at, true); at += 2)
		pattern += String.fromCharCode(view.getUint16(at, true));
	return Object.freeze({
		position: view.getInt32(0, true),
		kind,
		...(kind === 'date' && data.length > 4 ? { format: data[4]! } : {}),
		...(kind === 'formattedDate' ? { pattern } : {}),
	});
}
function fieldAtom(position: number, field: PptField): PptNode {
	if (typeof field !== 'object' || field === null || !Object.hasOwn(FIELD_TYPES, field.kind)) refuse('Unknown field kind');
	const { kind, format = 0, pattern } = field;
	const w = new ByteWriter().i32(position);
	if (kind === 'date') {
		if (!Number.isInteger(format) || format < 0 || format >= DATE_FORMATS) refuse('Date format must be 0 to 13');
		w.u8(format).u8(0).u16(0);
	} else if (field.format !== undefined) refuse('Only a date field has a format');
	if (kind === 'formattedDate') {
		if (typeof pattern !== 'string' || !pattern || pattern.length > 63 || pattern.includes('\0'))
			refuse('A formatted date needs a pattern of 1 to 63 characters');
		w.utf16(pattern).bytes(new Uint8Array(128 - pattern.length * 2));
	} else if (pattern !== undefined) refuse('Only a formatted date has a pattern');
	return atom(FIELD_TYPES[kind], w.toBytes());
}

/** A click (0) or mouse-over (1) action on a range of the text. */
export interface TextInteraction {
	info: PptNode;
	begin: number;
	end: number;
	instance: number;
}
const MAX_TEXT = 8 * 1024 * 1024;

export class PptEditRefusal extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'PptEditRefusal';
	}
}
export function refuse(reason: string): never {
	throw new PptEditRefusal(reason);
}

/** Where the StyleTextProp9Atom of a text lives: its shape or the document. */
export interface Prop9Store {
	read(): Uint8Array | undefined;
	write(data: Uint8Array): void;
}

export interface TextReplaceOptions {
	/** Allow the edit to remove fields, hyperlinks or bookmarks inside the replaced range. */
	removeAnchors?: boolean;
}

/** Refuse text the binary format or a paragraph model cannot represent. */
export function checkText(text: string): void {
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code < 32 && code !== 13 && code !== 11 && code !== 9)
			refuse('Text may contain only tab, vertical tab (line break) and carriage return controls');
		if (code >= 0xd800 && code <= 0xdbff) {
			const next = text.charCodeAt(++i);
			if (!(next >= 0xdc00 && next <= 0xdfff)) refuse('Unpaired UTF-16 surrogate');
		} else if (code >= 0xdc00 && code <= 0xdfff) refuse('Unpaired UTF-16 surrogate');
	}
}

interface Range {
	begin: number;
	end: number;
}
/**
 * Position of an anchor after [start, end) became `inserted` characters. As in PowerPoint,
 * new text belongs to a link only when it lies inside it or replaces its beginning. A link
 * whose own text is replaced keeps the new text, which PowerPoint would leave without one.
 */
function mapRange(range: Range, start: number, end: number, inserted: number): Range {
	const delta = inserted - (end - start);
	if (range.begin === start && range.end === end && end > start)
		return { begin: start, end: start + inserted };
	const begin =
		range.begin < start || (range.begin === start && end > start && range.end > end)
			? range.begin
			: range.begin >= end
				? range.begin + delta
				: start + inserted;
	const last = range.end <= start ? range.end : range.end > end || (range.end === end && start === end) ? range.end + delta : start;
	return { begin, end: Math.max(begin, last) };
}

const MAX_COMPARED = 4_000_000;
/** The parts of a text that differ from another one, word by word, as replacements in the old text. */
function sharedWords(old: string, next: string): Array<{ start: number; end: number; text: string }> {
	const words = (text: string): string[] => text.match(/[\p{L}\p{N}]+|[^\p{L}\p{N}]/gu) ?? [];
	const [a, b] = [words(old), words(next)];
	if (a.length * b.length > MAX_COMPARED) return [{ start: 0, end: old.length, text: next }];
	// Length of the longest common part of what follows each pair of positions.
	const width = b.length + 1;
	const common = new Uint16Array((a.length + 1) * width);
	for (let i = a.length - 1; i >= 0; i--)
		for (let j = b.length - 1; j >= 0; j--) common[i * width + j] = a[i] === b[j] ? common[(i + 1) * width + j + 1]! + 1 : Math.max(common[(i + 1) * width + j]!, common[i * width + j + 1]!);
	const parts: Array<{ start: number; end: number; text: string }> = [];
	let [i, j, at] = [0, 0, 0];
	while (i < a.length || j < b.length) {
		if (i < a.length && j < b.length && a[i] === b[j]) {
			at += a[i++]!.length;
			j++;
			continue;
		}
		const part = { start: at, end: at, text: '' };
		while ((i < a.length || j < b.length) && !(i < a.length && j < b.length && a[i] === b[j])) {
			if (j >= b.length || (i < a.length && common[(i + 1) * width + j]! >= common[i * width + j + 1]!)) part.end = at += a[i++]!.length;
			else part.text += b[j++];
		}
		parts.push(part);
	}
	return parts;
}

/** Index one past the last record of the text body that starts at `header`. */
export function textGroupEnd(records: readonly PptNode[], header: number): number {
	let end = header + 1;
	while (
		end < records.length &&
		records[end]!.type !== RT.TextHeaderAtom &&
		records[end]!.type !== RT.SlidePersistAtom
	)
		end++;
	return end;
}

/** A replaced range, for records elsewhere that point into the text. */
export interface TextMove {
	start: number;
	end: number;
	length: number;
}

export class TextBody {
	readonly textType: number;
	text = '';
	pf: PfRun[];
	cf: CfRun[];
	/** False while the file has no StyleTextPropAtom and nothing was set. */
	styled: boolean;
	si: SiRun[] | undefined;
	levels: LevelRun[] | undefined;
	readonly #owner: PptNode;
	readonly #header: PptNode;
	readonly #prop9: Prop9Store | undefined;
	/** True once run groups are decoded and have to be numbered on commit. */
	#extended = false;

	constructor(owner: PptNode, header: PptNode, prop9?: Prop9Store) {
		this.#owner = owner;
		this.#header = header;
		this.#prop9 = prop9;
		if (!header.data || header.data.length !== 4 || header.version !== 0)
			throw new PptParseError('Invalid TextHeaderAtom');
		this.textType = viewOf(header.data).getUint32(0, true);
		const group = this.#group();
		const single = (type: number): PptNode | undefined => {
			const found = group.filter((node) => node.type === type);
			if (found.length > 1) refuse('Text body has duplicate records');
			return found[0];
		};
		const chars = group.filter(
			(node) => node.type === RT.TextCharsAtom || node.type === RT.TextBytesAtom,
		);
		if (chars.length > 1) refuse('Text atom has no unique valid TextHeader owner');
		if (chars[0]) this.text = decodeText(chars[0]);
		const total = this.text.length + 1;
		const style = single(RT.StyleTextPropAtom);
		this.styled = style !== undefined;
		const runs = style && readStyleRuns(style.data!, total);
		this.pf = runs?.pf ?? [{ count: total, level: 0, pf: { mask: 0 } }];
		this.cf = runs?.cf ?? [{ count: total, cf: { mask: 0 } }];
		const extra = prop9?.read();
		if (extra) this.#extended = attachProp9(extra, this.cf);
		const si = single(RT.TextSpecInfoAtom);
		if (si) this.si = readSiRuns(si.data!, total);
		const levels = single(RT.MasterTextPropAtom);
		if (levels) this.levels = readLevelRuns(levels.data!, total);
	}

	#group(): PptNode[] {
		const records = this.#owner.children!;
		const at = records.indexOf(this.#header);
		if (at < 0) throw new PptParseError('Text header left its owner');
		return records.slice(at, textGroupEnd(records, at));
	}
	/** Whether `node` is the header this body was opened with. */
	owns(node: PptNode): boolean {
		return node === this.#header;
	}
	get ruler(): PptNode | undefined {
		return this.#group().find((node) => node.type === RT_TEXT_RULER);
	}

	/** Stream offset of the style atom as read; undefined without one. */
	get styleOffset(): number | undefined {
		return this.#group().find((node) => node.type === RT.StyleTextPropAtom)?.offset;
	}

	/** Start of every paragraph, followed by the text length plus one. */
	paragraphStarts(): number[] {
		const starts = [0];
		for (let i = this.text.indexOf('\r'); i >= 0; i = this.text.indexOf('\r', i + 1))
			starts.push(i + 1);
		starts.push(this.text.length + 1);
		return starts;
	}
	levelAt(position: number): number {
		return this.styled || !this.levels
			? runAt(this.pf, position).level
			: runAt(this.levels, position).level;
	}

	/** Give every paragraph the properties of its first character. */
	#alignParagraphs(): void {
		const starts = this.paragraphStarts();
		const runs: PfRun[] = [];
		let index = 0;
		let runEnd = this.pf[0]!.count;
		for (let i = 0; i + 1 < starts.length; i++) {
			while (starts[i]! >= runEnd) runEnd += this.pf[++index]!.count;
			runs.push({ ...this.pf[index]!, count: starts[i + 1]! - starts[i]! });
		}
		this.pf = mergeRuns(runs, pfKey);
	}

	/** Replace the whole text, touching only the part that differs. */
	setText(text: string, options: TextReplaceOptions = {}): void {
		const old = this.text;
		const limit = Math.min(old.length, text.length);
		let head = 0;
		while (head < limit && old[head] === text[head]) head++;
		let tail = 0;
		while (tail < limit - head && old[old.length - 1 - tail] === text[text.length - 1 - tail]) tail++;
		const isLow = (code: number): boolean => code >= 0xdc00 && code <= 0xdfff;
		if (head && (isLow(old.charCodeAt(head)) || isLow(text.charCodeAt(head)))) head--;
		if (tail && isLow(old.charCodeAt(old.length - tail))) tail--;
		this.replace(head, old.length - tail, text.slice(head, text.length - tail), options);
	}

	/**
	 * Replace [start, end). Inserted text takes the formatting it replaces. Fields, links and
	 * bookmarks stay with the words that the old and the new text share.
	 */
	replace(start: number, end: number, inserted: string, options: TextReplaceOptions = {}): void {
		if (!options.removeAnchors && inserted && this.#holdsAnchor(start, end)) {
			const parts = sharedWords(this.text.slice(start, end), inserted);
			for (const part of parts.reverse()) this.#splice(start + part.start, start + part.end, part.text, options);
		} else this.#splice(start, end, inserted, options);
	}
	#holdsAnchor(start: number, end: number): boolean {
		return this.#group().some(({ type, data }) => {
			const field = FIELD_ATOMS.has(type);
			if ((!field && type !== RT.TextInteractiveInfoAtom && type !== RT_TEXT_BOOKMARK) || !data || data.length < (field ? 4 : 8)) return false;
			const at = viewOf(data).getInt32(0, true);
			const last = field ? at + 1 : viewOf(data).getInt32(4, true);
			// The replacement of exactly one link keeps it.
			return at >= start && last <= end && (field || at > start || last < end);
		});
	}
	#splice(start: number, end: number, inserted: string, options: TextReplaceOptions): void {
		if (
			!Number.isSafeInteger(start) ||
			!Number.isSafeInteger(end) ||
			start < 0 ||
			end < start ||
			end > this.text.length
		)
			refuse('Text range is outside the text');
		const next = this.text.slice(0, start) + inserted + this.text.slice(end);
		checkText(next);
		if (next.length > MAX_TEXT) refuse('Text exceeds the supported length');
		this.#moveAnchors(start, end, inserted.length, options.removeAnchors === true);
		if (end > start || inserted) this.moves.push({ start, end, length: inserted.length });
		const removed = end - start;
		const charSource =
			!removed && start > 0 && this.text[start - 1] !== '\r' ? start - 1 : start;
		spliceRuns(this.cf, start, removed, inserted.length, runAt(this.cf, charSource));
		spliceRuns(this.pf, start, removed, inserted.length, runAt(this.pf, start));
		if (this.si) {
			spliceRuns(this.si, start, removed, inserted.length, runAt(this.si, charSource));
			this.si = mergeRuns(this.si, siKey);
		}
		if (this.levels) {
			spliceRuns(this.levels, start, removed, inserted.length, runAt(this.levels, start));
			this.levels = mergeRuns(this.levels, levelKey);
		}
		const paragraphsChanged = inserted.includes('\r') || this.text.slice(start, end).includes('\r');
		this.text = next;
		this.cf = mergeRuns(this.cf, cfKey);
		if (paragraphsChanged) this.#alignParagraphs();
		else this.pf = mergeRuns(this.pf, pfKey);
		const records = this.#owner.children!;
		const existing = this.#group().find(
			(node) => node.type === RT.TextCharsAtom || node.type === RT.TextBytesAtom,
		);
		const wide = existing?.type === RT.TextCharsAtom || /[^\u0000-\u00ff]/u.test(next);
		const encoded = atom(wide ? RT.TextCharsAtom : RT.TextBytesAtom, encodeText(next, wide));
		if (existing) records[records.indexOf(existing)] = encoded;
		else records.splice(records.indexOf(this.#header) + 1, 0, encoded);
	}

	/** Fields in text order. */
	fields(): PptTextField[] {
		return this.#group()
			.flatMap((node) => readField(node) ?? [])
			.sort((a, b) => a.position - b.position);
	}
	#fieldAt(position: number): PptNode | undefined {
		return this.#group().find((node) => FIELD_ATOMS.has(node.type) && readField(node)?.position === position);
	}
	/** Put a field in front of the character at `position`. */
	insertField(position: number, field: PptField): void {
		const node = fieldAtom(position, field);
		this.replace(position, position, '*');
		this.#insertAfter([RT.TextCharsAtom, RT.TextBytesAtom, RT.StyleTextPropAtom, RT.MasterTextPropAtom, ...FIELD_ATOMS], node);
	}
	replaceField(position: number, field: PptField): void {
		const old = this.#fieldAt(position) ?? refuse('Text has no field at that position');
		const records = this.#owner.children!;
		records[records.indexOf(old)] = fieldAtom(position, field);
	}
	removeField(position: number): void {
		if (!this.#fieldAt(position)) refuse('Text has no field at that position');
		this.replace(position, position + 1, '', { removeAnchors: true });
	}
	#insertAfter(types: readonly number[], ...nodes: PptNode[]): void {
		const records = this.#owner.children!;
		const last = [...this.#group()].reverse().find((node) => types.includes(node.type)) ?? this.#header;
		records.splice(records.indexOf(last) + 1, 0, ...nodes);
	}

	/** Actions on ranges of the text, in file order. */
	interactions(): TextInteraction[] {
		const group = this.#group();
		return group.flatMap((node, index) => {
			const info = group[index - 1];
			if (node.type !== RT.TextInteractiveInfoAtom || (node.data?.length ?? 0) < 8 || info?.type !== RT.InteractiveInfo) return [];
			const view = viewOf(node.data!);
			return [{ info, begin: view.getInt32(0, true), end: view.getInt32(4, true), instance: node.instance }];
		});
	}
	setInteractions(items: readonly TextInteraction[]): void {
		const old = new Set<PptNode>();
		const group = this.#group();
		group.forEach((node, index) => {
			if (node.type !== RT.TextInteractiveInfoAtom || group[index - 1]?.type !== RT.InteractiveInfo) return;
			old.add(node).add(group[index - 1]!);
		});
		this.#owner.children = this.#owner.children!.filter((node) => !old.has(node));
		const used = new Set<PptNode>();
		const nodes = items.flatMap(({ info, begin, end, instance }) => {
			// One link that was cut in two needs its records twice.
			const own = used.has(info) ? cloneNode(info) : info;
			used.add(info);
			return [own, atom(RT.TextInteractiveInfoAtom, new ByteWriter().i32(begin).i32(end).toBytes(), instance)];
		});
		this.#insertAfter(
			[RT.TextCharsAtom, RT.TextBytesAtom, RT.StyleTextPropAtom, RT.MasterTextPropAtom, RT.TextSpecInfoAtom, RT_TEXT_BOOKMARK, ...FIELD_ATOMS],
			...nodes,
		);
	}
	/** Action records that an edit removed from the text. */
	readonly dropped: PptNode[] = [];
	/** Replacements made so far, in order. */
	readonly moves: TextMove[] = [];

	#moveAnchors(start: number, end: number, inserted: number, remove: boolean): void {
		const group = this.#group();
		const dropped = new Set<PptNode>();
		const lost = (what: string): void => {
			if (!remove)
				refuse(
					`Replacement would remove a ${what}; pass removeAnchors to replaceText to allow that`,
				);
		};
		const moved: Array<[PptNode, Uint8Array]> = [];
		group.forEach((node, index) => {
			if (FIELD_ATOMS.has(node.type)) {
				if ((node.data?.length ?? 0) < 4) refuse('Text has an invalid field marker');
				const position = viewOf(node.data!).getInt32(0, true);
				if (position < 0 || position >= this.text.length) refuse('Text has an invalid field position');
				if (position >= start && position < end) {
					lost('field');
					dropped.add(node);
				} else if (position >= end) {
					const data = new Uint8Array(node.data!);
					viewOf(data).setInt32(0, position + inserted - (end - start), true);
					moved.push([node, data]);
				}
			} else if (node.type === RT.TextInteractiveInfoAtom || node.type === RT_TEXT_BOOKMARK) {
				if ((node.data?.length ?? 0) < 8) refuse('Text has an invalid anchor range');
				const view = viewOf(node.data!);
				const range = { begin: view.getInt32(0, true), end: view.getInt32(4, true) };
				if (range.begin < 0 || range.end < range.begin || range.end > this.text.length + 1)
					refuse('Text has an invalid anchor range');
				const next = mapRange(range, start, end, inserted);
				if (next.end <= next.begin && range.end > range.begin) {
					lost(node.type === RT_TEXT_BOOKMARK ? 'bookmark' : 'hyperlink');
					dropped.add(node);
					const before = group[index - 1];
					if (node.type !== RT_TEXT_BOOKMARK && before?.type === RT.InteractiveInfo) {
						dropped.add(before);
						this.dropped.push(before);
					}
				} else {
					const data = new Uint8Array(node.data!);
					viewOf(data).setInt32(0, next.begin, true);
					viewOf(data).setInt32(4, next.end, true);
					moved.push([node, data]);
				}
			}
		});
		for (const [node, data] of moved) node.data = data;
		if (dropped.size)
			this.#owner.children = this.#owner.children!.filter((node) => !dropped.has(node));
	}

	/** Extended properties at a character position, when the text has any. */
	extAt(position: number): Uint8Array | undefined {
		return runAt(this.cf, position).ext;
	}

	/** Change the character properties of [start, end). */
	formatCharacters(
		start: number,
		end: number,
		change: (cf: CfProps) => CfProps,
		keepRuns = false,
	): void {
		if (start < 0 || end > this.text.length + 1 || end < start) refuse('Text range is outside the text');
		if (start === end) return;
		const from = splitRuns(this.cf, start);
		const to = splitRuns(this.cf, end);
		for (let i = from; i < to; i++) this.cf[i] = { ...this.cf[i]!, cf: change({ ...this.cf[i]!.cf }) };
		if (!keepRuns) this.cf = mergeRuns(this.cf, cfKey);
		this.styled = true;
	}
	/** Change every paragraph that intersects [start, end]. */
	formatParagraphs(
		start: number,
		end: number,
		change: (run: PfRun, paragraph: number) => Omit<PfRun, 'count'>,
	): void {
		if (start < 0 || end > this.text.length + 1 || end < start) refuse('Text range is outside the text');
		if (!this.styled && this.levels)
			this.pf = this.levels.map((run) => ({ count: run.count, level: run.level, pf: { mask: 0 } }));
		this.#alignParagraphs();
		const starts = this.paragraphStarts();
		const runs: PfRun[] = [];
		for (let i = 0; i + 1 < starts.length; i++) {
			const count = starts[i + 1]! - starts[i]!;
			const run = runAt(this.pf, starts[i]!);
			const hit = starts[i]! <= end && starts[i + 1]! > start && (starts[i]! < end || start === end);
			runs.push({ ...(hit ? change({ ...run, pf: { ...run.pf } }, i) : run), count });
		}
		this.pf = mergeRuns(runs, pfKey);
		this.styled = true;
	}

	/** Change the extended properties of the runs that cover [start, end). */
	extendCharacters(start: number, end: number, change: (ext: Uint8Array | undefined) => Uint8Array): void {
		if (!this.#prop9) refuse('This text cannot carry extended paragraph properties');
		if (this.#prop9.read() && !this.#extended) refuse('Extended text properties cannot be decoded');
		const from = splitRuns(this.cf, start);
		const to = splitRuns(this.cf, end);
		for (let i = from; i < to; i++) this.cf[i] = { ...this.cf[i]!, ext: change(this.cf[i]!.ext) };
		this.cf = mergeRuns(this.cf, cfKey);
		this.#extended = true;
		this.styled = true;
	}

	/** Write runs back into the owning container. */
	commit(): void {
		if (this.#extended) {
			this.#prop9!.write(detachProp9(this.cf));
			this.styled = true;
		}
		const records = this.#owner.children!;
		const put = (type: number, data: Uint8Array, after: readonly number[]): void => {
			const group = this.#group();
			const existing = group.find((node) => node.type === type);
			if (existing) {
				existing.data = data;
				return;
			}
			const anchor = [...group].reverse().find((node) => after.includes(node.type)) ?? this.#header;
			records.splice(records.indexOf(anchor) + 1, 0, atom(type, data));
		};
		if (this.styled) {
			// A style atom replaces the master level atom, which only holds levels.
			const levels = this.#group().find((node) => node.type === RT.MasterTextPropAtom);
			if (!levels || this.pf.some((r) => r.pf.mask) || this.cf.some((r) => r.cf.mask)) {
				if (levels) records.splice(records.indexOf(levels), 1);
				put(RT.StyleTextPropAtom, writeStyleRuns(this.pf, this.cf), [
					RT.TextCharsAtom,
					RT.TextBytesAtom,
				]);
			} else {
				this.levels = this.pf.map((run) => ({ count: run.count, level: run.level }));
				levels.data = writeLevelRuns(this.levels);
			}
		} else if (this.levels) {
			const levels = this.#group().find((node) => node.type === RT.MasterTextPropAtom);
			if (levels) levels.data = writeLevelRuns(this.levels);
		}
		if (this.si) put(RT.TextSpecInfoAtom, writeSiRuns(this.si), []);
	}
}

export function decodeText(node: PptNode): string {
	const data = node.data!;
	const wide = node.type === RT.TextCharsAtom;
	if (wide && data.length % 2) throw new PptParseError('Invalid text atom');
	const parts: string[] = [];
	const codes = wide
		? Array.from({ length: data.length / 2 }, (_, i) => data[i * 2]! | (data[i * 2 + 1]! << 8))
		: data;
	for (let i = 0; i < codes.length; i += 4096)
		parts.push(String.fromCharCode(...codes.slice(i, i + 4096)));
	return parts.join('');
}
export function encodeText(text: string, wide: boolean): Uint8Array {
	const w = new ByteWriter();
	return (wide ? w.utf16(text) : w.ansi(text)).toBytes();
}
