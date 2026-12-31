/** Text handles: a story, or the part of one that a table cell shows. */

import { addStoryLink, checkRange, formatStoryCharacters, formatStoryParagraphs, LINK_KIND, PAGE_POSITION, removeStoryLink, replaceStoryText, type PubLinkTarget, type PubPagePosition, type TextRange } from './edit-text.js';
import { datePattern, insertStoryField, PAGE_MARK, readGuide, relook, removeStoryField, type PubNewField, type PubPageNumberOf, type PubPhoneticGuide } from './edit-fields.js';
import { signedOf, type PubField } from './fields.js';
import { insertMergeField, mergeColumns, tokenColumn } from './merge-source.js';
import type { QuillRun } from './quill.js';
import type { PubSession } from './session.js';
import { unshrink } from './shown-size.js';
import {
	characterFormat,
	CP,
	effectiveCharacters,
	effectiveParagraph,
	paragraphFormat,
	type PubCharacterChange,
	type PubCharacterFormat,
	type PubParagraphChange,
	type PubParagraphFormat,
} from './text-format.js';
import { fieldInserts, shapeInserts } from './text-inserts.js';
import type { TextSource } from './text-measure.js';
import { moveIntoText } from './inline-shapes.js';
import { isLink, readTokens, tokenKind, tokenText, TOKEN_KIND, type PubFieldKind } from './tokens.js';

/** Access to the document that owns a handle. */
export interface PubHost {
	view(): PubSession;
	edit<T>(change: (session: PubSession) => T): T;
}

/** Characters with the same formatting. Positions count from the start of the text. */
export interface PubTextRun extends TextRange {
	readonly text: string;
	/** Formatting stored with the text. */
	readonly direct: PubCharacterFormat;
	/** Formatting together with the text style of the paragraph. */
	readonly effective: PubCharacterFormat;
}
export interface PubParagraph extends TextRange {
	/** Without the paragraph mark. */
	readonly text: string;
	readonly direct: PubParagraphFormat;
	readonly effective: PubParagraphFormat;
}
export interface PubLink extends TextRange {
	readonly text: string;
	readonly url?: string;
	/** Page the link leads to; see `PubPage.id`. */
	readonly pageId?: number;
	/** The link leads to a page by its place. */
	readonly page?: PubPagePosition;
}
export interface PubTextField extends TextRange {
	readonly kind: PubFieldKind;
	/** Pattern of a date, such as `yyyy-MM-dd`. */
	readonly format?: string;
	/** The page a page number stands for. */
	readonly page?: PubPageNumberOf;
	/** Column of the merge list that the field shows, or item of the business information: `orgname`, `tagline`, `address` or `contact`. */
	readonly name?: string;
	/** Small text above another, or beside vertical text. */
	readonly guide?: PubPhoneticGuide;
}

/** Marks of shapes and of fields with text of their own. */
const INSERTS = /[\ufffc\ufeff]/;
const lookAt = (runs: readonly QuillRun[], position: number): readonly PubField[] =>
	runs.find((run) => run.end > position)?.fields ?? [];

export class PubText {
	readonly #host: PubHost;
	readonly #story: number;
	readonly #part: (session: PubSession, story: number) => TextRange;
	/** @internal */
	constructor(host: PubHost, story: number, part?: (session: PubSession, story: number) => TextRange) {
		this.#host = host;
		this.#story = story;
		this.#part =
			part ??
			((session, index) => {
				const { start, end } = session.quill.stories[index]!;
				return { start: 0, end: end - start - 1 };
			});
		Object.freeze(this);
	}
	/** Number that the shapes of this text refer to. */
	get storyId(): number {
		return this.#story;
	}
	#locate(session: PubSession): { index: number; base: number; part: TextRange } {
		const index = session.storyIndex(this.#story);
		return { index, base: session.quill.stories[index]!.start, part: this.#part(session, index) };
	}
	#read<T>(read: (session: PubSession, at: { index: number; base: number; part: TextRange }) => T): T {
		const session = this.#host.view();
		return read(session, this.#locate(session));
	}
	#change(range: TextRange | undefined, change: (session: PubSession, index: number, range: TextRange) => void): void {
		this.#host.edit((session) => {
			const { index, part } = this.#locate(session);
			const inner = checkRange(range ?? { start: 0, end: part.end - part.start }, part.end - part.start);
			change(session, index, { start: part.start + inner.start, end: part.start + inner.end });
		});
	}

	/** Paragraphs are separated by `\r`; `\n` is accepted when setting. */
	get text(): string {
		return this.#read(({ quill }, { base, part }) => quill.text.slice(base + part.start, base + part.end));
	}
	set text(value: string) {
		this.replaceText({ start: 0, end: this.text.length }, value);
	}
	/**
	 * Replace part of the text; an empty range inserts. New text takes the
	 * formatting of the first character it replaces, or of the one before it.
	 */
	replaceText(range: TextRange, value: string): void {
		this.#change(range, (session, index, inner) => {
			session.quill = replaceStoryText(session.quill, index, inner, value);
		});
	}
	get runs(): readonly PubTextRun[] {
		return this.#read((session, { base, part }) => {
			const { quill, tables } = session;
			const [from, to] = [base + part.start, base + part.end];
			const runs: PubTextRun[] = [];
			const push = (start: number, end: number, fields: readonly PubField[]): void => {
				if (end <= start) return;
				runs.push(
					Object.freeze({
						start: start - from,
						end: end - from,
						text: quill.text.slice(start, end),
						direct: characterFormat(fields, tables),
						effective: characterFormat(effectiveCharacters(fields, lookAt(quill.paragraphs, start), tables), tables),
					}),
				);
			};
			// Styles come from the paragraph, so a run ends where the style changes.
			let start = from;
			let paragraph = quill.paragraphs.findIndex((run) => run.end > from);
			for (const run of quill.characters) {
				if (run.end <= from) continue;
				if (start >= to) break;
				const end = Math.min(run.end, to);
				while (paragraph >= 0 && quill.paragraphs[paragraph]!.end < end) {
					const cut = quill.paragraphs[paragraph]!.end;
					const next = quill.paragraphs[++paragraph]!;
					if (paragraphFormat(next.fields, tables).styleName === paragraphFormat(quill.paragraphs[paragraph - 1]!.fields, tables).styleName) continue;
					push(start, cut, run.fields);
					start = Math.max(start, cut);
				}
				push(start, end, run.fields);
				start = end;
			}
			return Object.freeze(runs);
		});
	}
	/** @internal */
	get source(): TextSource {
		const mark = this.#read(({ quill, tables }, { base, part }) => {
			const at = base + part.end;
			return characterFormat(effectiveCharacters(lookAt(quill.characters, at), lookAt(quill.paragraphs, at), tables), tables);
		});
		const text = this.text;
		if (!INSERTS.test(text)) return { text, paragraphs: this.paragraphs, runs: this.runs, mark };
		const shapes = this.#read((session, { part }) => shapeInserts(session, this.#story, part));
		const inserts = [...shapes, ...fieldInserts(this.fields)].sort((a, b) => a.start - b.start);
		return { text, paragraphs: this.paragraphs, runs: this.runs, mark, inserts };
	}
	get paragraphs(): readonly PubParagraph[] {
		return this.#read(({ quill, tables }, { base, part }) => {
			const [from, to] = [base + part.start, base + part.end];
			const paragraphs: PubParagraph[] = [];
			for (let start = from; start <= to; ) {
				const mark = quill.text.indexOf('\r', start);
				const end = mark < 0 ? to : Math.min(mark, to);
				const fields = lookAt(quill.paragraphs, end);
				paragraphs.push(
					Object.freeze({
						start: start - from,
						end: end - from,
						text: quill.text.slice(start, end),
						direct: paragraphFormat(fields, tables),
						effective: paragraphFormat(effectiveParagraph(fields, tables), tables),
					}),
				);
				start = end + 1;
			}
			return Object.freeze(paragraphs);
		});
	}
	/** Change character formatting; leave the range out for the whole text. */
	format(change: PubCharacterChange, range?: TextRange): void {
		const source = change?.fontSizePoints === undefined ? undefined : this.source;
		this.#change(range, (session, index, inner) => {
			// The paragraph mark follows when the whole text is formatted.
			const whole = range === undefined ? { start: inner.start, end: inner.end + 1 } : inner;
			// Publisher works from the size before it shrank the text, and ignores a new one next to it.
			if (source) unshrink(session, this.#story, source);
			session.quill = formatStoryCharacters(session.quill, index, whole, change, session.scheme);
		});
	}
	/** Change every paragraph that the range touches. */
	formatParagraphs(change: PubParagraphChange, range?: TextRange): void {
		this.#change(range, (session, index, inner) => {
			const whole = range === undefined ? { start: inner.start, end: inner.end + 1 } : inner;
			session.quill = formatStoryParagraphs(session.quill, index, whole, change, session.scheme);
		});
	}
	#tokens<T>(select: (token: NonNullable<ReturnType<typeof readTokens>>['tokens'][number], text: string, start: number, at: number) => T | undefined): readonly T[] {
		return this.#read(({ quill }, { index, base, part }) =>
			Object.freeze(
				(readTokens(quill, index)?.tokens ?? []).flatMap((token) => {
					if (token.start < part.start || token.start + token.length > part.end) return [];
					const text = quill.text.slice(base + token.start, base + token.start + token.length);
					const found = select(token, text, token.start - part.start, base + token.start);
					return found === undefined ? [] : [found];
				}),
			),
		);
	}
	get links(): readonly PubLink[] {
		return this.#tokens((token, text, start) => {
			if (!isLink(token)) return undefined;
			const value = tokenText(token);
			const target =
				tokenKind(token) === LINK_KIND.page && value ? { pageId: value.charCodeAt(0) }
				: tokenKind(token) === LINK_KIND.position && value ? { page: (Object.keys(PAGE_POSITION) as PubPagePosition[]).find((name) => PAGE_POSITION[name] === value.charCodeAt(0)) }
				: { url: value };
			return Object.freeze({ start, end: start + token.length, text, ...target }) as PubLink;
		});
	}
	/** Page numbers, dates and other values that Publisher keeps up to date. */
	get fields(): readonly PubTextField[] {
		const session = this.#host.view();
		const { quill } = session;
		const columns = mergeColumns(session);
		return this.#tokens((token, _text, start, at) => {
			if (isLink(token)) return undefined;
			const kind = (Object.keys(TOKEN_KIND) as (keyof typeof TOKEN_KIND)[]).find((name) => TOKEN_KIND[name] === tokenKind(token)) ?? 'other';
			const guide = kind === 'phonetic' ? readGuide(quill, token, at, session.tables) : undefined;
			const format = kind === 'date' ? datePattern(tokenText(token) ?? '') : undefined;
			const mark = kind === 'pageNumber' ? signedOf(lookAt(quill.characters, at), CP.fieldMark) : undefined;
			const page = (Object.keys(PAGE_MARK) as PubPageNumberOf[]).find((name) => PAGE_MARK[name] === mark);
			const name = kind === 'merge' ? columns[tokenColumn(token)!]?.name : kind === 'businessInformation' ? tokenText(token) : undefined;
			return Object.freeze({ kind, start, end: start + token.length, ...(format ? { format } : {}), ...(page ? { page } : {}), ...(name === undefined ? {} : { name }), ...(guide ? { guide } : {}) }) as PubTextField;
		});
	}
	/** Insert a page number or date that Publisher keeps up to date, a field of the merge list, or text that is set in a special way. */
	insertField(position: number, field: PubNewField): void {
		this.#change({ start: position, end: position }, (session, index, inner) => {
			if (field?.kind === 'merge') return insertMergeField(session, index, inner.start, field.name);
			session.quill = insertStoryField(session.quill, index, inner.start, field, session.scheme);
		});
	}
	/**
	 * Take a shape off its page and let it stand at a position of this text like a character.
	 * The text shows U+FFFC there; without that character the shape is deleted.
	 */
	insertShape(position: number, shape: { readonly id: number }): void {
		this.#change({ start: position, end: position }, (session, _index, inner) => moveIntoText(session, shape.id, this.#story, inner.start));
	}
	/** Remove a field from `fields` with its text, or keep the text it shows as plain text. */
	removeField(field: Pick<PubTextField, 'start'>, options: { readonly keepText?: boolean } = {}): void {
		this.#change({ start: field.start, end: field.start }, (session, index, inner) => {
			session.quill = removeStoryField(session.quill, index, inner.start, options.keepText === true);
		});
	}
	/** Show another field in the place of one from `fields`, with the same look. */
	replaceField(old: Pick<PubTextField, 'start'>, field: PubNewField): void {
		this.#change({ start: old.start, end: old.start }, (session, index, inner) => {
			const look = session.quill.characters.find((run) => run.end > session.quill.stories[index]!.start + inner.start)!.fields;
			session.quill = removeStoryField(session.quill, index, inner.start, false);
			if (field?.kind === 'merge') insertMergeField(session, index, inner.start, field.name);
			else session.quill = insertStoryField(session.quill, index, inner.start, field, session.scheme);
			// Marks inside a field keep what they are.
			if (field?.kind !== 'phonetic' && field?.kind !== 'horizontalInVertical') session.quill = relook(session.quill, index, inner.start, look);
		});
	}
	addLink(range: TextRange, target: PubLinkTarget): void {
		this.#change(range, (session, index, inner) => {
			if (typeof target === 'object' && target !== null && 'pageId' in target) session.publicationPage(target.pageId);
			session.quill = addStoryLink(session.quill, index, inner, target, session.scheme);
		});
	}
	/** Turn a link from `links` into plain text. */
	removeLink(link: Pick<PubLink, 'start'>): void {
		this.#change({ start: link.start, end: link.start }, (session, index, inner) => {
			session.quill = removeStoryLink(session.quill, index, inner.start);
		});
	}
}
