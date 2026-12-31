/**
 * Results that are built once the plain ones are stored: tables of contents,
 * indexes, references to pictures and tables, included pictures and counts.
 * Styles and hidden bookmarks they need are added first; then the results are
 * written from the last to the first, so the positions before them hold.
 *
 * @module doc-edit-field-structures
 */
import { placeBookmarks } from './doc-edit-bookmarks.js';
import { append, copyContent, heldInResult, inTable, NO_FORMAT, richText, showsContent, visibleCharacters, writeContent } from './doc-edit-field-content.js';
import type { FieldContent } from './doc-edit-field-content.js';
import { store } from './doc-edit-field-results.js';
import type { DocFieldUpdate, DocIncludedPicture, DocUpdateFieldOptions, Updater } from './doc-edit-field-results.js';
import { DocEditRefusal } from './doc-edit-error.js';
import { indexContent } from './doc-edit-index.js';
import { formatSection } from './doc-edit-layout.js';
import type { CharacterMove, EditOutcome } from './doc-edit-ops.js';
import { writeParts } from './doc-edit-parts.js';
import { insertPicture, replacePicture } from './doc-edit-pictures.js';
import { markSectionBreak } from './doc-edit-sections.js';
import { openEditSource, paragraphAt } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { addBuiltInStyle } from './doc-edit-styles.js';
import { chain } from './doc-edit-text.js';
import { tocContent } from './doc-edit-toc.js';
import type { EntrySource } from './doc-edit-toc.js';
import { FieldValueError, skip } from './doc-field-format.js';
import { clearResult } from './doc-import-clear.js';
import { importedContent, writeImported } from './doc-import-content.js';
import type { ImportRequest } from './doc-import-content.js';
import { present } from './doc-import-look.js';
import { languageCode } from './doc-index-order.js';
import { listPlaces } from './doc-list-numbers.js';
import type { DocField } from './doc-objects-types.js';
import { countText } from './doc-text-statistics.js';
import type { TextStatistics } from './doc-text-statistics.js';

interface Plan {
	/** Fields to build, by where they begin once the plain results are stored. */
	readonly fields: readonly { readonly cpBegin: number; readonly included: DocIncludedPicture | ImportRequest | undefined }[];
	/** Bookmarks over the results of SET and ASK fields. */
	readonly names: readonly { readonly name: string; readonly cpBegin: number }[];
	readonly options: DocUpdateFieldOptions;
	create(src: EditSource): Updater;
}

type Step = (s: EditSource) => EditOutcome;
interface Built {
	readonly field: DocField;
	readonly steps: readonly Step[];
	readonly bookmarks: readonly Bookmark[];
	readonly result: string;
	readonly unchanged: boolean;
}
interface Bookmark {
	readonly name: string;
	readonly start: number;
	readonly end: number;
}

const COUNTS = new Set(['NUMWORDS', 'NUMCHARS']);
/** Data characters of links hold nothing a reader sees. */
const bare = (text: string) => text.replaceAll('\u0001', '');

/** Words and characters of the main text, with the numbers of lists. */
export function countDocument(src: EditSource): TextStatistics {
	const places = listPlaces(src.formatting);
	const { start, length } = src.ctx.extents.main;
	let text = '';
	for (const p of src.formatting.paragraphs) {
		if (p.cpStart < start || p.cpStart >= start + length) continue;
		const place = places.get(p.cpStart), own = place?.levels[place.level];
		if (place && own) text += `${place.isBullet ? own.text : place.text ?? skip('unsupported-number-format')}${own.follow === 'nothing' ? '' : ' '}`;
		text += `${visibleCharacters(src, p.cpStart, p.cpEnd, { counting: true }).map((c) => c.ch).join('')}\r`;
	}
	return countText(text);
}

const forward = (moves: readonly CharacterMove[], cp: number) => moves.reduce((at, m) => (at <= m.at ? at : at >= m.at + m.removed ? at + m.inserted - m.removed : m.at), cp);
const backward = (moves: readonly CharacterMove[], cp: number) => moves.reduceRight((at, m) => (at <= m.at ? at : at >= m.at + m.inserted ? at + m.removed - m.inserted : m.at), cp);

export function buildStructures(src: EditSource, base: EditOutcome, simple: readonly DocFieldUpdate[], plan: Plan): { outcome: EditOutcome; updates: DocFieldUpdate[] } {
	const open = (o: EditOutcome) => (o.bytes === src.bytes ? src : openEditSource(o.bytes, o.base ?? src.base));
	let current = open(base);
	let outcome = base;
	const run = (steps: readonly Step[]) => {
		if (!steps.length) return;
		const before = outcome;
		outcome = chain(src, [() => before, ...steps]);
		current = open(outcome);
	};
	const names = plan.names.flatMap(({ name, cpBegin }) => {
		const f = current.fields.find((x) => x.cpBegin === cpBegin);
		if (!f) return [];
		const start = f.cpSeparator === undefined ? f.cpEnd : f.cpSeparator + 1;
		const own = current.bookmarks.find((b) => b.name.toLowerCase() === name.toLowerCase());
		return own?.cpStart === start && own.cpEnd === f.cpEnd ? [] : [{ name, start, end: f.cpEnd }];
	});
	if (names.length) run([(s) => placeBookmarks(s, names)]);

	const updates: DocFieldUpdate[] = [...simple];
	const instruction = (f: DocField) => ({ instruction: f.instruction, story: f.story, cpBegin: f.cpBegin });
	const report = (f: DocField, make: () => Omit<DocFieldUpdate, 'instruction' | 'story' | 'cpBegin'>) => {
		try {
			updates.push({ ...instruction(f), ...make() });
		} catch (error) {
			if (!(error instanceof FieldValueError)) throw error;
			updates.push({ ...instruction(f), result: f.result, status: 'skipped', reason: error.message });
		}
	};

	const wanted = plan.fields.map((x) => ({ included: x.included, field: current.fields.find((f) => f.cpBegin === x.cpBegin) })).filter((x): x is typeof x & { field: DocField } => x.field !== undefined);
	const nameOf = (f: DocField, u: Updater) => u.parse(f).name;
	let updater = plan.create(current);
	const structures = wanted.filter((x) => !COUNTS.has(nameOf(x.field, updater)));
	const counts = wanted.filter((x) => COUNTS.has(nameOf(x.field, updater))).map((x) => x.field.cpBegin);
	if (structures.length) {
		const origin = (cp: number) => backward(base.moves, cp);
		const build = (note: (sti: number) => void) => {
			const taken = new Set(current.bookmarks.map((b) => b.name.toLowerCase()));
			return structures.map(({ field, included }) => {
				try {
					return buildOne(current, updater, field, included, { options: plan.options, origin, missing: note, taken });
				} catch (error) {
					if (!(error instanceof FieldValueError)) throw error;
					return { field, reason: error.message };
				}
			});
		};
		const missing = new Set<number>();
		let built = build((sti) => missing.add(sti));
		if (missing.size) {
			run([...missing].sort((a, b) => a - b).map((sti) => (s) => addBuiltInStyle(s, sti)));
			updater = plan.create(current);
			for (const x of structures) x.field = current.fields.find((f) => f.cpBegin === x.field.cpBegin)!;
			built = build(() => skip('unknown-style'));
		}
		const changed = built.filter((b): b is Built => !('reason' in b) && !b.unchanged);
		const bookmarks = changed.flatMap((b) => b.bookmarks);
		const before = outcome.moves.length;
		run([
			...(bookmarks.length ? [(s: EditSource) => placeBookmarks(s, bookmarks)] : []),
			...[...changed].sort((a, b) => b.field.cpBegin - a.field.cpBegin).flatMap((b) => b.steps),
		]);
		const moves = outcome.moves.slice(before);
		const gone = (cp: number) => changed.some(({ field }) => field.cpSeparator !== undefined && cp > field.cpSeparator && cp < field.cpEnd);
		const kept = updates.filter((u) => !gone(u.cpBegin)).map((u) => ({ ...u, cpBegin: forward(moves, u.cpBegin) }));
		updates.splice(0, updates.length, ...kept);
		for (const b of built) {
			updates.push({
				...instruction(b.field), cpBegin: forward(moves, b.field.cpBegin),
				...('reason' in b ? { result: b.field.result, status: 'skipped', reason: b.reason } : { result: b.result, status: b.unchanged ? 'unchanged' : 'updated' }),
			});
		}
		counts.forEach((cp, i) => { counts[i] = forward(moves, cp); });
	}

	if (counts.length) {
		const count = plan.create(current);
		const done: (DocFieldUpdate & { readonly field: DocField })[] = [];
		let longer = 0;
		for (const cp of [...counts].sort((a, b) => a - b)) {
			const f = current.fields.find((x) => x.cpBegin === cp)!;
			report(f, () => {
				const p = count.parse(f), { words, characters } = countDocument(current);
				const number = p.name === 'NUMWORDS' ? words : characters + longer;
				const result = count.finish(f, p, { text: String(number), number });
				const old = f.cpSeparator === undefined ? '' : current.ctx.text.slice(f.cpSeparator + 1, f.cpEnd);
				longer += f.story === 'main' ? countText(result).characters - countText(old).characters : 0;
				const status = result === old ? 'unchanged' as const : 'updated' as const;
				if (status === 'updated') done.push({ ...instruction(f), field: f, result, status });
				return { result, status };
			});
		}
		if (done.length) {
			const before = outcome.moves.length;
			run([(s) => store(s, done)]);
			const moves = outcome.moves.slice(before);
			const at = (cp: number) => done.reduce((n, u) => n + (u.field.cpEnd < cp ? u.result.length - (u.field.cpSeparator === undefined ? -1 : u.field.cpEnd - u.field.cpSeparator - 1) : 0), cp);
			updates.forEach((u, i) => { updates[i] = { ...u, cpBegin: moves.length ? at(u.cpBegin) : u.cpBegin }; });
		}
	}
	return { outcome, updates: updates.sort((a, b) => a.cpBegin - b.cpBegin) };
}

interface BuildContext {
	readonly options: DocUpdateFieldOptions;
	readonly origin: (cp: number) => number;
	/** Told about a built-in style the document lacks. */
	readonly missing: (sti: number) => void;
	/** Names of bookmarks in use, in small letters. */
	readonly taken: Set<string>;
}

function buildOne(src: EditSource, updater: Updater, field: DocField, included: Plan['fields'][number]['included'], context: BuildContext): Built {
	const p = updater.parse(field);
	const bookmarks: Bookmark[] = [];
	const start = field.cpSeparator === undefined ? field.cpEnd : field.cpSeparator + 1;
	const finish = (built: FieldContent, more: { columns?: number | undefined; table?: boolean } = {}): Built => {
		const p = paragraphAt(src, field.cpBegin);
		// Entries never share the paragraph of text before the field.
		const lead = more.table && built.paragraphs.length > 0 && more.columns === undefined && field.cpBegin > p.cpStart;
		const content: FieldContent = lead ? { paragraphs: [{ ...append(richText(), '\r', NO_FORMAT), istd: p.style, grpprl: NO_FORMAT }, ...built.paragraphs], tail: built.tail } : built;
		const text = [...content.paragraphs.map((x) => x.text), content.tail.text].join('');
		const result = text.replaceAll(/\u0013[^\u0014]*\u0014|\u0015/gu, '');
		const pictures = /[\u0001\u0007]/u.test(text);
		const framed = src.ctx.text[start] === '\u000c' && src.ctx.text[field.cpEnd - 1] === '\u000c';
		if (more.columns !== undefined && framed) return withinSections(src, field, start, content, more.columns, bookmarks, result);
		if (!pictures && more.columns === undefined && showsContent(src, field, content, bare, !more.table)) return { field, steps: [], bookmarks: [], result, unchanged: true };
		const held = heldInResult(src, start, field.cpEnd);
		if (held) skip(held);
		if (more.columns === undefined) return { field, steps: [(s) => writeContent(s, field, content)], bookmarks, result, unchanged: false };
		return { field, steps: inSections(src, field, start, content, more.columns), bookmarks, result, unchanged: false };
	};
	if (included && 'other' in included) return importSteps(src, field, start, included);
	if (included) return { field, steps: pictureSteps(src, field, start, included), bookmarks, result: '\u0001', unchanged: false };
	if (p.name !== 'TOC' && p.name !== 'INDEX') {
		const name = (p.name === 'REF' ? p.args[0]?.text : p.name) ?? '';
		const b = src.bookmarks.find((x) => x.name.toLowerCase() === name.toLowerCase()) ?? skip('missing-bookmark');
		if (b.cpStart <= field.cpEnd && b.cpEnd > field.cpBegin) skip('refers-to-itself');
		const content = copyContent(src, b.cpStart, b.cpEnd, { inTable: inTable(src, field.cpBegin) });
		return finish(content);
	}
	const source: EntrySource = {
		src, layout: context.options.layout, origin: context.origin,
		parse: (f) => updater.parse(f),
		sequence: (name, cp) => updater.sequenceBefore(name, cp, field),
		style(sti) {
			const own = src.formatting.styles.find((s) => s?.sti === sti);
			if (own) return own.istd;
			context.missing(sti);
			return 0;
		},
		bookmark(from, to) {
			const own = src.bookmarks.find((b) => /^_Toc\d+$/iu.test(b.name) && b.cpStart === from && b.cpEnd <= paragraphAt(src, from).cpEnd)?.name ?? bookmarks.find((b) => b.start === from)?.name;
			if (own) return own;
			let n = 100_000_001 + context.taken.size;
			while (context.taken.has(`_toc${n}`)) n++;
			const name = `_Toc${n}`;
			context.taken.add(name.toLowerCase());
			bookmarks.push({ name, start: from, end: to });
			return name;
		},
	};
	if (p.name === 'TOC') return finish(tocContent(source, field, p), { table: true });
	const { content, columns } = indexContent(source, field, p, languageCode(context.options.locale ?? 'en-US') ?? 0);
	return finish(content, { columns, table: true });
}

const fieldAt = (s: EditSource, cpBegin: number): DocField => s.fields.find((f) => f.cpBegin === cpBegin) ?? skip('unsupported-content');

function importSteps(src: EditSource, field: DocField, start: number, request: ImportRequest): Built {
	let content: FieldContent, plain: boolean;
	try {
		({ content, plain } = importedContent(src, field, request));
	} catch (error) {
		if (error instanceof DocEditRefusal) return skip(error.message);
		if (error instanceof RangeError || error instanceof TypeError) return skip('invalid-content');
		throw error;
	}
	const text = [...content.paragraphs.map((x) => x.text), content.tail.text].join(''), result = text.replaceAll(/\u0013[^\u0014\u0015]*\u0014?|\u0015/gu, '');
	plain &&= !/[\u0001\u0007]/u.test(text) && content.paragraphs.every((x) => !x.nested);
	if (plain && showsContent(src, field, content, (x) => x, true)) return { field, steps: [], bookmarks: [], result, unchanged: true };
	const held = heldInResult(src, start, field.cpEnd) !== undefined, before = held && request.look === 'MERGEFORMAT' ? present(src, field) : undefined;
	const write = (s: EditSource) => writeImported(s, fieldAt(s, field.cpBegin), request, before);
	const steps: Step[] = held ? [(s) => clearResult(s, start, field.cpEnd), write] : [write];
	// Notes, drawings and sections depend on the document around them, so try before anything is changed.
	if (steps.length > 1 || !plain) {
		try {
			chain(src, steps);
		} catch (error) {
			if (error instanceof DocEditRefusal) return skip(error.reason);
			throw error;
		}
	}
	return { field, steps, bookmarks: [], result, unchanged: false };
}

function pictureSteps(src: EditSource, field: DocField, start: number, picture: DocIncludedPicture): Step[] {
	const { widthTwips, heightTwips } = picture;
	const size = { ...(widthTwips !== undefined && { widthTwips }), ...(heightTwips !== undefined && { heightTwips }) };
	const own = (s: EditSource) => s.objects.inlinePictures.filter((x) => x.cp >= start && x.cp < field.cpEnd);
	if (field.cpSeparator !== undefined && own(src).length === 1 && field.cpEnd - start === 1) return [(s) => replacePicture(s, own(s)[0]!, picture.picture, size)];
	const held = heldInResult(src, start, field.cpEnd);
	if (held) skip(held);
	const at = field.cpSeparator === undefined ? field.cpEnd + 1 : start;
	return [(s) => writeContent(s, field, { paragraphs: [], tail: richText() }), (s) => insertPicture(s, at, picture.picture, size)];
}

/** An index with columns: a section of its own between two continuous breaks. */
function inSections(src: EditSource, field: DocField, start: number, content: FieldContent, columns: number): Step[] {
	const p = paragraphAt(src, field.cpBegin);
	const own = src.formatting.styles[p.style] ? p.style : 0;
	const line = () => ({ ...append(richText(), '\r', NO_FORMAT), istd: own, grpprl: NO_FORMAT });
	const framed: FieldContent = { paragraphs: [line(), ...content.paragraphs, line()], tail: content.tail };
	const first = field.cpSeparator === undefined ? start + 1 : start;
	const length = content.paragraphs.reduce((n, x) => n + x.text.length, 0);
	const section = src.structure.sections.findIndex((s) => field.cpBegin >= s.start && field.cpBegin < s.end);
	return [
		(s) => writeContent(s, field, framed),
		(s) => markSectionBreak(s, first + 1 + length),
		(s) => markSectionBreak(s, first),
		(s) => formatSection(s, section + 1, { breakType: 'continuous', columnCount: columns, pageNumberStart: null }),
		(s) => formatSection(s, section + 2, { breakType: 'continuous', pageNumberStart: null }),
	];
}

/** Renew the entries of an index that has its section already. */
function withinSections(src: EditSource, field: DocField, start: number, content: FieldContent, columns: number, bookmarks: readonly Bookmark[], result: string): Built {
	const from = start + 1, to = field.cpEnd - 1;
	const old = src.paragraphs.filter((p) => p.cpStart >= from && p.cpEnd <= to);
	const section = src.structure.sections.findIndex((s) => from >= s.start && from < s.end);
	const same = old.length === content.paragraphs.length && old.every((p, i) => p.style === content.paragraphs[i]!.istd && bare(src.ctx.text.slice(p.cpStart, p.cpEnd)) === bare(content.paragraphs[i]!.text));
	const resize: Step[] = src.structure.sections[section]!.columnCount === columns ? [] : [(s) => formatSection(s, section, { columnCount: columns })];
	if (same) return { field, steps: resize, bookmarks, result, unchanged: !resize.length };
	if (!old.length || old[0]!.cpStart !== from || old.at(-1)!.cpEnd !== to || heldInResult(src, from, to)) return skip('result-holds-references');
	const text = content.paragraphs.map((x) => x.text).join('');
	const block = {
		text, runs: content.paragraphs.flatMap((x) => x.runs),
		paragraphs: content.paragraphs.map((x) => ({ length: x.text.length, istd: x.istd, grpprl: x.grpprl })),
	};
	return {
		field, bookmarks, result, unchanged: false,
		steps: [(s) => writeParts(s, [{ from, to, block, change: { at: from, removed: to - from, inserted: text.length, before: false } }]), ...resize],
	};
}
