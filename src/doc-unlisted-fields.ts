/**
 * Fields the field tables leave out: Word stores XE, TC and RD fields, which
 * have no result, only as field characters in the text.
 *
 * @module doc-unlisted-fields
 */
import type { EditSource } from './doc-edit-source.js';
import type { DocStoryId } from './doc-story.js';

/** An XE, TC or RD field. Positions are absolute; `cpEnd` is that of its end mark. */
export interface DocEntryField {
	readonly story: DocStoryId;
	readonly cpBegin: number;
	readonly cpSeparator: number | undefined;
	readonly cpEnd: number;
	readonly instruction: string;
}

const cache = new WeakMap<EditSource, readonly DocEntryField[]>();

/** Fields without an entry in a field table, in text order. */
export function unlistedFields(src: EditSource): readonly DocEntryField[] {
	const known = cache.get(src);
	if (known) return known;
	const { text } = src.ctx;
	const listed = new Set(src.fields.flatMap((f) => [f.cpBegin, ...(f.cpSeparator === undefined ? [] : [f.cpSeparator]), f.cpEnd]));
	const out: DocEntryField[] = [];
	const open: { begin: number; separator: number | undefined }[] = [];
	for (const m of text.matchAll(/[\u0013-\u0015]/gu)) {
		const cp = m.index;
		if (listed.has(cp)) continue;
		if (m[0] === '\u0013') open.push({ begin: cp, separator: undefined });
		else if (m[0] === '\u0014') { if (open.length) open.at(-1)!.separator ??= cp; }
		else {
			const f = open.pop();
			const story = src.ctx.storyOf(cp);
			if (!f || src.ctx.storyOf(f.begin) !== story) continue;
			out.push({ story, cpBegin: f.begin, cpSeparator: f.separator, cpEnd: cp, instruction: text.slice(f.begin + 1, f.separator ?? cp).trim() });
		}
	}
	const sorted = Object.freeze(out.sort((a, b) => a.cpBegin - b.cpBegin));
	cache.set(src, sorted);
	return sorted;
}
