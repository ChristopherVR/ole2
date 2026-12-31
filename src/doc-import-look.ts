/**
 * The format switches of a field whose result comes from another document.
 *
 * @module doc-import-look
 */
import { append, isTableText, richText } from './doc-edit-field-content.js';
import type { FieldContent, RichText } from './doc-edit-field-content.js';
import { sliceRuns } from './doc-edit-ops.js';
import { inheritableChpx } from './doc-edit-prl.js';
import { paragraphAt, readBlock } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import type { FormatImport } from './doc-import-formats.js';
import type { DocField } from './doc-objects-types.js';

/** `MERGEFORMAT` keeps the look of the present result word by word, `CHARFORMAT` gives the look of the field code. */
export type FormatSwitch = 'MERGEFORMAT' | 'CHARFORMAT';

/** Give new content the look that the switch of the field asks for. */
export function dress(src: EditSource, f: DocField, look: FormatSwitch | undefined, content: FieldContent, formats: FormatImport): void {
	if (look === undefined) return;
	const parts = [...content.paragraphs, content.tail];
	if (parts.some((x) => /[\u0001\u0002\u0005\u0007\u0008\u000c\u0013]/u.test(x.text)) || content.paragraphs.some((x) => isTableText(x.grpprl))) skip('unsupported-format');
	if (look === 'CHARFORMAT') likeCode(src, f, content, formats);
	else likeBefore(src, f, content);
}

/** All text looks as the first letter of the field code, in the paragraph style that it has once the content is there. */
function likeCode(src: EditSource, f: DocField, content: FieldContent, formats: FormatImport): void {
	const p = paragraphAt(src, f.cpBegin), block = readBlock(src, p.cpStart, p.cpEnd);
	const letter = src.ctx.text.slice(f.cpBegin + 1).search(/\S/u) + f.cpBegin + 1 - p.cpStart;
	const code = inheritableChpx(sliceRuns(block.runs, letter, letter + 1)[0]!.grpprl), style = content.paragraphs[0]?.istd ?? p.style;
	const set = (x: RichText, istd: number) => {
		const grpprl = formats.characterLook(style, code, istd);
		x.runs = x.text ? [{ length: x.text.length, grpprl }] : [];
	};
	for (const x of content.paragraphs) set(x, x.istd);
	set(content.tail, content.paragraphs.length ? paragraphAt(src, f.cpEnd).style : style);
}

interface OldParagraph {
	readonly istd: number;
	readonly grpprl: Uint8Array;
	/** Looks of its words and the characters between them. */
	readonly looks: readonly Uint8Array[];
}

/** The paragraphs of the present result, the last one with what it has before the end of the field. */
function present(src: EditSource, f: DocField): OldParagraph[] {
	const start = f.cpSeparator === undefined ? f.cpEnd : f.cpSeparator + 1;
	if (start >= f.cpEnd) return [];
	return src.paragraphs.filter((p) => p.cpEnd > start && p.cpStart <= f.cpEnd).map((p) => {
		const from = Math.max(start, p.cpStart), text = src.ctx.text.slice(from, Math.min(f.cpEnd, p.cpEnd));
		if (p.props.inTable || /[\u0000-\u0008\u000c\u000e-\u001f]/u.test(text)) return skip('unsupported-format');
		const block = readBlock(src, p.cpStart, p.cpEnd), own = block.paragraphs[0]!, { istd, grpprl } = own.expanded ?? own;
		return { istd, grpprl, looks: pieces(text).map(({ at }) => inheritableChpx(sliceRuns(block.runs, from - p.cpStart + at, from - p.cpStart + at + 1)[0]!.grpprl)) };
	});
}

/**
 * Words and the characters between them take the look of those in the same place of the present result, and
 * paragraphs its paragraph formatting. A new paragraph goes on where the one before it stopped. When it is
 * longer than the old paragraph, the rest of it looks as it does in the other document.
 */
function likeBefore(src: EditSource, f: DocField, content: FieldContent): void {
	const old = present(src, f);
	let at = 0, word = 0;
	const dressText = (x: RichText): OldParagraph | undefined => {
		while (at < old.length && word >= old[at]!.looks.length) {
			at++;
			word = 0;
		}
		const like = old[at], runs = richText();
		let from = 0;
		for (const piece of pieces(x.text)) {
			const look = like?.looks[word];
			if (look) {
				append(runs, x.text.slice(piece.at, piece.at + piece.length), look);
				from = piece.at + piece.length;
				word++;
			} else for (const r of sliceRuns(x.runs, piece.at, piece.at + piece.length)) append(runs, x.text.slice(from, from += r.length), r.grpprl);
		}
		x.runs = runs.runs;
		return like;
	};
	content.paragraphs.forEach((x, i) => {
		const like = dressText(x);
		if (like) content.paragraphs[i] = { ...x, istd: like.istd, grpprl: like.grpprl };
	});
	dressText(content.tail);
}

/** What belongs to a word besides `,`, `.` and `$`, which do so once it holds a digit. */
const LETTER = "\\p{L}\\p{M}'\\u2019+\\u00a0\\u2005\\u200d\\u3000-\\u303f\\u{10000}-\\u{10ffff}\\-";
const PIECE = new RegExp(`(?=[${LETTER}\\p{Nd}])[${LETTER}]*(?:\\p{Nd}[${LETTER}\\p{Nd},.$]*)?|[ \\t]+|[^]`, 'gu');
/** Words, runs of spaces, and every other character by itself. */
export const pieces = (text: string) => [...text.matchAll(PIECE)].map((m) => ({ at: m.index, length: m[0].length }));
