/**
 * What Word tidies up when its user deletes or types over a selection: the
 * spaces next to it and the paragraph mark that stays. Measured with Word 16.
 *
 * @module doc-edit-tidy
 */
import { storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { withTableMembership } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';

/** One replacement of a plan. They do not overlap and are made from the last to the first. */
export interface Cut {
	readonly from: number;
	readonly to: number;
	readonly text: string;
}

const CLOSING = '.,;:?!)]\u201d', OPENING = '\u201c([';
const isHan = (c: string) => /^[\u2e80-\u9fff]$/u.test(c);
const isLetter = (c: string) => /^\p{L}$/u.test(c);
/** Characters that make up one word together. */
const wordKind = (c: string) => (isHan(c) ? 2 : /^[\p{L}\p{N}'\u2019]$/u.test(c) ? 1 : 0);
const joined = (a: string, b: string) => wordKind(a) !== 0 && wordKind(a) === wordKind(b);

interface Around {
	readonly before: string;
	readonly beforeThat: string;
	readonly after: string;
	readonly afterThat: string;
	/** A paragraph mark stays between the two sides. */
	readonly marked: boolean;
}

/** Add a space between the two sides, take one away from the left or the right side, or leave them. */
type Tidying = 'add' | 'cut-before' | 'cut-after' | undefined;

/** Whether what goes begins or ends with a word that does not go on outside. */
function holdsWord(gone: string, before: string, after: string): boolean {
	const core = gone.trim(), last = gone.replace(/ +$/u, '').at(-1) ?? '';
	const startsWord = isLetter(gone[0]!) && !joined(before, gone[0]!);
	const partOfWord = !gone.endsWith(' ') && joined(last, after);
	if (gone[0] !== ' ' && core !== '' && [...core].every((c) => wordKind(c) !== 0)) return startsWord && !partOfWord;
	return startsWord || (isLetter(last) && !partOfWord);
}

function tidying(gone: string, { before, beforeThat, after, afterThat, marked }: Around): Tidying {
	const opening = before === '' || `${OPENING}\t\v\u2013`.includes(before) || isHan(before);
	if (after === '') return gone.endsWith(' ') && before !== ' ' && before !== '\v' && (before !== '' || gone.includes('\r')) ? 'add' : undefined;
	const closing = `${CLOSING}\t\u00a0\u2013\u2019`.includes(after) || isHan(after);
	if (before === ' ') {
		if (after === ' ') return marked || holdsWord(gone, before, after) ? 'cut-after' : undefined;
		return closing && beforeThat !== ' ' ? 'cut-before' : undefined;
	}
	if (after === ' ') return opening && afterThat !== ' ' && (afterThat !== '\r' || (before === '' && holdsWord(gone, before, after))) ? 'cut-after' : undefined;
	if (closing) return before === ',' && after === ',' ? 'add' : undefined;
	if (OPENING.includes(after)) return before === '\v' ? undefined : 'add';
	if (opening) return undefined;
	if (CLOSING.includes(before)) return 'add';
	return !(before === '"' && after === '"') && holdsWord(gone, before, after) ? 'add' : undefined;
}

/** Text without spaces to tidy: marks, anchors, cells, breaks. */
const SPECIAL = /[\u0001-\u0008\u000c\u0013-\u0015]/u;

export interface TidyPlan {
	readonly cuts: readonly Cut[];
	/** The paragraph that begins before the selection keeps its format when it runs together with a later one. */
	readonly joins: boolean;
}

/** What to replace so that `[from, to)` goes, or `text` takes its place, the way it does in Word. `tables` says where tables stood in the range that are gone already. */
export function tidyPlan(src: EditSource, from: number, to: number, text: string, tables?: 'inside' | 'end'): TidyPlan {
	const story = src.ctx.extents[storyAt(src, from, to)], all = src.ctx.text, gone = all.slice(from, to);
	const whole = { from, to, text }, inside = from > story.start && !/[\r\u0007\u000c]/u.test(all[from - 1]!);
	const plan = (...cuts: Cut[]): TidyPlan => ({ cuts, joins });
	let joins = false;
	if (from === to || /[\u0007\u000c]/u.test(gone)) return plan(whole);
	const last = to === story.start + story.length;
	const first = all.indexOf('\r', from);
	if (text !== '') {
		// The mark at the end of a selection stays.
		joins = inside && gone.slice(0, -1).includes('\r');
		if (tables === 'end' || !gone.endsWith('\r')) { joins = inside && gone.includes('\r'); return plan(whole); }
		return plan({ from, to: to - 1, text });
	}
	const marked = inside && tables !== 'end' && (tables === 'inside' || gone.indexOf('\r', 1) > 0);
	joins = inside && gone.includes('\r') && (last || !marked);
	const cuts: Cut[] = last ? [{ from, to: to - 1, text: '' }] : marked ? [{ from: first + 1, to, text: '' }, { from, to: first, text: '' }] : [whole];
	if (gone === '\r' || (!inside && gone.endsWith('\r'))) return plan(...cuts);
	const at = (cp: number) => (cp < story.start || cp >= story.start + story.length || /[\r\u0007\u000c]/u.test(all[cp]!) ? '' : all[cp]!);
	// A selection that ends with a paragraph mark which stays ends before it.
	const short = gone.endsWith('\r') && (marked || last), before = at(from - 1), after = short ? '' : at(to);
	if (SPECIAL.test(gone) || SPECIAL.test(before + after)) return plan(...cuts);
	const what = tidying(short ? gone.slice(0, -1) : gone, { before, beforeThat: before && at(from - 2), after, afterThat: all[to + 1] ?? '', marked });
	if (what === 'cut-after') return plan({ ...cuts[0]!, to: to + 1 }, ...cuts.slice(1));
	if (what === 'cut-before') return plan(...cuts.slice(0, -1), { ...cuts.at(-1)!, from: from - 1 });
	if (what !== 'add') return plan(...cuts);
	// The space stands on the side where the selection had one.
	const right = marked && !last && gone.endsWith(' ');
	return right ? plan({ ...cuts[0]!, text: ' ' }, ...cuts.slice(1)) : plan(...cuts.slice(0, -1), { ...cuts.at(-1)!, text: ' ' });
}

/** Carry out the plan with `replace`. */
export function tidily(
	src: EditSource, from: number, to: number, text: string, replace: (src: EditSource, from: number, to: number, text: string) => EditOutcome, tables?: 'inside' | 'end',
): EditOutcome {
	const { cuts, joins } = tidyPlan(src, from, to, text, tables), steps = cuts.map((x) => (s: EditSource) => replace(s, x.from, x.to, x.text));
	if (!joins) return chain(src, steps);
	const p = paragraphAt(src, from), own = readBlock(src, p.cpStart, p.cpEnd).paragraphs[0]!, like = own.expanded ?? own;
	return chain(src, [...steps, (s) => {
		const joined = paragraphAt(s, p.cpStart), block = readBlock(s, joined.cpStart, joined.cpEnd), mark = block.paragraphs[0]!;
		block.paragraphs = [{ length: mark.length, istd: like.istd, grpprl: withTableMembership(like.grpprl, (mark.expanded ?? mark).grpprl) }];
		return { bytes: writeEdit(s, { content: { start: joined.cpStart, end: joined.cpEnd, block } }), text: s.ctx.text, moves: [] };
	}]);
}
