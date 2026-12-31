/**
 * Delete and unlink fields for their user, as Word does: with the bookmarks,
 * the fields inside and the look of a link.
 *
 * @module doc-edit-field-removal
 */
import { removeBookmarksIn } from './doc-edit-bookmarks.js';
import { refuse } from './doc-edit-error.js';
import { removeField } from './doc-edit-fields.js';
import { checkRemoval } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import { joinPrls, splitPrls } from './doc-edit-prl.js';
import { rewriteFormatting } from './doc-edit-revisions.js';
import { removeShape } from './doc-edit-shapes.js';
import { anchorSteps } from './doc-edit-table-removal.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import type { DocField } from './doc-objects-types.js';

/** Identifiers of the character styles Word gives the text of links. */
const LINK_STYLES = new Set([85, 86]);

/** Delete a field with the bookmarks in it, and on request with its notes, comments and drawings. */
export function removeFieldWithMarks(src: EditSource, field: DocField, removeAnchors = false): EditOutcome {
	const range = [field.cpBegin, field.cpEnd + 1] as const;
	const anchors = removeAnchors ? anchorSteps(src, [range]) : [];
	let { cpEnd } = field;
	const outcome = chain(src, [...anchors.map((step) => (s: EditSource) => {
		const gone = step(s);
		for (const m of gone.moves) if (m.at > field.cpBegin && m.at <= cpEnd) cpEnd += m.inserted - m.removed;
		return gone;
	}), (s) => removeBookmarksIn(s, [[field.cpBegin, cpEnd + 1]]), (s) => removeField(s, { ...field, cpEnd })]);
	return anchors.length ? { ...outcome, withText: true } : outcome;
}

/** Delete a shape. One that stands in line with the text by a SHAPE field takes the field and its picture along. */
export function removeShapeWithField(src: EditSource, cp: number, spid: number): EditOutcome {
	const field = src.fields.find((f) => f.cpSeparator !== undefined && f.cpSeparator < cp && f.cpEnd > cp && /^\s*SHAPE\b/iu.test(f.instruction));
	const alone = field && /^\u0001?\u0008\u0001?$/u.test(src.ctx.text.slice(field.cpSeparator! + 1, field.cpEnd));
	const steps = [(s: EditSource) => removeShape(s, cp, spid)];
	if (alone) steps.push((s) => removeField(s, { ...field, cpEnd: field.cpEnd - 1 }));
	return chain(src, steps);
}

/** The macro name of a button, and what stands before the text it shows. */
const BUTTON = /^\s*MACROBUTTON\s+(?:"[^"]*"|\S+)\s*"?/iu;

/** Unlink a field that shows no result: a button leaves its text, and a hidden number or SET leaves nothing. */
function unlinkWithoutResult(src: EditSource, field: DocField): EditOutcome | undefined {
	const code = src.ctx.text.slice(field.cpBegin + 1, field.cpSeparator ?? field.cpEnd);
	const button = BUTTON.exec(code)?.[0].length;
	const hidden = /^\s*SET\s/iu.test(code) || (field.cpSeparator === undefined && /^\s*SEQ\s.*\\h\b/iu.test(code));
	if ((button === undefined && !hidden) || /[\u0013\u0014]/u.test(code)) return undefined;
	const from = field.cpBegin + 1 + (button ?? code.length), to = field.cpBegin + 1 + code.length;
	const cuts: [number, number][] = [[field.cpBegin, from], [to, field.cpEnd + 1]];
	if (from === to) return removeFieldWithMarks(src, field);
	checkRemoval(src, field.cpBegin + 1, from, false);
	if (field.cpSeparator !== undefined) checkRemoval(src, field.cpSeparator + 1, field.cpEnd, false);
	return chain(src, [(s) => removeBookmarksIn(s, cuts), (s) => writeSplices(s, cuts.map(([start, end]) => ({ start, end, text: '', runs: [], fieldMarks: [] })))]);
}

/** Keep only the text of a field. The fields in the result become text too, and a link loses its look. */
export function unlinkNestedFields(src: EditSource, field: DocField): EditOutcome {
	const shownCode = unlinkWithoutResult(src, field);
	if (shownCode) return shownCode;
	if (field.cpSeparator === undefined) return refuse('field-without-result');
	const cuts: [number, number][] = [];
	const inside = src.fields.filter((f) => f.cpBegin >= field.cpBegin && f.cpEnd <= field.cpEnd && f.cpSeparator !== undefined).sort((a, b) => a.cpBegin - b.cpBegin);
	// Fields in a field code go with it.
	let shown = field.cpBegin;
	for (const f of inside) {
		if (f.cpBegin < shown) continue;
		const separator = f.cpSeparator!;
		checkRemoval(src, f.cpBegin + 1, separator, false);
		cuts.push([f.cpBegin, separator + 1], [f.cpEnd, f.cpEnd + 1]);
		shown = separator + 1;
	}
	cuts.sort((a, b) => a[0] - b[0]);
	// A link inside another field keeps the look, as in Word.
	const from = field.cpSeparator + 1, isLink = field.kind === 'hyperlink' && field.cpEnd > from;
	const styles = new Set(src.formatting.styles.flatMap((s) => (s?.type === 'character' && LINK_STYLES.has(s.sti) ? [s.istd] : [])));
	const plain = (grpprl: Uint8Array) => joinPrls(splitPrls(grpprl).filter((p) => p.opcode !== 0x4a30 || !styles.has(p.bytes[2]! | (p.bytes[3]! << 8))));
	return chain(src, [
		...(isLink && styles.size ? [(s: EditSource) => rewriteFormatting(s, from, field.cpEnd, plain)] : []),
		(s) => removeBookmarksIn(s, cuts),
		(s) => writeSplices(s, cuts.map(([start, end]) => ({ start, end, text: '', runs: [], fieldMarks: [] }))),
	]);
}
