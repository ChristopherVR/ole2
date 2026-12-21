/**
 * Change the formatting stored in a style: the STD record of the stylesheet
 * is rebuilt, every other record is copied ([MS-DOC] 2.9.258, 2.9.271).
 *
 * @module doc-edit-styles
 */
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits, paragraphEdits } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { styleParagraphProps } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, editGrpprl } from './doc-edit-prl.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';

const STSH = 1;
const u16 = (v: number) => Uint8Array.of(v & 255, v >>> 8);

export interface StyleChange {
	character?: DocCharacterFormatChange | undefined;
	paragraph?: Omit<DocParagraphFormatChange, 'styleId'> | undefined;
}

/** Set or remove properties of one paragraph or character style. */
export function formatStyle(src: EditSource, istd: number, change: StyleChange): EditOutcome {
	const { ctx } = src;
	const style = src.formatting.styles[istd] ?? refuse('unknown-style');
	if (style.type !== 'paragraph' && style.type !== 'character') refuse('unsupported-style-type');
	if (change.paragraph && style.type !== 'paragraph') refuse('unsupported-style-type');
	if ((change.paragraph as DocParagraphFormatChange | undefined)?.styleId !== undefined || change.character?.styleId !== undefined) refuse('invalid-formatting');
	const at = ctx.pair(STSH);
	const sheet = ctx.table.slice(at.fc, at.fc + at.lcb);
	const v = new DataView(sheet.buffer);
	const head = 2 + v.getUint16(0, true);
	const cbBase = v.getUint16(4, true);
	let pos = head;
	for (let i = 0; i < istd; i++) pos += 2 + v.getUint16(pos, true);
	const cb = v.getUint16(pos, true);
	const std = sheet.slice(pos + 2, pos + 2 + cb);
	const fonts = new FontEditor(ctx);
	const next = rebuild(std, cbBase, istd, style.type, (kind, grpprl) => {
		if (kind === 'character') {
			return change.character ? editGrpprl(grpprl, characterEdits(change.character, { fontIndex: (n) => fonts.index(n), isCharacterStyle: () => false })) : grpprl;
		}
		if (!change.paragraph) return grpprl;
		return editGrpprl(grpprl, paragraphEdits(change.paragraph, {
			isParagraphStyle: () => false,
			listCount: src.formatting.lists.overrides.length,
			style: style.basedOn === undefined ? {} : styleParagraphProps(src, style.basedOn),
		}));
	});
	const bytes = concatBytes([sheet.subarray(0, pos), u16(next.length), next, sheet.subarray(pos + 2 + cb)]);
	const tables = new Map<number, Uint8Array | null>([[STSH, bytes]]);
	const font = fonts.table();
	if (font) tables.set(font[0], font[1]);
	return { bytes: writeEdit(src, { tables }), text: ctx.text, moves: [] };
}

function rebuild(
	std: Uint8Array, cbBase: number, istd: number, type: 'paragraph' | 'character',
	edit: (kind: 'paragraph' | 'character', grpprl: Uint8Array) => Uint8Array,
): Uint8Array {
	const v = new DataView(std.buffer, std.byteOffset, std.byteLength);
	let at = cbBase + 2 + v.getUint16(cbBase, true) * 2 + 2;
	if (at & 1) at++;
	const parts: Uint8Array[] = [std.slice(0, at)];
	const count = v.getUint16(4, true) & 0xf;
	const kinds = type === 'paragraph' ? ['paragraph', 'character'] as const : ['character'] as const;
	for (let i = 0; i < count; i++) {
		if (at + 2 > std.length) return refuse('invalid-style');
		const cb = v.getUint16(at, true);
		if (at + 2 + cb > std.length) return refuse('invalid-style');
		let upx: Uint8Array = std.slice(at + 2, at + 2 + cb);
		const kind = kinds[i];
		if (kind === 'character') upx = edit(kind, upx).slice();
		else if (kind === 'paragraph') upx = concatBytes([u16(istd), edit(kind, upx.subarray(2))]);
		if (upx.length > 0x7fff) return refuse('formatting-too-large');
		parts.push(u16(upx.length), upx, new Uint8Array(upx.length & 1));
		at += 2 + cb + (cb & 1);
	}
	if (kinds.length > count) refuse('invalid-style');
	const out = concatBytes(parts);
	new DataView(out.buffer).setUint16(6, out.length, true); // StdfBase.bchUpe repeats cbStd
	return out;
}
