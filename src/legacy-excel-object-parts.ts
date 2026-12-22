/**
 * Rewrites the parts of an `OBJ` record and builds the formulas they hold.
 *
 * @module legacy-excel-object-parts
 */
import type { DrawingShape } from './legacy-excel-drawing.js';
import { compileFormula } from './legacy-excel-formula-compile.js';
import { FT, objectParts } from './legacy-excel-object-record.js';
import { ptgTokens } from './legacy-excel-ptg-rewrite.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

/** Order of the parts in the record (MS-XLS 2.4.181). */
const ORDER: readonly number[] = [
	FT.common,
	FT.groupMarker,
	FT.pictureFormat,
	FT.pictureFlags,
	FT.checkBox,
	FT.radioButton,
	FT.scroll,
	FT.note,
	FT.macro,
	FT.pictureFormula,
	FT.checkLink,
	FT.scrollLink,
	FT.checkData,
	FT.radioData,
	FT.edit,
	FT.list,
	FT.groupBox,
];
const MAX_OBJECT = 8224;

/** The parts of an `OBJ`, changed one at a time and written back together. */
export class ObjectParts {
	readonly #parts = new Map<number, Uint8Array>();
	constructor(readonly shape: DrawingShape) {
		const parts = objectParts(shape.obj!.data);
		if (!parts || new Set(parts.map((part) => part.ft)).size !== parts.length) refuse('object-layout-not-supported');
		for (const { ft, data } of parts) this.#parts.set(ft, new Uint8Array(data));
	}
	get(ft: number): Uint8Array | undefined {
		return this.#parts.get(ft);
	}
	/** Set a part, or remove it. */
	set(ft: number, data: Uint8Array | undefined): void {
		if (data) this.#parts.set(ft, data);
		else this.#parts.delete(ft);
	}
	write(): void {
		const out = new ByteWriter();
		for (const ft of ORDER) {
			const data = this.#parts.get(ft);
			// Excel writes the same size for every list.
			if (data) out.u16(ft).u16(ft === FT.list && data.length > 2 ? 0x1fee : data.length).bytes(data);
		}
		// A list is the end of its record.
		if (!this.#parts.has(FT.list)) out.u32(0);
		if (out.length > MAX_OBJECT) refuse('list-too-long');
		this.shape.obj!.data = out.done();
	}
}

/** Tokens for a cell, range or name in an object record. Cells of the sheet itself are stored without their sheet. */
export function objectTokens(editor: XlsWorkbookEditor, tab: number, text: string, area: boolean): Uint8Array {
	if (typeof text !== 'string') refuse('invalid-object-reference');
	const { references } = editor;
	const own = references.sheetNames()[tab]!;
	const plain = text.trim().replace(/^=/, '');
	const local = /^\$?[a-z]{1,2}\$?\d+(:\$?[a-z]{1,2}\$?\d+)?$/i.test(plain);
	const full = local ? `'${own.replace(/'/g, "''")}'!${plain}` : plain;
	const { rgce, extra } = compileFormula(full, references, { kind: 'name' });
	const tokens = ptgTokens(rgce);
	const [token] = tokens;
	if (tokens.length !== 1 || extra.length || !token) refuse('invalid-object-reference');
	const view = viewOf(rgce);
	if (token.base === 0x23) return new ByteWriter().u8(0x23).u32(view.getUint32(1, true)).done();
	const range = token.base === 0x3b;
	if ((token.base !== 0x3a && !range) || (range && !area)) refuse('invalid-object-reference');
	const ixti = view.getUint16(1, true);
	const xti = references.xtis()[ixti];
	if (!references.selfXtis().has(ixti) || !xti || xti.first !== xti.last) refuse('invalid-object-reference');
	// The sheet of a chart has no cells of its own.
	if (editor.stream.bounds.get(editor.bounds()[xti.first]!)?.kind === 0x20) refuse('invalid-object-reference');
	const inside = xti.first === tab;
	const out = new ByteWriter();
	if (inside) out.u8(range ? 0x25 : 0x24);
	else out.u8(range ? 0x3b : 0x3a).u16(ixti);
	out.u16(view.getUint16(3, true));
	if (range) out.u16(view.getUint16(5, true));
	// Always absolute: an object has no cell to be relative to.
	for (const at of range ? [7, 9] : [5]) out.u16(view.getUint16(at, true) & 0xff);
	return out.done();
}
/** `ObjFmla` around tokens; no tokens make an empty one. */
export function objectFormula(rgce: Uint8Array | undefined): Uint8Array {
	if (!rgce) return new ByteWriter().u16(0).done();
	const size = 6 + rgce.length;
	const out = new ByteWriter().u16(size + (size & 1)).u16(rgce.length).u32(0).bytes(rgce);
	if (size & 1) out.u8(0);
	return out.done();
}

/** Point a macro part at the name of a macro. */
export function setMacro(editor: XlsWorkbookEditor, parts: ObjectParts, macro: string | null): void {
	if (macro === null) {
		parts.set(FT.macro, undefined);
		return;
	}
	if (typeof macro !== 'string' || macro.length > 255 || !/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(macro)) refuse('invalid-macro-name');
	const rgce = new ByteWriter().u8(0x23).u32(editor.references.macroName(macro)).done();
	parts.set(FT.macro, objectFormula(rgce).subarray(2));
}
