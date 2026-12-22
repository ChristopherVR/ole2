/**
 * The parts of an `OBJ` record (MS-XLS 2.4.181) and the formulas in them and in
 * `TXO`: linked cells, list ranges, macros and the source of a picture. Each such
 * formula is a single token behind a length of its own.
 *
 * @module legacy-excel-object-record
 */
import { viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** Record types inside `OBJ`. */
export const FT = {
	macro: 0x04,
	groupMarker: 0x06,
	pictureFormat: 0x07,
	pictureFlags: 0x08,
	pictureFormula: 0x09,
	checkBox: 0x0a,
	radioButton: 0x0b,
	scroll: 0x0c,
	note: 0x0d,
	scrollLink: 0x0e,
	groupBox: 0x0f,
	edit: 0x10,
	radioData: 0x11,
	checkData: 0x12,
	list: 0x13,
	checkLink: 0x14,
	common: 0x15,
} as const;

export interface ObjectPart {
	ft: number;
	/** Position of the part's header in the record. */
	at: number;
	/** Position after the part. */
	end: number;
	/** What follows the four byte header. */
	data: Uint8Array;
}

export type ObjectFormulaRole = 'macro' | 'picture' | 'link' | 'list' | 'text';

/** Token bytes of one formula. */
export interface ObjectFormula {
	role: ObjectFormulaRole;
	start: number;
	length: number;
}

/** The parts of an `OBJ`; undefined when the record does not have the known layout. */
export function objectParts(data: Uint8Array): ObjectPart[] | undefined {
	const out: ObjectPart[] = [];
	const view = viewOf(data);
	for (let at = 0; at + 4 <= data.length; ) {
		const ft = view.getUint16(at, true);
		if (ft === 0) return out;
		if (ft > FT.common || ft === 1 || ft === 2 || ft === 3 || ft === 5) return undefined;
		// The size of a list does not count everything it holds; it ends the record.
		const end = ft === FT.list ? data.length : at + 4 + view.getUint16(at + 2, true);
		if (end > data.length) return undefined;
		out.push({ ft, at, end, data: data.subarray(at + 4, end) });
		at = end;
	}
	return out;
}

export const objectPart = (data: Uint8Array, ft: number): ObjectPart | undefined =>
	objectParts(data)?.find((part) => part.ft === ft);

/** An `ObjFmla` at a position: its tokens, if any, and where it ends. */
function formulaAt(
	view: DataView,
	at: number,
	limit: number,
	role: ObjectFormulaRole,
): { formula?: ObjectFormula; end: number } | undefined {
	if (at + 2 > limit) return undefined;
	const size = view.getUint16(at, true);
	const end = at + 2 + size;
	if (end > limit) return undefined;
	if (!size) return { end };
	if (size < 6) return undefined;
	const length = view.getUint16(at + 2, true) & 0x7fff;
	if (8 + length > size + 2) return undefined;
	return length ? { formula: { role, start: at + 8, length }, end } : { end };
}

/** End of the embedded class information behind the formula of a picture. */
export interface PictureSource {
	formula?: ObjectFormula;
	/** Class of an embedded object, such as `Excel.Sheet.8`. */
	className?: string;
	/** Position of the storage number or stream offset, for embedded data. */
	location?: number;
	/** Position of the size of the data in the control stream. */
	size?: number;
	/** Linked cell and list range of an ActiveX control. */
	key?: ObjectFormula[];
}

/** `FtPictFmla`; undefined when it does not have the known layout. */
export function pictureSource(data: Uint8Array): PictureSource | undefined {
	const parts = objectParts(data);
	const part = parts?.find((item) => item.ft === FT.pictureFormula);
	if (!part) return undefined;
	const view = viewOf(data);
	const flags = parts!.find((item) => item.ft === FT.pictureFlags)?.data;
	const bits = flags && flags.length >= 2 ? viewOf(flags).getUint16(0, true) : 0;
	const main = formulaAt(view, part.at + 4, part.end, 'picture');
	if (!main) return undefined;
	const out: PictureSource = main.formula ? { formula: main.formula } : {};
	let at = main.end;
	if (!main.formula || data[main.formula.start] !== 0x02) return out;
	const info = main.formula.start + main.formula.length;
	if (info + 3 <= main.end && data[info] === 3) {
		const count = data[info + 1]!;
		const wide = count > 0 && (data[info + 3]! & 1) !== 0;
		const start = info + 4;
		if (count && start + count * (wide ? 2 : 1) > main.end) return undefined;
		let name = '';
		for (let i = 0; i < count; i++)
			name += String.fromCharCode(wide ? view.getUint16(start + i * 2, true) : data[start + i]!);
		if (name) out.className = name;
	}
	if (at + 4 > part.end) return undefined;
	out.location = at;
	at += 4;
	if (bits & 0x20) {
		if (at + 4 > part.end) return undefined;
		out.size = at;
		at += 4;
	}
	if (bits & 0x10) {
		if (at + 4 > part.end) return undefined;
		at += 4 + view.getUint32(at, true);
		out.key = [];
		for (const role of ['link', 'list'] as const) {
			const next = formulaAt(view, at, part.end, role);
			// Some writers leave out the formulas of a control that has none.
			if (!next) return at >= part.end ? out : undefined;
			if (next.formula) out.key.push(next.formula);
			at = next.end;
		}
	}
	return out;
}

/** Every formula of an `OBJ` or `TXO`; undefined when they cannot be located. */
export function objectFormulas({ op, data }: XlsRec): ObjectFormula[] | undefined {
	const view = viewOf(data);
	if (op === 0x01b6) {
		if (data.length < 18) return [];
		const found = formulaAt(view, 16, data.length, 'text');
		return found && (found.formula ? [found.formula] : []);
	}
	const parts = objectParts(data);
	if (!parts) return undefined;
	const out: ObjectFormula[] = [];
	for (const { ft, at, end } of parts) {
		if (ft === FT.pictureFormula) {
			const source = pictureSource(data);
			if (!source) return undefined;
			if (source.formula) out.push(source.formula);
			out.push(...(source.key ?? []));
			continue;
		}
		const role = ft === FT.macro ? 'macro' : ft === FT.checkLink || ft === FT.scrollLink ? 'link' : undefined;
		// The size of a macro or link is that of its formula.
		if (role) {
			const found = formulaAt(view, at + 2, end, role);
			if (!found) return undefined;
			if (found.formula) out.push(found.formula);
		} else if (ft === FT.list && view.getUint16(at + 2, true)) {
			const found = formulaAt(view, at + 4, end, 'list');
			if (!found) return undefined;
			if (found.formula) out.push(found.formula);
		}
	}
	return out;
}
