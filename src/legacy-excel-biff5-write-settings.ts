/**
 * Sheet and workbook settings of BIFF8 in the form of Excel 5.0/95: styles, headers,
 * page breaks, printer settings, windows, sorting, filters, scenarios and consolidation.
 *
 * @module legacy-excel-biff5-write-settings
 */
import { BIFF5_ROWS } from './legacy-excel-biff5-formulas.js';
import type { Biff5TextEncoder } from './legacy-excel-biff5-text.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const MAX_TEXT = 255;
/** Line styles 8 to 13 have a medium and a thin form that this version draws as dashes or dots. */
const line = (style: number): number => (style < 8 ? style : 3 + (style & 1));

/** Reads the fields of one record; reading past its end stops the conversion. */
class Fields extends ByteReader {
	take(count: number): Uint8Array {
		if (count > this.remaining) refuse('malformed-records');
		this.skip(count);
		return this.bytes.subarray(this.pos - count, this.pos);
	}
	/** Characters after a flags byte; none have no flags. */
	text(count: number): string {
		if (!count) return '';
		const wide = (this.u8() & 1) !== 0;
		if (count * (wide ? 2 : 1) > this.remaining) refuse('malformed-records');
		return this.chars(count, wide);
	}
	/** Text after a 16-bit count. */
	long(): string {
		if (this.remaining < 2) return '';
		const count = this.u16();
		if (!count && this.remaining > 0 && this.bytes[this.pos] === 0) this.skip(1);
		return this.text(count);
	}
}

function counted(out: ByteWriter, text: Biff5TextEncoder, value: string): ByteWriter {
	const bytes = text.encode(value, MAX_TEXT);
	return out.u8(bytes.length).bytes(bytes);
}

/** 20-byte `XF` as a 16-byte one. Shrinking, indents, diagonal lines and free angles have no place there. */
export function biff5Format(data: Uint8Array): { data: Uint8Array; lost: boolean } {
	if (data.length < 20) refuse('malformed-records');
	const view = viewOf(data);
	const rotation = ({ 255: 1, 90: 2, 180: 3 } as Record<number, number>)[data[7]!] ?? 0;
	const [first, second] = [view.getUint32(10, true), view.getUint32(14, true)];
	const at = (value: number, shift: number, mask: number): number => (value >>> shift) & mask;
	const [left, right, top, bottom] = [0, 4, 8, 12].map((shift) => line(at(first, shift, 15))) as [number, number, number, number];
	const out = new ByteWriter()
		.bytes(data.subarray(0, 6))
		.u8(data[6]! & 0x7f)
		.u8((data[9]! & 0xfc) | rotation)
		.u16(view.getUint16(18, true) & 0x7fff)
		.u16(at(second, 26, 63) | (bottom << 6) | (at(second, 7, 127) << 9))
		.u16(top | (left << 3) | (right << 6) | (at(second, 0, 127) << 9))
		.u16(at(first, 16, 127) | (at(first, 23, 127) << 7))
		.done();
	const angled = data[7] !== 0 && !rotation;
	return { data: out, lost: angled || (data[8]! & 0x1f) !== 0 || (at(second, 21, 15) !== 0 && at(first, 30, 3) !== 0) };
}

export function biff5Font(data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const head = r.take(14);
	return counted(new ByteWriter().bytes(head), text, r.text(r.u8())).done();
}

/** `FORMAT`; a code that does not fit becomes the general one. */
export function biff5NumberFormat(data: Uint8Array, text: Biff5TextEncoder): { data: Uint8Array; lost: boolean } {
	const r = new Fields(data);
	const id = r.u16();
	const code = r.long();
	const lost = code.length > MAX_TEXT;
	return { data: counted(new ByteWriter().u16(id), text, lost ? 'General' : code).done(), lost };
}

/** Built-in styles that this version does not have, by number. */
const NEW_STYLES: Readonly<Record<number, string>> = { 8: 'Hyperlink', 9: 'Followed Hyperlink' };

export function biff5Style(data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const xf = r.u16();
	if (!(xf & 0x8000)) return counted(new ByteWriter().u16(xf), text, r.long()).done();
	const name = NEW_STYLES[data[2] ?? 0];
	return name ? counted(new ByteWriter().u16(xf & 0x0fff), text, name).done() : data.slice(0, 4);
}

/** `DEVMODE` with the device and form names in the code page of the file. */
function printer(data: Uint8Array, text: Biff5TextEncoder): Uint8Array | undefined {
	const HEAD = 2;
	if (data.length < HEAD + 72) return undefined;
	const view = viewOf(data);
	const size = view.getUint16(HEAD + 68, true);
	const form = HEAD + 102;
	const hasForm = size >= 166;
	if (view.getUint16(0, true) || size < 72 || (!hasForm && size > 102) || data.length < HEAD + size) return undefined;
	const name = (at: number): Uint8Array => {
		const own = new ByteReader(data, at).utf16(32);
		const out = new Uint8Array(32);
		out.set(text.encode(own, 31));
		return out;
	};
	const out = new ByteWriter().u16(0).bytes(name(HEAD));
	out.bytes(data.subarray(HEAD + 64, HEAD + 68)).u16(size - (hasForm ? 64 : 32));
	if (hasForm) out.bytes(data.subarray(HEAD + 70, form)).bytes(name(form)).bytes(data.subarray(form + 64));
	else out.bytes(data.subarray(HEAD + 70));
	return out.done();
}

function filter(data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const head = new Uint8Array(r.take(24));
	const out = new ByteWriter();
	for (const condition of [4, 14]) {
		if (head[condition] !== 0x06) continue;
		const value = text.encode(r.text(head[condition + 6]!), MAX_TEXT);
		head[condition + 6] = value.length;
		out.bytes(value);
	}
	return new ByteWriter().bytes(head).bytes(out.done()).done();
}

function scenario(data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const head = r.take(4);
	const [nameSize, commentSize, userSize] = [...r.take(3)] as [number, number, number];
	const cells = viewOf(head).getUint16(0, true);
	const name = text.encode(r.text(nameSize), MAX_TEXT);
	const user = text.encode(userSize ? r.long() : '', MAX_TEXT);
	const comment = text.encode(commentSize ? r.long() : '', MAX_TEXT);
	const out = new ByteWriter().bytes(head).u8(name.length).u8(comment.length).u8(user.length).bytes(name);
	if (user.length) out.u8(user.length).bytes(user);
	if (comment.length) out.u8(comment.length).bytes(comment);
	const refs = r.take(cells * 4);
	for (let i = 0; i < cells; i++) if (viewOf(refs).getUint16(i * 4, true) >= BIFF5_ROWS) refuse('row-limit');
	out.bytes(refs);
	for (let i = 0; i < cells; i++) counted(out, text, r.long());
	return out.bytes(new Uint8Array(cells * 2)).done();
}

function scenarios(data: Uint8Array): Uint8Array {
	const r = new Fields(data);
	const head = r.take(8);
	const out = new ByteWriter().bytes(head);
	for (let left = viewOf(head).getUint16(6, true); left > 0; left--) {
		const range = r.take(8);
		if (viewOf(range).getUint16(2, true) >= BIFF5_ROWS) refuse('row-limit');
		out.bytes(range.subarray(0, 4)).u8(range[4]!).u8(range[6]!);
	}
	return out.done();
}

/** `DCONREF` and `DCONNAME`, of a consolidation or of the source of a pivot table. */
export function biff5Consolidated(op: number, data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const out = new ByteWriter();
	/** A sheet of this workbook follows the character 2. */
	const place = (): string => {
		const value = r.long();
		return value.startsWith('\u0002') ? `\u0002${text.renamed.get(value.slice(1)) ?? value.slice(1)}` : value;
	};
	if (op === 0x0051) {
		const range = r.take(6);
		if (viewOf(range).getUint16(2, true) >= BIFF5_ROWS) refuse('row-limit');
		return counted(out.bytes(range), text, place()).done();
	}
	counted(out, text, r.long());
	return counted(out, text, place()).done();
}

function sort(data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const r = new Fields(data);
	const options = r.take(2);
	const keys = [...r.take(3)].map((count) => text.encode(r.text(count), MAX_TEXT));
	const out = new ByteWriter().bytes(options);
	for (const key of keys) out.u8(key.length);
	for (const key of keys) out.bytes(key);
	// Excel does not open the file without this unused byte.
	return out.u8(0).done();
}

/** Page breaks without the columns or rows they span. */
function breaks(data: Uint8Array, limit: number): Uint8Array | undefined {
	const r = new Fields(data);
	const list: number[] = [];
	for (let left = r.u16(); left > 0; left--) {
		const at = viewOf(r.take(6)).getUint16(0, true);
		if (at < limit) list.push(at);
	}
	if (!list.length) return undefined;
	return list.reduce((out, at) => out.u16(at), new ByteWriter().u16(list.length)).done();
}

/** `WINDOW2` with the colour of the grid instead of its index. */
function view(data: Uint8Array, palette: readonly string[]): Uint8Array {
	const r = new Fields(data);
	const flags = r.u16();
	const top = Math.min(r.u16(), BIFF5_ROWS - 1);
	const out = new ByteWriter().u16(flags & 0x07ff).u16(top).u16(r.u16());
	const color = flags & 0x20 ? undefined : palette[r.u16()];
	for (const i of [0, 2, 4]) out.u8(color ? parseInt(color.slice(i, i + 2), 16) : 0);
	return out.u8(0).done();
}

function selection(data: Uint8Array): Uint8Array {
	const r = new Fields(data);
	const pane = r.u8();
	const row = Math.min(r.u16(), BIFF5_ROWS - 1);
	const out = new ByteWriter().u8(pane).u16(row).bytes(r.take(4));
	const areas: Uint8Array[] = [];
	for (let left = r.u16(); left > 0; left--) {
		const area = new Uint8Array(r.take(6));
		const fields = viewOf(area);
		if (fields.getUint16(0, true) >= BIFF5_ROWS) area.set([(BIFF5_ROWS - 1) & 0xff, (BIFF5_ROWS - 1) >> 8]);
		if (fields.getUint16(2, true) >= BIFF5_ROWS) area.set([(BIFF5_ROWS - 1) & 0xff, (BIFF5_ROWS - 1) >> 8], 2);
		areas.push(area);
	}
	return areas.reduce((all, area) => all.bytes(area), out.u16(areas.length)).done();
}

/** A record in the older layout, or undefined when nothing of it is left. */
export function biff5Settings(op: number, data: Uint8Array, text: Biff5TextEncoder, palette: readonly string[]): Uint8Array | undefined {
	switch (op) {
		case 0x0014:
		case 0x0015: {
			const value = new Fields(data).long();
			return value ? counted(new ByteWriter(), text, value).done() : new Uint8Array();
		}
		case 0x001a:
			return breaks(data, 256);
		case 0x001b:
			return breaks(data, BIFF5_ROWS);
		case 0x001d:
			return selection(data);
		case 0x004d:
			return printer(data, text);
		case 0x0051:
		case 0x0052:
			return biff5Consolidated(op, data, text);
		case 0x007d:
			return new ByteWriter().bytes(data.subarray(0, 10)).u16(0).done();
		case 0x0090:
			return sort(data, text);
		case 0x009e:
			return filter(data, text);
		case 0x00ae:
			return scenarios(data);
		case 0x00af:
			return scenario(data, text);
		case 0x0200: {
			const r = new Fields(data);
			const [first, last] = [r.u32(), r.u32()].map((row) => Math.min(row, BIFF5_ROWS)) as [number, number];
			return new ByteWriter().u16(first).u16(last).bytes(r.take(4)).u16(0).done();
		}
		case 0x023e:
			return view(data, palette);
		default:
			return data;
	}
}
