/**
 * Sheet settings of Excel 5.0/95 whose records differ in BIFF8: page breaks, headers,
 * printer settings, sorting, filters, scenarios and consolidation.
 *
 * @module legacy-excel-biff5-settings
 */
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';

const words = (...values: number[]): Uint8Array =>
	values.reduce((out, value) => out.u16(value), new ByteWriter()).done();

/** Text with a character count and Unicode characters; `count` false leaves the count out. */
function unicode(out: ByteWriter, value: string, count = true): ByteWriter {
	if (count) out.u16(value.length);
	return out.u8(1).chars(value, true);
}

/** `DEVMODE` with Windows' Unicode device and form names. */
function printer(data: Uint8Array, decoder: TextDecoder): Uint8Array | undefined {
	const HEAD = 2;
	if (data.length < HEAD + 40) return undefined;
	const view = viewOf(data);
	const size = view.getUint16(HEAD + 36, true);
	const form = HEAD + 70;
	const hasForm = size >= 102;
	if (view.getUint16(0, true) || size < 40 || data.length < HEAD + size) return undefined;
	const name = (at: number): Uint8Array => {
		const bytes = data.subarray(at, at + 32);
		const end = bytes.indexOf(0);
		const text = decoder.decode(end < 0 ? bytes : bytes.subarray(0, end)).slice(0, 31);
		return new ByteWriter().chars(text.padEnd(32, '\0'), true).done();
	};
	const out = new ByteWriter().u16(0).bytes(name(HEAD));
	out.bytes(data.subarray(HEAD + 32, HEAD + 36)).u16(size + (hasForm ? 64 : 32));
	if (hasForm) out.bytes(data.subarray(HEAD + 38, form)).bytes(name(form)).bytes(data.subarray(form + 32));
	else out.bytes(data.subarray(HEAD + 38));
	return out.done();
}

/** `AUTOFILTER`: the texts of its two conditions follow it. */
function filter(data: Uint8Array, decoder: TextDecoder): Uint8Array {
	if (data.length < 24) refuse('malformed-records');
	const out = new ByteWriter().bytes(data.subarray(0, 24));
	let at = 24;
	for (const condition of [4, 14]) {
		if (data[condition] !== 0x06) continue;
		const count = data[condition + 6]!;
		if (at + count > data.length) refuse('malformed-records');
		const value = decoder.decode(data.subarray(at, at + count));
		unicode(out, value, false);
		at += count;
	}
	return out.done();
}

function scenario(data: Uint8Array, decoder: TextDecoder): Uint8Array {
	let at = 7;
	const take = (count: number): string => {
		if (at + count > data.length) refuse('malformed-records');
		at += count;
		return decoder.decode(data.subarray(at - count, at));
	};
	const field = (): string => take(data[at++] ?? refuse('malformed-records'));
	if (data.length < 7) refuse('malformed-records');
	const cells = viewOf(data).getUint16(0, true);
	const name = take(data[4]!);
	const user = data[6] ? field() : '';
	const comment = data[5] ? field() : '';
	if (at + cells * 4 > data.length) refuse('malformed-records');
	const out = new ByteWriter().bytes(data.subarray(0, 4)).u8(name.length).u8(comment.length).u8(user.length);
	unicode(out, name, false);
	if (user) unicode(out, user);
	if (comment) unicode(out, comment);
	out.bytes(data.subarray(at, at + cells * 4));
	at += cells * 4;
	for (let i = 0; i < cells; i++) unicode(out, field());
	// Two unused bytes for every cell.
	if (data.length - at !== cells * 2) refuse('malformed-records');
	return out.bytes(data.subarray(at)).done();
}

function scenarios(data: Uint8Array): Uint8Array {
	const view = data.length < 8 ? refuse('malformed-records') : viewOf(data);
	const count = view.getUint16(6, true);
	if (data.length < 8 + count * 6) refuse('malformed-records');
	const out = new ByteWriter().bytes(data.subarray(0, 8));
	for (let i = 0; i < count; i++) {
		const at = 8 + i * 6;
		out.bytes(data.subarray(at, at + 4)).u16(data[at + 4]!).u16(data[at + 5]!);
	}
	return out.done();
}

/** `DCONREF` and `DCONNAME`: a range or name, then its sheet or file. */
function consolidated(op: number, data: Uint8Array, decoder: TextDecoder): Uint8Array {
	let at = op === 0x0051 ? 6 : 0;
	const out = new ByteWriter().bytes(data.subarray(0, at));
	for (let left = op === 0x0051 ? 1 : 2; left > 0; left--) {
		const count = data[at++] ?? 0;
		if (at + count > data.length) refuse('malformed-records');
		const value = decoder.decode(data.subarray(at, at + count));
		at += count;
		if (value) unicode(out, value);
		else out.u16(0);
	}
	return out.done();
}

/** `SORT`: the options are followed by the names of up to three keys. */
function sort(data: Uint8Array, decoder: TextDecoder): Uint8Array {
	const out = new ByteWriter().bytes(data.subarray(0, 2));
	const texts: string[] = [];
	let at = 5;
	for (const count of data.subarray(2, 5)) {
		if (at + count > data.length) refuse('malformed-records');
		texts.push(decoder.decode(data.subarray(at, at + count)));
		at += count;
	}
	if (data.length < 5) refuse('malformed-records');
	for (const text of texts) out.u8(text.length);
	for (const text of texts) if (text) unicode(out, text, false);
	return out.u8(0).done();
}

/** A record in BIFF8 layout, or undefined when it holds nothing. */
export function convertSettings(op: number, data: Uint8Array, decoder: TextDecoder): Uint8Array | undefined {
	const view = viewOf(data);
	switch (op) {
		case 0x0014:
		case 0x0015: {
			// A header or footer: text in the file's code page after its length.
			const value = data.length ? decoder.decode(data.subarray(1, 1 + data[0]!)) : '';
			return value ? unicode(new ByteWriter(), value).done() : new Uint8Array();
		}
		case 0x001a:
		case 0x001b: {
			// Page breaks gain the columns or rows they span.
			const count = data.length < 2 ? 0 : view.getUint16(0, true);
			if (!count || data.length < 2 + count * 2) return undefined;
			const out = new ByteWriter().u16(count);
			for (let i = 0; i < count; i++)
				out
					.u16(view.getUint16(2 + i * 2, true))
					.u16(0)
					.u16(op === 0x001b ? 255 : 65535);
			return out.done();
		}
		case 0x004d:
			return printer(data, decoder);
		case 0x0051:
		case 0x0052:
			return consolidated(op, data, decoder);
		case 0x01b5:
			// No sample of a built-in name in this form is known.
			return refuse('consolidation-not-convertible');
		case 0x0090:
			return sort(data, decoder);
		case 0x009e:
			return filter(data, decoder);
		case 0x00ae:
			return scenarios(data);
		case 0x00af:
			return scenario(data, decoder);
		case 0x023e:
			if (data.length < 6) return undefined;
			// The grid colour becomes the automatic one; zoom levels come from SCL.
			return new ByteWriter().bytes(data.subarray(0, 6)).bytes(words(0x0040, 0, 0, 0, 0, 0)).done();
		default:
			return data;
	}
}
