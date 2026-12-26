/**
 * Code page text for VBA projects. [MS-OVBA] stores module source, the
 * PROJECT stream and the MBCS halves of dir records in the project code
 * page (PROJECTCODEPAGE). Decoding uses `TextDecoder` with a Windows-1252
 * fallback for unknown pages; encoding inverts the same
 * decoder (single-byte pages directly, double-byte pages from a lazily built
 * table), so a decoded string encodes back to the same bytes. Single-byte
 * pages that `TextDecoder` lacks, such as 850 and those of old Macs, come
 * from tables; Mac pages for East Asian text use their Windows relatives.
 *
 * @module vba-codepage
 */

import { decodeCp1252, encodeCp1252 } from './ole-document-doc-cp1252.js';
import { johabDecoder } from './vba-codepage-johab.js';
import { CODE_PAGE_TABLES } from './vba-codepage-tables.js';
import { VbaError } from './vba-limits.js';

const LABELS: Readonly<Record<number, string>> = {
	866: 'ibm866',
	874: 'windows-874',
	932: 'shift_jis',
	936: 'gbk',
	949: 'euc-kr',
	950: 'big5',
	1250: 'windows-1250',
	1251: 'windows-1251',
	1252: 'windows-1252',
	1253: 'windows-1253',
	1254: 'windows-1254',
	1255: 'windows-1255',
	1256: 'windows-1256',
	1257: 'windows-1257',
	1258: 'windows-1258',
	10000: 'macintosh',
	10001: 'shift_jis',
	10002: 'big5',
	10003: 'euc-kr',
	10007: 'x-mac-cyrillic',
	10008: 'gbk',
	20127: 'windows-1252',
	20866: 'koi8-r',
	20932: 'euc-jp',
	21866: 'koi8-u',
	28591: 'windows-1252',
	28592: 'iso-8859-2',
	28595: 'iso-8859-5',
	28597: 'iso-8859-7',
	28605: 'iso-8859-15',
	54936: 'gb18030',
	65001: 'utf-8',
};
const JOHAB = 1361;
const DOUBLE_BYTE = new Set([932, 936, 949, 950, JOHAB, 10001, 10002, 10003, 10008, 20932, 54936]);
const GB18030 = 54936;

interface PageDecoder {
	decode(bytes: Uint8Array): string;
}

/** A single-byte page whose upper half is a string of 128 characters. */
const tableDecoder = (upper: string): PageDecoder => ({
	decode: bytes => Array.from(bytes, byte => (byte < 0x80 ? String.fromCharCode(byte) : upper[byte - 0x80])).join(''),
});

const decoders = new Map<number, PageDecoder | null>();
function decoderFor(codePage: number): PageDecoder | null {
	if (decoders.has(codePage)) return decoders.get(codePage)!;
	const table = CODE_PAGE_TABLES[codePage];
	let decoder: PageDecoder | null = table ? tableDecoder(table) : codePage === JOHAB ? johabDecoder : null;
	const label = LABELS[codePage];
	if (label) {
		try {
			// ignoreBOM keeps a leading U+FEFF as text, so it is written back.
			decoder = new TextDecoder(label, { ignoreBOM: true });
		} catch {
			decoder = null;
		}
	}
	decoders.set(codePage, decoder);
	return decoder;
}

/** True when `codePage` is known rather than read as Windows-1252. */
export function isVbaCodePageSupported(codePage: number): boolean {
	return codePage === 1252 || decoderFor(codePage) !== null;
}

/** Decode code page bytes; unsupported pages fall back to Windows-1252. */
export function decodeVbaText(bytes: Uint8Array, codePage: number): string {
	if (!bytes.length) return '';
	const decoder = codePage === 1252 ? null : decoderFor(codePage);
	return decoder ? decoder.decode(bytes) : decodeCp1252(bytes);
}

/** GB18030 maps U+10000-U+10FFFF linearly onto four-byte sequences from 0x90308130. */
function gb18030Supplementary(char: string): number[] | undefined {
	const codePoint = char.codePointAt(0)!;
	if (codePoint < 0x10000) return undefined;
	let linear = codePoint - 0x10000 + 189000;
	const b4 = (linear % 10) + 0x30;
	linear = Math.floor(linear / 10);
	const b3 = (linear % 126) + 0x81;
	linear = Math.floor(linear / 126);
	return [Math.floor(linear / 10) + 0x81, (linear % 10) + 0x30, b3, b4];
}

const encoders = new Map<number, Map<string, number[]>>();
/** Character -> bytes for a code page, built by inverting its decoder. */
function encoderTable(codePage: number, decoder: PageDecoder): Map<string, number[]> {
	const cached = encoders.get(codePage);
	if (cached) return cached;
	const table = new Map<string, number[]>();
	const add = (text: string, bytes: number[]) => {
		if (text.length && !text.includes('\ufffd') && [...text].length === 1 && !table.has(text)) table.set(text, bytes);
	};
	for (let byte = 0; byte < 0x100; byte++) add(decoder.decode(Uint8Array.of(byte)), [byte]);
	if (DOUBLE_BYTE.has(codePage)) {
		for (let lead = 0x81; lead < 0xff; lead++) {
			for (let trail = codePage === JOHAB ? 0x31 : 0x40; trail < 0xff; trail++) add(decoder.decode(Uint8Array.of(lead, trail)), [lead, trail]);
		}
	}
	if (codePage === GB18030) {
		// Four-byte sequences 0x81308130-0x8439FE39 cover the rest of the BMP.
		for (let b1 = 0x81; b1 <= 0x84; b1++)
			for (let b2 = 0x30; b2 <= 0x39; b2++)
				for (let b3 = 0x81; b3 <= 0xfe; b3++)
					for (let b4 = 0x30; b4 <= 0x39; b4++) add(decoder.decode(Uint8Array.of(b1, b2, b3, b4)), [b1, b2, b3, b4]);
	}
	encoders.set(codePage, table);
	return table;
}

/**
 * Encode text in a code page. Characters the page cannot represent throw
 * `VbaError('unencodable-text')`, or become `?` when `lossy` is set (the
 * MBCS twins of dir records that also carry a Unicode copy).
 */
export function encodeVbaText(text: string, codePage: number, lossy = false): Uint8Array {
	if (!text.length) return new Uint8Array();
	if (codePage === 65001) return new TextEncoder().encode(text);
	const decoder = codePage === 1252 ? null : decoderFor(codePage);
	if (!decoder) {
		const direct = encodeCp1252(text);
		if (direct) return direct;
		if (!lossy) throw new VbaError('unencodable-text', `Text cannot be encoded in code page ${codePage}`);
		return Uint8Array.from([...text], char => encodeCp1252(char)?.[0] ?? 0x3f);
	}
	const table = encoderTable(codePage, decoder);
	const out: number[] = [];
	for (const char of text) {
		const bytes = table.get(char) ?? (codePage === GB18030 ? gb18030Supplementary(char) : undefined);
		if (bytes) out.push(...bytes);
		else if (lossy) out.push(0x3f);
		else throw new VbaError('unencodable-text', `Character U+${char.codePointAt(0)!.toString(16).toUpperCase()} cannot be encoded in code page ${codePage}`);
	}
	return Uint8Array.from(out);
}
