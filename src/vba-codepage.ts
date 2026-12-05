/**
 * Code page text for VBA projects. [MS-OVBA] stores module source, the
 * PROJECT stream and the MBCS halves of dir records in the project code
 * page (PROJECTCODEPAGE). Decoding uses `TextDecoder` with a Windows-1252
 * fallback when the runtime lacks the encoding; encoding inverts the same
 * decoder (single-byte pages directly, double-byte pages from a lazily built
 * table), so a decoded string encodes back to the same bytes.
 *
 * @module vba-codepage
 */

import { decodeCp1252, encodeCp1252 } from './ole-document-doc-cp1252.js';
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
	10007: 'x-mac-cyrillic',
	20127: 'windows-1252',
	20866: 'koi8-r',
	21866: 'koi8-u',
	28591: 'windows-1252',
	28592: 'iso-8859-2',
	28595: 'iso-8859-5',
	28597: 'iso-8859-7',
	28605: 'iso-8859-15',
	54936: 'gb18030',
	65001: 'utf-8',
};
const DOUBLE_BYTE = new Set([932, 936, 949, 950]);

const decoders = new Map<number, TextDecoder | null>();
function decoderFor(codePage: number): TextDecoder | null {
	if (decoders.has(codePage)) return decoders.get(codePage)!;
	let decoder: TextDecoder | null = null;
	const label = LABELS[codePage];
	if (label) {
		try {
			decoder = new TextDecoder(label);
		} catch {
			decoder = null;
		}
	}
	decoders.set(codePage, decoder);
	return decoder;
}

/** True when `codePage` decodes through the runtime rather than the Windows-1252 fallback. */
export function isVbaCodePageSupported(codePage: number): boolean {
	return codePage === 1252 || decoderFor(codePage) !== null;
}

/** Decode code page bytes; unsupported pages fall back to Windows-1252. */
export function decodeVbaText(bytes: Uint8Array, codePage: number): string {
	if (!bytes.length) return '';
	const decoder = codePage === 1252 ? null : decoderFor(codePage);
	return decoder ? decoder.decode(bytes) : decodeCp1252(bytes);
}

const encoders = new Map<number, Map<string, number[]>>();
/** Character -> bytes for a code page, built by inverting its decoder. */
function encoderTable(codePage: number, decoder: TextDecoder): Map<string, number[]> {
	const cached = encoders.get(codePage);
	if (cached) return cached;
	const table = new Map<string, number[]>();
	const add = (text: string, bytes: number[]) => {
		if (text.length && !text.includes('�') && [...text].length === 1 && !table.has(text)) table.set(text, bytes);
	};
	for (let byte = 0; byte < 0x100; byte++) add(decoder.decode(Uint8Array.of(byte)), [byte]);
	if (DOUBLE_BYTE.has(codePage)) {
		for (let lead = 0x81; lead < 0xff; lead++) {
			for (let trail = 0x40; trail < 0xff; trail++) add(decoder.decode(Uint8Array.of(lead, trail)), [lead, trail]);
		}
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
		const bytes = table.get(char);
		if (bytes) out.push(...bytes);
		else if (lossy) out.push(0x3f);
		else throw new VbaError('unencodable-text', `Character U+${char.codePointAt(0)!.toString(16).toUpperCase()} cannot be encoded in code page ${codePage}`);
	}
	return Uint8Array.from(out);
}
