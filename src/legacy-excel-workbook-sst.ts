/**
 * The BIFF8 shared string table (`SST`) with its `CONTINUE` records stitched.
 *
 * Each entry is an `XLUnicodeRichExtendedString`: `cch:u16`, flags
 * (`fHighByte`, `fExtSt`, `fRichSt`), optional run count and phonetic block
 * size, the characters, then the formatting runs and phonetic data. A string split across a `CONTINUE` boundary restarts with a one-byte
 * high-byte flag that can switch between compressed and UTF-16 characters.
 *
 * @module legacy-excel-workbook-sst
 */
import { readPhonetic, type XlsPhonetic } from './legacy-excel-phonetic.js';
import { SegmentReader, type XlsRecord } from './legacy-excel-workbook-records.js';
import type { XlsTextRun } from './legacy-excel-workbook-types.js';

/** `FormatRun` entries. Font index 4 does not exist in BIFF, so later indices shift down. */
export function readTextRuns(reader: SegmentReader, count: number): XlsTextRun[] {
	const runs: XlsTextRun[] = [];
	for (let i = 0; i < count && !reader.done; i++) {
		const start = reader.u16();
		const font = reader.u16();
		runs.push({ start, font: font >= 4 ? font - 1 : font });
	}
	return runs;
}

/** Guides of the longest text, one for each character. */
const MAX_PHONETIC = 14 + 32767 * 8;

/** Decode every string of an `SST` record and its continuations; runs and guides are added by index. */
export function parseSharedStrings(
	record: XlsRecord,
	rich?: Map<number, XlsTextRun[]>,
	phonetics?: Map<number, XlsPhonetic>,
): string[] {
	const reader = SegmentReader.of(record);
	reader.u32(); // cstTotal: references in the workbook
	const unique = reader.u32();
	const strings: string[] = [];
	// Some writers leave cstUnique at 0; read to the end of the record in that case.
	while ((unique === 0 || strings.length < unique) && !reader.done) {
		const count = reader.u16();
		const flags = reader.u8();
		const runs = flags & 0x08 ? reader.u16() : 0;
		const extSize = flags & 0x04 ? reader.u32() : 0;
		strings.push(reader.continuedChars(count, (flags & 1) !== 0));
		if (runs && rich) rich.set(strings.length - 1, readTextRuns(reader, runs));
		else reader.skip(runs * 4);
		if (extSize > 0 && extSize <= MAX_PHONETIC && phonetics) {
			const data = new Uint8Array(extSize);
			for (let i = 0; i < extSize && !reader.done; i++) data[i] = reader.u8();
			const guides = readPhonetic(data, count);
			if (guides) phonetics.set(strings.length - 1, guides);
		} else reader.skip(extSize);
	}
	return strings;
}
