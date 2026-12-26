/**
 * Record streams of Excel 2, 3 and 4 (BIFF2 to BIFF4). Most of these files have no
 * compound file around them, so the first record and the chain of records behind it decide
 * whether bytes are such a file.
 *
 * @module legacy-excel-old-records
 */
import { XlsReadError } from './legacy-excel-workbook-types.js';
import { OLE_MAGIC } from './ole2-parser-types.js';

export type OldVersion = 2 | 3 | 4;

/** Kinds of substreams in the `BOF` of these versions. */
export const OLD_KIND = { sheet: 0x10, chart: 0x20, macro: 0x40, workspace: 0x100 } as const;

const EOF = 0x000a;
const CONTINUE = 0x003c;
const SHEETHDR = 0x008f;
/** Version by the number of the `BOF` record; 0x0809 has it in its data, as some other programs write it. */
const BOFS: Readonly<Record<number, OldVersion>> = { 0x0009: 2, 0x0209: 3, 0x0409: 4 };
const VERSIONS: Readonly<Record<number, OldVersion>> = { 0x02: 2, 0x03: 3, 0x04: 4 };
/** Longest record that a reader of these versions accepts, with room for other writers. */
const MAX_RECORD = 8224;

export interface OldRecord {
	op: number;
	/** The data of the record and of the `CONTINUE` records behind it. */
	data: Uint8Array;
}

/** One sheet, macro sheet or chart, or the globals of an Excel 4 workbook. */
export interface OldPart {
	kind: number;
	/** The name in an Excel 4 workbook, in the code page of the file. */
	name?: Uint8Array;
	/** Records between `BOF` and `EOF`, without those of charts on the sheet. */
	records: OldRecord[];
	/** Charts in the sheet follow these `OBJ` records. */
	charts: Set<OldRecord>;
}

export interface OldFile {
	version: OldVersion;
	/** Present in an Excel 4 workbook. */
	globals?: OldPart;
	sheets: OldPart[];
}

const u16 = (bytes: Uint8Array, at: number): number => (bytes[at] ?? 0) | ((bytes[at + 1] ?? 0) << 8);

const isBof = (op: number): boolean => BOFS[op] !== undefined || op === 0x0809;

/** Version and kind from the first record, or undefined for anything but an Excel 2 to 4 stream. */
export function oldBiffHeader(bytes: Uint8Array): { version: OldVersion; kind: number } | undefined {
	const [op, length] = [u16(bytes, 0), u16(bytes, 2)];
	const version = BOFS[op] ?? (op === 0x0809 ? VERSIONS[u16(bytes, 4) >>> 8] : undefined);
	if (!version || length < 4 || length > 16 || bytes.length < 4 + length) return undefined;
	const kind = u16(bytes, 6);
	const known = kind === OLD_KIND.workspace ? version > 2 : [0x10, 0x20, 0x40].includes(kind);
	return known ? { version, kind } : undefined;
}

/** Whether bytes are a file of Excel 2 to 4 without a compound file around it. */
export function isBareOldWorkbook(bytes: Uint8Array): boolean {
	return !OLE_MAGIC.every((value, index) => bytes[index] === value) && oldBiffHeader(bytes) !== undefined;
}

const corrupt = (message: string): never => {
	throw new XlsReadError('corrupt', message);
};

/** The records of a file by sheet. Throws `XlsReadError` when the chain of records is broken. */
export function readOldFile(bytes: Uint8Array): OldFile {
	const header = oldBiffHeader(bytes);
	if (!header) return corrupt('Not a workbook of Excel 2, 3 or 4.');
	const file: OldFile = { version: header.version, sheets: [] };
	const open: OldPart[] = [];
	/** Records of a chart on a sheet are not kept. */
	const skip: OldPart = { kind: OLD_KIND.chart, records: [], charts: new Set() };
	let last: OldRecord | undefined;
	let title: Uint8Array | undefined;
	let at = 0;
	do {
		const [op, length] = [u16(bytes, at), u16(bytes, at + 2)];
		if (at + 4 + length > bytes.length || length > MAX_RECORD)
			return corrupt('The records of the workbook end early.');
		const data = bytes.subarray(at + 4, at + 4 + length);
		at += 4 + length;
		const part = open.at(-1);
		if (isBof(op)) {
			const kind = u16(data, 2);
			const next: OldPart = { kind, records: [], charts: new Set() };
			if (!part && kind === OLD_KIND.workspace) file.globals = next;
			else if (!part || (part === file.globals && title)) {
				if (kind === OLD_KIND.workspace) return corrupt('A sheet of the workbook has an unknown type.');
				file.sheets.push(next);
				if (title) next.name = title;
				title = undefined;
			} else {
				if (last?.op === 0x005d) part.charts.add(last);
				open.push(skip);
				if (open.length > 8) return corrupt('Too many nested parts in the workbook.');
				last = undefined;
				continue;
			}
			open.push(next);
			last = undefined;
		} else if (op === EOF) {
			open.pop();
			last = undefined;
		} else if (part === skip) continue;
		else if (op === SHEETHDR && part === file.globals) title = data.subarray(5, 5 + (data[4] ?? 0));
		else if (op === CONTINUE && last) {
			const joined = new Uint8Array(last.data.length + length);
			joined.set(last.data);
			joined.set(data, last.data.length);
			last.data = joined;
		} else part!.records.push((last = { op, data }));
	} while (open.length);
	if (!file.sheets.length) {
		// Workspaces of Excel 3 only list the files that were open.
		throw new XlsReadError('unsupported-version', 'The file is a workspace that only lists other files.');
	}
	return file;
}
