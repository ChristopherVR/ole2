/**
 * Rewrites an Excel 5.0/95 (BIFF5/7) workbook as an Excel 97-2003 one, which can be
 * edited. Cells, formulas, formatting, layout, names and notes are converted. What has
 * no conversion is left out and reported.
 *
 * @module legacy-excel-biff5-upgrade
 */
import { biff5Decoder, UNDECODED_TOKEN, upgradeBiff5Records } from './legacy-excel-biff5-records.js';
import { setComment } from './legacy-excel-comment-edit.js';
import { workbookStream } from './legacy-excel-edit-container.js';
import { unrelatedChange } from './legacy-excel-edit-verify.js';
import { emptyWorksheet } from './legacy-excel-sheet-edit.js';
import {
	ByteWriter,
	rec,
	refuse,
	serializeXlsStream,
	splitRecord,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { readXlsRecords, type XlsRecord } from './legacy-excel-workbook-records.js';
import type { XlsWorkbook } from './legacy-excel-workbook-types.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { readXlsWorkbook } from './legacy-excel-workbook.js';
import { XlsSstEditor } from './legacy-excel-sst-editor.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

const BOF = 0x0809;
const EOF = 0x000a;
const FORMULA = 0x0006;
const STRING = 0x0207;
const NAME = 0x0018;

/** `CLSID_ExcelWorkbook8`, {00020820-0000-0000-C000-000000000046}. */
const EXCEL_CLSID = [0x20, 0x08, 0x02, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

/** Kept records of the globals in the order BIFF8 stores them. */
const GLOBALS = [
	0x0019, 0x0012, 0x0013, 0x003d, 0x0040, 0x008d, 0x0022, 0x000e, 0x01b7, 0x00da, 0x0031, 0x041e,
	0x00e0, 0x0293, 0x0092,
];
/** Records about the sheet before its cells, in the same way. */
const SHEET_START = [
	0x000d, 0x000c, 0x000f, 0x0011, 0x0010, 0x005f, 0x002a, 0x002b, 0x0082, 0x0080, 0x0225, 0x0081,
	0x001b, 0x001a, 0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x00a1, 0x0012,
	0x00dd, 0x0063, 0x0013, 0x0055, 0x007d, 0x0200,
];
const CELLS = new Set([
	0x0208, 0x0201, 0x0203, 0x0204, 0x0205, 0x0006, 0x0207, 0x0221, 0x04bc, 0x0236, 0x027e, 0x00bd,
	0x00be, 0x00d6,
]);
const SHEET_END = [0x023e, 0x00a0, 0x0041, 0x001d];

/** Records whose loss is worth telling, by the name of what they hold. */
const LOST: Readonly<Record<number, string>> = {
	0x004d: 'printer settings',
	0x0050: 'consolidation settings',
	0x005d: 'drawings and controls',
	0x009d: 'filters',
	0x009e: 'filters',
	0x00ae: 'scenarios',
	0x00af: 'scenarios',
	0x00b0: 'pivot tables',
	0x00dc: 'query settings',
};

export interface UpgradedWorkbook {
	bytes: Uint8Array;
	model: XlsWorkbook;
	/** What the new file does not have. */
	lost: string[];
}

const words = (...values: number[]): Uint8Array => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value);
	return out.done();
};

/** `BOF` of an Excel 97 or newer build. */
const bof = (kind: number): XlsRec => rec(BOF, words(0x0600, kind, 0x4f5a, 0x07cd, 0x00c1, 0x0002, 0x0806, 0));

/** A header or footer: text in the file's code page after its length. */
function text(data: Uint8Array, decoder: TextDecoder): Uint8Array {
	if (!data.length) return data;
	const value = decoder.decode(data.subarray(1, 1 + data[0]!));
	return value ? new ByteWriter().u16(value.length).u8(1).chars(value, true).done() : new Uint8Array();
}

/** Sheet records whose BIFF8 layout differs and that the reader does not need. */
function layout(record: XlsRecord, decoder: TextDecoder): Uint8Array | undefined {
	const { opcode, data } = record;
	const view = viewOf(data);
	switch (opcode) {
		case 0x0014:
		case 0x0015:
			return text(data, decoder);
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
					.u16(opcode === 0x001b ? 255 : 65535);
			return out.done();
		}
		case 0x023e:
			if (data.length < 6) return undefined;
			// The grid colour becomes the automatic one; zoom levels come from SCL.
			return new ByteWriter()
				.bytes(data.subarray(0, 6))
				.bytes(words(0x0040, 0, 0, 0, 0, 0))
				.done();
		default:
			return data;
	}
}

/** The cached result of a formula as an ordinary cell. */
function resultCell(data: Uint8Array, string: XlsRecord | undefined, sst: XlsSstEditor): XlsRec {
	const head = data.subarray(0, 6);
	if (data[12] !== 0xff || data[13] !== 0xff) return rec(0x0203, data.slice(0, 14));
	if (data[6] === 0 && string) return textCell(head, joined(string), sst);
	if (data[6] === 1 || data[6] === 2)
		return rec(0x0205, [...head, data[8]!, data[6] === 2 ? 1 : 0]);
	return rec(0x0201, head.slice());
}

const joined = (record: XlsRecord): Uint8Array => {
	const out = new ByteWriter().bytes(record.data);
	for (const part of record.continues) out.bytes(part);
	return out.done();
};

/** Text and runs after `head`, as a reference to the shared string table. */
function textCell(head: Uint8Array, body: Uint8Array, sst: XlsSstEditor, rich = false): XlsRec {
	const view = viewOf(body);
	const count = view.getUint16(0, true);
	const value = new TextDecoder('utf-16le', { ignoreBOM: true }).decode(body.subarray(3, 3 + count * 2));
	const runs: { start: number; font: number }[] = [];
	if (rich) {
		const at = 3 + count * 2;
		for (let i = 0; i < view.getUint16(at, true); i++) {
			const start = view.getUint16(at + 2 + i * 4, true);
			// A run past the end changes nothing.
			if (start < value.length) runs.push({ start, font: view.getUint16(at + 4 + i * 4, true) });
		}
	}
	return rec(0x00fd, new ByteWriter().bytes(head).u32(sst.add(value, runs)).done());
}

class Conversion {
	readonly lost = new Set<string>();
	/** Formula cells that became plain values, as `tab,row,col`. */
	readonly values = new Set<string>();
	/** Positions of names whose definition became `#REF!`. */
	readonly names = new Set<number>();
	readonly #decoder: TextDecoder;
	readonly #groups: XlsRecord[][] = [];
	readonly #model: XlsStreamModel;
	readonly #sst: XlsSstEditor;

	constructor(stream: Uint8Array) {
		const raw = readXlsRecords(stream);
		if (raw.some((record) => record.opcode === 0x002f)) refuse('encrypted');
		this.#decoder = biff5Decoder(raw);
		let depth = 0;
		for (const record of upgradeBiff5Records(raw, true)) {
			if (record.opcode === BOF && depth++ === 0) this.#groups.push([]);
			// Charts on a sheet are a substream of their own.
			if (depth === 1 && record.opcode !== EOF) this.#groups.at(-1)?.push(record);
			if (depth === 2 && record.opcode === BOF) this.lost.add('charts');
			if (record.opcode === EOF && depth > 0) depth--;
		}
		if (!this.#groups.length || depth !== 0) refuse('malformed-records');
		this.#model = { globals: this.#globals(), substreams: [], bounds: new Map(), padding: 0 };
		this.#sst = new XlsSstEditor(this.#model);
	}

	#report(records: readonly XlsRecord[]): void {
		for (const { opcode } of records) if (LOST[opcode]) this.lost.add(LOST[opcode]);
	}

	#pick(records: readonly XlsRecord[], order: readonly number[]): XlsRec[] {
		return order.flatMap((op) =>
			records
				.filter((record) => record.opcode === op)
				.flatMap((record) => {
					const data = layout(record, this.#decoder);
					return data ? [rec(op, data)] : [];
				}),
		);
	}

	#globals(): XlsRec[] {
		const records = this.#groups[0]!;
		this.#report(records);
		const links = records.filter(({ opcode }) => [0x01ae, 0x0023, 0x0059, 0x005a, 0x0017].includes(opcode));
		const names = records.filter(({ opcode }) => opcode === NAME);
		return [
			bof(0x0005),
			rec(0x00e1, words(1200)),
			rec(0x00c1, words(0)),
			rec(0x00e2, []),
			// The user name field has a fixed size and is padded with spaces.
			rec(0x005c, new ByteWriter().u16(1).u8(0).bytes(new Uint8Array(109).fill(0x20)).done()),
			rec(0x0042, words(1200)),
			rec(0x0161, words(0)),
			rec(0x009c, words(17)),
			...this.#pick(records, GLOBALS),
			...records.filter(({ opcode }) => opcode === 0x0085).map(({ data }) => rec(0x0085, data.slice())),
			rec(0x008c, words(1, 1)),
			...links.flatMap(({ opcode, data }) => splitRecord(opcode, data)),
			...names.map(({ data }, index) => this.#name(data, index)),
			// No engine of this version has calculated the file.
			rec(0x01c1, words(0x01c1, 0, 0, 0)),
			rec(0x00fc, new Uint8Array(8)),
			rec(0x00ff, words(8)),
			rec(EOF, []),
		];
	}

	#name(data: Uint8Array, index: number): XlsRec {
		const view = viewOf(data);
		const size = view.getUint16(4, true);
		const at = 15 + data[3]! * 2;
		if (size !== 1 || data[at] !== UNDECODED_TOKEN) return rec(NAME, data.slice());
		this.names.add(index);
		this.lost.add('definitions of names');
		const out = new ByteWriter().bytes(data.subarray(0, at)).bytes(Uint8Array.of(0x1c, 0x17)).done();
		viewOf(out).setUint16(4, 2, true);
		// It no longer names a macro.
		viewOf(out).setUint16(0, view.getUint16(0, true) & ~0x000e, true);
		return rec(NAME, out);
	}

	#cells(records: readonly XlsRecord[], tab: number): XlsRec[] {
		const out: XlsRec[] = [];
		const cells = records.filter((record) => CELLS.has(record.opcode));
		for (let i = 0; i < cells.length; i++) {
			const record = cells[i]!;
			const { opcode } = record;
			const data = joined(record);
			if (opcode === 0x0204 || opcode === 0x00d6) {
				if (data.length < 9) refuse('malformed-records');
				out.push(textCell(data.subarray(0, 6), data.subarray(6), this.#sst, opcode === 0x00d6));
			} else if (opcode === FORMULA && data.length >= 23 && data[22] === UNDECODED_TOKEN) {
				this.#value(data, tab);
				// Definitions that follow it belong to the formula.
				let string: XlsRecord | undefined;
				while (ATTACHED.has(cells[i + 1]?.opcode ?? 0)) {
					i++;
					if (cells[i]!.opcode === STRING) string = cells[i];
					else refuse('formula-not-convertible');
				}
				out.push(resultCell(data, string, this.#sst));
			} else {
				// An undecodable shared or array formula has no cell of its own to replace.
				const at = opcode === 0x04bc ? 10 : opcode === 0x0221 ? 14 : -1;
				if (data[at] === UNDECODED_TOKEN) refuse('formula-not-convertible');
				out.push(...splitRecord(opcode, data));
			}
		}
		return out;
	}

	#value(data: Uint8Array, tab: number): void {
		const view = viewOf(data);
		this.values.add(`${tab},${view.getUint16(0, true)},${view.getUint16(2, true)}`);
		this.lost.add('formulas, replaced by their values');
	}

	#sheet(records: readonly XlsRecord[], tab: number): XlsSubstream {
		this.#report(records.filter((record) => record.offset >= 0));
		return {
			kind: 0x10,
			records: [
				bof(0x0010),
				...this.#pick(records, SHEET_START),
				...this.#cells(records, tab),
				...this.#pick(records, SHEET_END),
				rec(EOF, []),
			],
		};
	}

	run(): Uint8Array {
		const { globals, substreams, bounds } = this.#model;
		const byOffset = new Map(this.#groups.map((group) => [group[0]!.offset, group]));
		globals
			.filter((record) => record.op === 0x0085)
			.forEach((bound, tab) => {
				const group = byOffset.get(viewOf(bound.data).getUint32(0, true));
				if (!group || group[0]!.data.length < 4) refuse('malformed-records');
				const worksheet = viewOf(group[0]!.data).getUint16(2, true) === 0x10 && bound.data[5] === 0;
				let sheet: XlsSubstream;
				if (worksheet) sheet = this.#sheet(group, tab);
				else {
					// An empty worksheet keeps the positions of the other tabs.
					this.lost.add('contents of chart, dialog and macro sheets');
					sheet = emptyWorksheet(globals[0]!, undefined);
					bound.data[5] = 0;
				}
				substreams.push(sheet);
				bounds.set(bound, sheet);
			});
		if (!substreams.length) refuse('malformed-records');
		this.#sst.finish();
		return serializeXlsStream(this.#model);
	}
}

const ATTACHED = new Set([STRING, 0x04bc, 0x0221, 0x0236]);

/** Convert the workbook of a compound file. The document properties are kept. */
export function upgradeBiff5Workbook(input: Uint8Array, model: XlsWorkbook): UpgradedWorkbook {
	const stream = workbookStream(input);
	const conversion = new Conversion(stream.bytes);
	const workbook = conversion.run();
	const { nodes, warnings } = listCompoundFile(input);
	if (warnings.length) refuse('container-not-writable');
	const kept = nodes.filter((node) => node.path.length === 1 && node.path[0]!.startsWith('\u0005') && node.data);
	const other = (node: (typeof nodes)[number]): boolean =>
		node.path.length === 1 &&
		!kept.includes(node) &&
		node.path[0]!.toLowerCase() !== stream.name.toLowerCase() &&
		!node.path[0]!.startsWith('\u0001');
	for (const node of nodes.filter(other)) {
		const name = node.path[0]!;
		conversion.lost.add(
			/VBA/i.test(name)
				? 'macros'
				: /^_SX_DB/i.test(name)
					? 'pivot tables'
					: /^MBD/i.test(name)
						? 'embedded objects'
						: `"${name}" in the compound file`,
		);
	}
	const editor = new XlsWorkbookEditor(workbook);
	model.sheets.forEach((sheet, tab) => {
		if (sheet.kind !== 'worksheet') return;
		for (const { row, col, text, visible } of sheet.comments)
			setComment(editor, tab, row, col, { text, visible });
	});
	const bytes = buildCompoundFile([{ path: ['Workbook'], data: editor.finish() }, ...kept], {
		rootClsid: Uint8Array.from(EXCEL_CLSID),
	});
	const next = readXlsWorkbook(bytes);
	const changed = unrelatedChange(comparable(model, conversion, next), comparable(next, conversion), {
		cells: (tab, row, col) => conversion.values.has(`${tab},${row},${col}`),
	});
	if (changed !== undefined) refuse(`edit-verification-failed: ${changed}`);
	return { bytes, model: next, lost: [...conversion.lost] };
}

/** The parts of a workbook that a conversion must keep. Other tab kinds are taken from `next`. */
function comparable(
	workbook: XlsWorkbook,
	{ names }: Conversion,
	next: XlsWorkbook = workbook,
): XlsWorkbook {
	return {
		...workbook,
		names: workbook.names.filter((_, index) => !names.has(index)),
		sheets: workbook.sheets.map((sheet, tab) =>
			sheet.kind === 'worksheet'
				? {
						...sheet,
						comments: sheet.comments.map(({ row, col, text, visible }) => ({
							row,
							col,
							author: '',
							text,
							visible,
						})),
						unsupported: [],
					}
				: { ...next.sheets[tab]!, unsupported: [] },
		),
	};
}
