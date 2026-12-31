/**
 * Drawings of Excel 5.0 in the layout of Excel 3 and 4: the reverse of `legacy-excel-old-objects`.
 * These versions know no names of drawings and, besides buttons, no controls.
 *
 * @module legacy-excel-old-write-objects
 */
import type { OldVersion } from './legacy-excel-old-records.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** Types of drawings that Excel 4 has. Excel 3 has no polygons. */
export const OLD_TYPE = { group: 0, line: 1, rectangle: 2, oval: 3, arc: 4, chart: 5, text: 6, button: 7, picture: 8, polygon: 9 } as const;
/** Bytes of a drawing behind the common fields in Excel 3 and 4, by type. */
const BODIES = [22, 8, 10, 10, 10, 28, 32, 32, 22, 32] as const;
/** Fields that all drawings of Excel 5.0 have, and those that they had before it. */
const COMMON = 34;
const OLD_COMMON = 26;
const RUN = 8;
const OBJ = 0x005d;
const IMDATA = 0x007f;
const POINTS = 0x00a9;
/** Automatic colours of text and window, and what they are here. */
const SYSTEM: Readonly<Record<number, number>> = { 0x40: 0x18, 0x41: 0x19 };
/** What stands for them where a drawing does not say that they are automatic. */
const PLAIN: Readonly<Record<number, number>> = { 0x40: 8, 0x41: 9 };
/** Settings of a picture: no formula, and drawn from its own data. */
const PICTURE = { formula: 16, flags: 20, own: 1 } as const;

/** A record of a sheet, with the size that it has without its `CONTINUE` records. */
export interface DrawnRecord extends XlsRec {
	first?: number;
}

/** What drawings take from the lists of a workbook. */
export interface DrawnStyles {
	/** Position of a font. */
	font(index: number): number;
	/** Position of a colour. */
	color(index: number): number;
}

interface Drawing {
	type: number;
	/** The group after which this drawing comes. */
	id: number;
	next: number;
	data: Uint8Array;
	more: XlsRec[];
}

const kindOf = (type: number): string =>
	type === OLD_TYPE.chart ? 'charts' : type === OLD_TYPE.picture ? 'pictures' : type < OLD_TYPE.polygon + 1 ? 'drawings' : 'controls';

/** Where a drawing has its colours of the fill and the line. */
const looks = (type: number): readonly number[] =>
	type === OLD_TYPE.group ? [] : type === OLD_TYPE.line ? [COMMON] : [COMMON, COMMON + 4];

/** Fonts and colours that drawings use, as numbers of Excel 5.0. */
export function drawnParts(records: readonly DrawnRecord[], version: OldVersion): { fonts: Set<number>; colors: Set<number> } {
	const [fonts, colors] = [new Set<number>(), new Set<number>()];
	for (const record of records) {
		if (record.op !== OBJ || record.data.length < COMMON) continue;
		const { data } = record;
		const type = viewOf(data).getUint16(4, true);
		if (type > (version === 3 ? OLD_TYPE.picture : OLD_TYPE.polygon)) continue;
		for (const at of looks(type)) {
			if (at + 4 > data.length || data[at + 3]! & 1) continue;
			const line = type === OLD_TYPE.line || at > COMMON;
			// The first colour of a fill belongs to its pattern.
			for (const place of line ? (data[at + 1] === 0xff ? [] : [at]) : data[at + 2] ? [data[at + 2]! > 1 ? at : at + 1, at + 1] : []) colors.add(data[place]!);
		}
		if (type === OLD_TYPE.text || type === OLD_TYPE.button) for (let r = textOf(record)?.runs ?? new Uint8Array(), at = 0; at + RUN <= r.length; at += RUN) fonts.add(viewOf(r).getUint16(at + 2, true));
	}
	return { fonts, colors };
}

/** The characters and fonts of a text, which goes on behind the rest when it is long. */
function textOf({ data, first = data.length }: DrawnRecord): { text: Uint8Array; runs: Uint8Array; linked: boolean } | undefined {
	const view = viewOf(data);
	const from = COMMON + 36;
	if (data.length < from) return undefined;
	const [length, runs, link] = [COMMON + 10, COMMON + 14, COMMON + 26].map((at) => view.getUint16(at, true)) as [number, number, number];
	const name = data[30]! ? 1 + data[30]! : 0;
	const start = from + name + (name & 1) + macroSize(view);
	const end = first - runs - link;
	const here = Math.min(length, end - start);
	if (here < 0 || first + (length - here) > data.length || runs % RUN) return undefined;
	return { text: Uint8Array.of(...data.subarray(start, start + here), ...data.subarray(first, first + length - here)), runs: data.subarray(end + link, first), linked: link > 0 };
}

const macroSize = (view: DataView): number => {
	const size = view.getUint16(26, true);
	return size + (size & 1);
};

/**
 * The records of the drawings on a sheet. `chart` gives those of a chart from `BOF` to `EOF`, or
 * undefined for one without a form here; `lose` hears what is left out.
 */
export function writeOldObjects(
	records: readonly DrawnRecord[],
	version: OldVersion,
	styles: DrawnStyles,
	chart: (object: XlsRec) => XlsRec[] | undefined,
	lose: (part: string) => void,
): XlsRec[] {
	const made: { drawing: Drawing | undefined; inside: number }[] = [];
	const places = new Map<number, number>();
	let open: Drawing | undefined;
	for (const record of records) {
		const { op, data } = record;
		if (op === IMDATA || op === POINTS) open?.more.push(rec(op, data));
		if (op !== OBJ) continue;
		open = undefined;
		if (data.length < COMMON) refuse('malformed-records');
		const [type, id] = [viewOf(data).getUint16(4, true), viewOf(data).getUint16(6, true)];
		places.set(id, made.length);
		open = drawing(record, type, version, styles, lose);
		if (open && type === OLD_TYPE.chart) {
			const more = chart(record);
			if (more) open.more.push(...more);
			else open = undefined;
		}
		if (!open) lose(kindOf(type));
		made.push({ drawing: open, inside: made.length });
	}
	return grouped(made.map(({ drawing: item }) => item), places).flatMap(({ data, more }) => [rec(OBJ, data), ...more]);
}

/** Groups name the drawing behind their last member. One without members left goes too. */
function grouped(made: readonly (Drawing | undefined)[], places: ReadonlyMap<number, number>): Drawing[] {
	const kept = [...made];
	const ends = made.map((item, at) => (item?.type === OLD_TYPE.group ? (places.get(item.next) ?? made.length) : at + 1));
	for (let at = made.length - 1; at >= 0; at--)
		if (kept[at]?.type === OLD_TYPE.group && !kept.slice(at + 1, Math.max(at + 1, ends[at]!)).some((item) => item)) kept[at] = undefined;
	kept.forEach((item, at) => {
		if (item?.type !== OLD_TYPE.group) return;
		viewOf(item.data).setUint16(OLD_COMMON + 4 + 4, kept.slice(ends[at]).find((other) => other)?.id ?? 0, true);
	});
	return kept.flatMap((item) => (item ? [item] : []));
}

function drawing(record: DrawnRecord, type: number, version: OldVersion, styles: DrawnStyles, lose: (part: string) => void): Drawing | undefined {
	const { data } = record;
	const size = BODIES[type];
	if (size === undefined || (version === 3 && type === OLD_TYPE.polygon)) return undefined;
	if (data.length < COMMON + size) return refuse('malformed-records');
	const view = viewOf(data);
	if (view.getUint16(26, true)) lose('macros assigned to objects');
	const body = data.slice(COMMON, COMMON + size);
	for (const at of looks(type)) {
		const from = at - COMMON;
		const automatic = (body[from + 3]! & 1) !== 0;
		const color = (index: number): number => (automatic ? SYSTEM[index] : PLAIN[index]) ?? styles.color(index);
		body[from] = color(body[from]!);
		if (type !== OLD_TYPE.line && from === 0) body[1] = color(body[1]!);
	}
	const out = new ByteWriter().bytes(data.subarray(0, OLD_COMMON)).u16(0).u16(0);
	const make = (): Drawing => ({ type, id: view.getUint16(6, true), next: type === OLD_TYPE.group ? view.getUint16(COMMON + 4, true) : 0, data: out.done(), more: [] });
	if (type === OLD_TYPE.picture) {
		const own = viewOf(body);
		if (own.getUint16(PICTURE.formula, true)) lose('embedded and linked files, only their pictures kept');
		own.setUint16(PICTURE.formula, 0, true);
		own.setUint16(PICTURE.flags, PICTURE.own, true);
	}
	if (type !== OLD_TYPE.text && type !== OLD_TYPE.button) {
		out.bytes(body);
		return make();
	}
	const { text, runs, linked } = textOf(record) ?? refuse('malformed-records');
	if (linked) lose('links of texts to cells');
	viewOf(body).setUint16(26, 0, true);
	out.bytes(body).bytes(text);
	if (text.length & 1) out.u8(0);
	for (let at = 0; at < runs.length; at += RUN) {
		const run = viewOf(runs);
		out.u16(run.getUint16(at, true)).u16(styles.font(run.getUint16(at + 2, true))).u32(0);
	}
	return make();
}
