/**
 * Paragraph, character and language runs of a text body: TextPFException
 * ([MS-PPT] 2.9.20), TextCFException (2.9.14), TextSIException (2.9.32) and
 * the run tables built from them (2.9.44, 2.9.54, 2.9.79).
 *
 * @module ppt/edit/text-props
 */

import { PptParseError } from '../record-stream.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { viewOf } from './record-node.js';

/** Raw paragraph exception. `mask` decides which fields exist in the file. */
export interface PfProps {
	mask: number;
	bulletFlags?: number;
	bulletChar?: number;
	bulletFont?: number;
	bulletSize?: number;
	bulletColor?: number;
	align?: number;
	lineSpacing?: number;
	spaceBefore?: number;
	spaceAfter?: number;
	leftMargin?: number;
	indent?: number;
	defaultTab?: number;
	/** `count` followed by the tab stops, kept as read. */
	tabStops?: Uint8Array;
	fontAlign?: number;
	wrapFlags?: number;
	textDirection?: number;
}
/** Raw character exception. */
export interface CfProps {
	mask: number;
	style?: number;
	font?: number;
	eastAsianFont?: number;
	ansiFont?: number;
	symbolFont?: number;
	size?: number;
	color?: number;
	position?: number;
}
export interface PfRun {
	count: number;
	level: number;
	pf: PfProps;
}
export interface CfRun {
	count: number;
	cf: CfProps;
	/** StyleTextProp9 bytes that apply to the run ([MS-PPT] 2.9.67). */
	ext?: Uint8Array;
}
/** Language run; the exception itself never needs changing. */
export interface SiRun {
	count: number;
	raw: Uint8Array;
}
export interface LevelRun {
	count: number;
	level: number;
}

type ScalarField = [name: string, bits: number, size: 2 | 4, signed: boolean];
const PF_FIELDS: ReadonlyArray<ScalarField | 'tabs'> = [
	['bulletFlags', 0xf, 2, false],
	['bulletChar', 0x80, 2, false],
	['bulletFont', 0x10, 2, false],
	['bulletSize', 0x40, 2, true],
	['bulletColor', 0x20, 4, false],
	['align', 0x800, 2, false],
	['lineSpacing', 0x1000, 2, true],
	['spaceBefore', 0x2000, 2, true],
	['spaceAfter', 0x4000, 2, true],
	['leftMargin', 0x100, 2, true],
	['indent', 0x400, 2, true],
	['defaultTab', 0x8000, 2, false],
	'tabs',
	['fontAlign', 0x10000, 2, false],
	['wrapFlags', 0xe0000, 2, false],
	['textDirection', 0x200000, 2, false],
];
/** fontStyle bits that hold pp9rt, the run group of StyleTextProp9Atom. */
const PP9_BITS = 0x3c00;
/** Any of these bits makes the fontStyle field exist (CFMasks A-K). */
export const CF_STYLE_BITS = 0x3eb7;
const CF_FIELDS: ReadonlyArray<ScalarField> = [
	['style', CF_STYLE_BITS, 2, false],
	['font', 0x10000, 2, false],
	['eastAsianFont', 0x200000, 2, false],
	['ansiFont', 0x400000, 2, false],
	['symbolFont', 0x800000, 2, false],
	['size', 0x20000, 2, true],
	['color', 0x40000, 4, false],
	['position', 0x80000, 2, true],
];
const TAB_STOPS = 0x100000;
const PF_KNOWN = 0x003fffff;
const CF_KNOWN = 0x00efffff;

/** Bounds-checked little-endian reader over one atom payload. */
export class PropReader {
	readonly #view: DataView;
	pos = 0;
	constructor(readonly bytes: Uint8Array) {
		this.#view = viewOf(bytes);
	}
	get done(): boolean {
		return this.pos >= this.bytes.length;
	}
	#take(size: number): number {
		if (size > this.bytes.length - this.pos) throw new PptParseError('Truncated text properties');
		const at = this.pos;
		this.pos += size;
		return at;
	}
	u16(): number {
		return this.#view.getUint16(this.#take(2), true);
	}
	i16(): number {
		return this.#view.getInt16(this.#take(2), true);
	}
	u32(): number {
		return this.#view.getUint32(this.#take(4), true);
	}
	slice(size: number): Uint8Array {
		const at = this.#take(size);
		return this.bytes.subarray(at, at + size);
	}
}

function readField(reader: PropReader, target: Record<string, unknown>, field: ScalarField): void {
	const [name, , size, signed] = field;
	target[name] = size === 4 ? reader.u32() : signed ? reader.i16() : reader.u16();
}
function writeField(w: ByteWriter, source: Record<string, unknown>, field: ScalarField): void {
	const value = (source[field[0]] as number | undefined) ?? 0;
	if (field[2] === 4) w.u32(value);
	else w.u16(value);
}

export function readPf(reader: PropReader): PfProps {
	const pf: PfProps = { mask: reader.u32() };
	if (pf.mask & ~PF_KNOWN) throw new PptParseError('Unsupported paragraph formatting mask');
	for (const field of PF_FIELDS) {
		if (field === 'tabs') {
			if (!(pf.mask & TAB_STOPS)) continue;
			const start = reader.pos;
			const count = reader.u16();
			reader.slice(count * 4);
			pf.tabStops = reader.bytes.subarray(start, reader.pos);
		} else if (pf.mask & field[1]) readField(reader, pf as never, field);
	}
	return pf;
}
export function writePf(w: ByteWriter, pf: PfProps): void {
	w.u32(pf.mask);
	for (const field of PF_FIELDS) {
		if (field === 'tabs') {
			if (pf.mask & TAB_STOPS) w.bytes(pf.tabStops ?? new Uint8Array(2));
		} else if (pf.mask & field[1]) writeField(w, pf as never, field);
	}
}
export function readCf(reader: PropReader): CfProps {
	const cf: CfProps = { mask: reader.u32() };
	if (cf.mask & ~CF_KNOWN) throw new PptParseError('Unsupported character formatting mask');
	for (const field of CF_FIELDS) if (cf.mask & field[1]) readField(reader, cf as never, field);
	return cf;
}
export function writeCf(w: ByteWriter, cf: CfProps): void {
	w.u32(cf.mask);
	for (const field of CF_FIELDS) if (cf.mask & field[1]) writeField(w, cf as never, field);
}

const MAX_RUNS = 100000;
function readRuns<T extends { count: number }>(
	reader: PropReader,
	total: number,
	read: () => Omit<T, 'count'>,
): T[] {
	const runs: T[] = [];
	for (let sum = 0; sum < total; ) {
		if (runs.length >= MAX_RUNS) throw new PptParseError('Text run budget exceeded');
		const count = reader.u32();
		if (!count || count > total - sum) throw new PptParseError('Invalid text run count');
		runs.push({ count, ...read() } as T);
		sum += count;
	}
	return runs;
}

/** Decode a StyleTextPropAtom. `total` counts the implicit final paragraph mark. */
export function readStyleRuns(data: Uint8Array, total: number): { pf: PfRun[]; cf: CfRun[] } {
	const reader = new PropReader(data);
	const pf = readRuns<PfRun>(reader, total, () => {
		const level = reader.u16();
		if (level > 4) throw new PptParseError('Invalid paragraph indentation');
		return { level, pf: readPf(reader) };
	});
	const cf = readRuns<CfRun>(reader, total, () => ({ cf: readCf(reader) }));
	if (!reader.done) throw new PptParseError('Unconsumed StyleTextPropAtom bytes');
	return { pf, cf };
}
export function writeStyleRuns(pf: readonly PfRun[], cf: readonly CfRun[]): Uint8Array {
	const w = new ByteWriter();
	for (const run of pf) {
		w.u32(run.count).u16(run.level);
		writePf(w, run.pf);
	}
	for (const run of cf) {
		w.u32(run.count);
		writeCf(w, run.cf);
	}
	return w.toBytes();
}

/** Skip one TextSIException and return its bytes. */
export function readSi(reader: PropReader): Uint8Array {
	const start = reader.pos;
	const flags = reader.u32();
	if (flags & ~0x3ff) throw new PptParseError('Unsupported text language flags');
	for (const bit of [0x1, 0x2, 0x4, 0x40]) if (flags & bit) reader.u16();
	if (flags & 0x20) reader.u32();
	if (flags & 0x200) reader.slice(reader.u32() * 4);
	return reader.bytes.subarray(start, reader.pos);
}
export function readSiRuns(data: Uint8Array, total: number): SiRun[] {
	const reader = new PropReader(data);
	const runs = readRuns<SiRun>(reader, total, () => ({ raw: readSi(reader) }));
	if (!reader.done) throw new PptParseError('Unconsumed text language bytes');
	return runs;
}
export function writeSiRuns(runs: readonly SiRun[]): Uint8Array {
	const w = new ByteWriter();
	for (const run of runs) w.u32(run.count).bytes(run.raw);
	return w.toBytes();
}
export function readLevelRuns(data: Uint8Array, total: number): LevelRun[] {
	const reader = new PropReader(data);
	const runs = readRuns<LevelRun>(reader, total, () => ({ level: reader.u16() }));
	if (!reader.done || runs.some((run) => run.level > 4))
		throw new PptParseError('Invalid master text levels');
	return runs;
}
export function writeLevelRuns(runs: readonly LevelRun[]): Uint8Array {
	const w = new ByteWriter();
	for (const run of runs) w.u32(run.count).u16(run.level);
	return w.toBytes();
}

/** The run covering character `position`. */
export function runAt<T extends { count: number }>(runs: readonly T[], position: number): T {
	let sum = 0;
	for (const run of runs) {
		sum += run.count;
		if (position < sum) return run;
	}
	throw new PptParseError('Text position is outside its runs');
}
/** Index of the run starting at `position`, splitting a run when needed. */
export function splitRuns<T extends { count: number }>(runs: T[], position: number): number {
	let sum = 0;
	for (let i = 0; i < runs.length; i++) {
		if (sum === position) return i;
		const run = runs[i]!;
		if (position < sum + run.count) {
			const head = position - sum;
			runs.splice(i, 1, { ...run, count: head }, { ...run, count: run.count - head });
			return i + 1;
		}
		sum += run.count;
	}
	return runs.length;
}
/** Replace `removed` characters at `start` with `inserted` ones carrying `props`. */
export function spliceRuns<T extends { count: number }>(
	runs: T[],
	start: number,
	removed: number,
	inserted: number,
	props: T,
): void {
	const from = splitRuns(runs, start);
	const to = splitRuns(runs, start + removed);
	runs.splice(from, to - from, ...(inserted ? [{ ...props, count: inserted }] : []));
}
/** Join neighbouring runs whose properties encode identically. */
export function mergeRuns<T extends { count: number }>(
	runs: readonly T[],
	encode: (run: T) => string,
): T[] {
	const result: T[] = [];
	let last = '';
	for (const run of runs) {
		if (!run.count) continue;
		const key = encode(run);
		const previous = result[result.length - 1];
		if (previous && key === last) previous.count += run.count;
		else result.push({ ...run });
		last = key;
	}
	return result;
}
const keyOf = (bytes: Uint8Array): string => bytes.join();
export const pfKey = (run: PfRun): string => {
	const w = new ByteWriter().u16(run.level);
	writePf(w, run.pf);
	return keyOf(w.toBytes());
};
export const cfKey = (run: CfRun): string => {
	const w = new ByteWriter();
	writeCf(w, run.ext ? withGroup(run.cf, 0) : run.cf);
	return `${keyOf(w.toBytes())}|${run.ext ? keyOf(run.ext) : ''}`;
};

function withGroup(cf: CfProps, group: number): CfProps {
	const mask = (cf.mask & ~PP9_BITS) | (group << 10);
	const next = { ...cf, mask };
	if (mask & CF_STYLE_BITS) next.style = ((cf.style ?? 0) & ~PP9_BITS) | (group << 10);
	else delete next.style;
	return next;
}
const groupOf = (cf: CfProps): number =>
	cf.mask & CF_STYLE_BITS ? ((cf.style ?? 0) & PP9_BITS) >>> 10 : 0;

/** Attach the StyleTextProp9 entries of a text to its character runs. */
export function attachProp9(data: Uint8Array, runs: CfRun[]): boolean {
	const entries: Uint8Array[] = [];
	const reader = new PropReader(data);
	try {
		while (!reader.done) {
			const start = reader.pos;
			const pf = reader.u32();
			if (pf & ~0x03800000) return false;
			if (pf & 0x00800000) reader.u16();
			if (pf & 0x02000000) reader.u16();
			if (pf & 0x01000000) reader.u32();
			const cf = reader.u32();
			if (cf & ~0x00100000) return false;
			if (cf) reader.u32();
			readSi(reader);
			entries.push(data.subarray(start, reader.pos));
		}
	} catch {
		return false;
	}
	let index = -1;
	let last = -1;
	for (const run of runs) {
		const group = groupOf(run.cf);
		if (group !== last) {
			index++;
			while (index < entries.length && index % 16 !== group) index++;
			last = group;
		}
		if (index < entries.length) run.ext = entries[index];
	}
	return true;
}
const EMPTY_PROP9 = new Uint8Array(12);
/** Number the run groups again and return the matching StyleTextProp9Atom payload. */
export function detachProp9(runs: CfRun[]): Uint8Array {
	const w = new ByteWriter();
	let index = -1;
	let last: string | undefined;
	for (const run of runs) {
		const ext = run.ext ?? EMPTY_PROP9;
		const key = keyOf(ext);
		if (key !== last) {
			index++;
			w.bytes(ext);
			last = key;
		}
		run.cf = withGroup(run.cf, index % 16);
	}
	return w.toBytes();
}

export interface AutoNumber {
	scheme: number;
	startAt: number;
}
export function autoNumberOf(ext: Uint8Array | undefined): AutoNumber | undefined {
	if (!ext) return undefined;
	const reader = new PropReader(ext);
	const mask = reader.u32();
	if (mask & 0x00800000) reader.u16();
	const enabled = mask & 0x02000000 ? reader.u16() === 1 : false;
	if (!enabled) return undefined;
	if (!(mask & 0x01000000)) return { scheme: 3, startAt: 1 };
	return { scheme: reader.u16(), startAt: reader.u16() };
}
/** Entry with its paragraph numbering replaced; the other parts are kept. */
export function withAutoNumber(ext: Uint8Array | undefined, value: AutoNumber | undefined): Uint8Array {
	const reader = new PropReader(ext ?? EMPTY_PROP9);
	const mask = reader.u32();
	const blip = mask & 0x00800000 ? reader.u16() : undefined;
	if (mask & 0x02000000) reader.u16();
	if (mask & 0x01000000) reader.u32();
	const rest = reader.bytes.subarray(reader.pos);
	const w = new ByteWriter().u32((mask & 0x00800000) | (value ? 0x03000000 : 0));
	if (blip !== undefined) w.u16(blip);
	if (value) w.u16(1).u16(value.scheme).u16(value.startAt);
	return w.bytes(rest).toBytes();
}
export const siKey = (run: SiRun): string => keyOf(run.raw);
export const levelKey = (run: LevelRun): string => String(run.level);
