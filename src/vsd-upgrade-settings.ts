/** Settings of a drawing beside its pages: print setup, printer, windows, events and data of
 * programs, as versions 5 and 6 keep them and as version 11 stores them. */
import { dataView } from './vsd-chunks.js';
import type { VsdDrawingSettings, VsdNewWindow } from './vsd-create.js';
import { vsdBlockData } from './vsd-edit.js';
import { VSD_WINDOW_LENGTH } from './vsd-legacy-v5.js';
import type { VsdBlock, VsdDrawingData } from './vsd-reader.js';
import { f64, joinBytes } from './vsd-records.js';

const ROOT = 0x14;
/** Margins, scale and number of sheets of paper. */
const PRINT_SETUP = 0x26;
/** Headers and footers of printed sheets: their six texts, then margins and font. */
const HEADINGS = 0xcb;
const HEADING_TEXTS = 0xcc;
const HEADING_LOOK = 0xcd;
const HEADING_LOOK_LENGTH = 244;
const HEADING_MARGINS = [123, 132] as const;
const TEXTS_OF_HEADINGS = 6;
/** Settings of the printer driver, and the names of the driver, the printer and its port. */
const DEVICE = 0x1b;
const DEVICE_NAMES = 0x1c;
const WINDOWS = 0x29;
const WINDOW = 0x2a;
const EVENTS = 0x2e;
const EVENT = 0x2f;
/** Data that programs keep in the drawing as XML. */
const SOLUTION_DATA = 0xd1;
const SOLUTION_HEAD = [0xd0, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

/** Where the old setup has its values. No sample says outright which margin is which: the order is
 * the one in the XML of Visio 2002, and it puts the 17 mm that a plotter cannot reach at the two
 * short edges of a sheet that lies on its side. */
const [TOP, BOTTOM, LEFT, RIGHT] = [0, 9, 18, 27] as const;
const CENTERED = [36, 38] as const;
const SCALES = [41, 50] as const;
const FIT_ON_SHEETS = 58;
const SHEETS = [60, 62] as const;
const SETUP_LENGTH = 84;
const MOST_SHEETS = 0x7fff;
/** What the kind of a window says it shows: a page, or a stencil that stands in a file. */
const PAGE_WINDOW = 0x15;
const STENCIL_WINDOW = 0x1d;
const WINDOW_KIND = 2;
const WINDOW_PAGE = 6;
/** Width and height of the program's window, in the head of the table of windows. */
const FRAME = 8;
/** An event: its number, what happens, what to do, then the name of an add-on and its arguments. */
const EVENT_HEAD = 8;
const RUN_ADDON = 1;
/** Told to an object of a program that was running; what is stored is its place in memory. */
const ADVISE = 2;

/** Record of a page with its print setup, for a setup that differs from that of a new page. It is
 * undefined if the old one says something that no sample explains. */
export interface VsdPrintSetup {
	readonly known: boolean;
	readonly record?: Uint8Array;
}

/** Orientation and paper of a page: those of a new one, or those that the printer was set to. */
function paperOf(device: Uint8Array | undefined): readonly [orientation: number, paper: number] {
	if (!device || device.length < 48) return [1, 1];
	const view = dataView(device);
	const fields = view.getUint32(40, true);
	const [orientation, paper] = [view.getUint16(44, true), view.getUint16(46, true)];
	return [fields & 1 && orientation === 2 ? 2 : 1, fields & 2 && paper && paper < 0x100 ? paper : 1];
}

/** Print setup of the pages. Both places for the scale were equal in all samples, so that nothing
 * says what a difference would mean. */
export function readVsdPrintSetup(data: Uint8Array, device?: Uint8Array): VsdPrintSetup {
	if (data.length < SETUP_LENGTH) return { known: false };
	const view = dataView(data);
	const margins = [LEFT, RIGHT, TOP, BOTTOM].map((at) => data.slice(at, at + 9));
	const lengths = margins.map((margin) => dataView(margin).getFloat64(1, true));
	const scale = view.getFloat64(SCALES[0], true);
	const sheets = SHEETS.map((at) => view.getUint16(at, true));
	const switches = [...CENTERED, FIT_ON_SHEETS].map((at) => view.getUint16(at, true));
	const rest = data.slice(0, SETUP_LENGTH);
	for (const at of [TOP, BOTTOM, LEFT, RIGHT]) rest.fill(0, at, at + 9);
	for (const at of SCALES) rest.fill(0, at - 1, at + 8);
	for (const at of [...CENTERED, FIT_ON_SHEETS, ...SHEETS]) rest.fill(0, at, at + 2);
	if (view.getFloat64(SCALES[1], true) !== scale || rest.some(Boolean) || switches.some((value) => value > 1)) return { known: false };
	if (!lengths.every((length) => length >= 0 && Number.isFinite(length)) || !(scale > 0 && Number.isFinite(scale))) return { known: false };
	if (sheets.some((count) => !count || count > MOST_SHEETS)) return { known: false };
	const [orientation, paper] = paperOf(device);
	const flags = switches.reduce((sum, value, i) => sum | (value << i), 0);
	const isUsual = lengths.every((length) => length === 0.25) && scale === 100 && sheets.every((count) => count === 1);
	if (isUsual && !flags && orientation === 1 && paper === 1) return { known: true };
	const counts = sheets.map((count) => Uint8Array.of(count & 0xff, count >>> 8));
	return {
		known: true,
		// The source of the paper is that of a new page; the mask marks what the page sets itself.
		record: joinBytes([...margins, f64(scale / 100, scale / 100), ...counts, Uint8Array.of(flags, orientation, paper, 0, 7), new Uint8Array(7), Uint8Array.of(1, 0xff, 7, orientation === 1 && paper === 1 ? 0 : 3)]),
	};
}

const topBlock = (drawing: VsdDrawingData, type: number): VsdBlock | undefined =>
	drawing.blocks.find((block) => block.type === type && block.parent?.type === ROOT && !block.parent.parent);

const partsOf = (drawing: VsdDrawingData, table: VsdBlock | undefined): VsdBlock[] =>
	table ? drawing.blocks.filter(({ parent }) => parent === table) : [];

/** Both texts of an event end with a zero, and nothing follows them. */
function isEvent(data: Uint8Array): boolean {
	if (data.length < EVENT_HEAD + 4 || data.length % 2 || dataView(data).getUint16(6, true) !== RUN_ADDON) return false;
	const ends: number[] = [];
	for (let at = EVENT_HEAD; at < data.length; at += 2) if (!data[at] && !data[at + 1]) ends.push(at);
	return ends.length === 2 && ends[1] === data.length - 2;
}

/** Whether a drawing of version 5 has nothing but the two usual margins of headers and footers. */
export function isUnusedVsdHeadings(data: Uint8Array): boolean {
	const rest = data.slice();
	const at = [95, 104];
	if (rest.length !== 192 || at.some((start) => dataView(rest).getFloat64(start, true) !== 0.25)) return false;
	for (const start of at) rest.fill(0, start - 1, start + 8);
	// A directory with one part ends the block.
	return !rest.subarray(0, 184).some(Boolean);
}

/** Headers and footers; an empty list if there are none. */
function headingsOf(drawing: VsdDrawingData): readonly Uint8Array[] | undefined {
	const block = topBlock(drawing, HEADINGS);
	if (!block) return [];
	const parts = partsOf(drawing, block);
	const [texts, look] = [HEADING_TEXTS, HEADING_LOOK].map((type) => parts.find((part) => part.type === type)).map((part) => part && new Uint8Array(vsdBlockData(part)));
	if (!texts || !look || parts.length !== 2 || look.length !== HEADING_LOOK_LENGTH || texts.length % 2) return undefined;
	const ends = Array.from({ length: texts.length >>> 1 }, (_, i) => i).filter((i) => i && !texts[i * 2] && !texts[i * 2 + 1]);
	// Zeros can fill the block behind the last of the six texts.
	if (ends.length < TEXTS_OF_HEADINGS || texts.subarray((ends[TEXTS_OF_HEADINGS - 1]! + 1) * 2).some(Boolean)) return undefined;
	const isUsual = !texts.some(Boolean) && HEADING_MARGINS.every((at) => dataView(look).getFloat64(at, true) === 0.25);
	return isUsual ? [] : [texts.subarray(0, (ends[TEXTS_OF_HEADINGS - 1]! + 1) * 2), look];
}

function windowsOf(drawing: VsdDrawingData, pages: ReadonlySet<number>): readonly VsdNewWindow[] | undefined {
	const windows = partsOf(drawing, topBlock(drawing, WINDOWS)).map((block): VsdNewWindow | undefined => {
		const data = new Uint8Array(vsdBlockData(block));
		if (block.type !== WINDOW || data.length < VSD_WINDOW_LENGTH) return undefined;
		const view = dataView(data);
		const kind = view.getUint32(WINDOW_KIND, true);
		if (kind === STENCIL_WINDOW) return { index: block.index, data };
		const page = view.getUint32(WINDOW_PAGE, true);
		return kind === PAGE_WINDOW && pages.has(page) ? { index: block.index, data: data.subarray(0, VSD_WINDOW_LENGTH), page } : undefined;
	});
	return windows.every((window) => window !== undefined) ? windows : undefined;
}

/** What version 11 can hold of the settings. The rest is added to `lost`. */
export function upgradeVsdSettings(drawing: VsdDrawingData, pages: ReadonlySet<number>, lost: Set<string>): VsdDrawingSettings & { readonly print?: Uint8Array } {
	const dataOf = (type: number): Uint8Array | undefined => {
		const block = topBlock(drawing, type);
		return block && new Uint8Array(vsdBlockData(block));
	};
	const setup = dataOf(PRINT_SETUP);
	const [device, names] = [dataOf(DEVICE), dataOf(DEVICE_NAMES)];
	const print = setup && readVsdPrintSetup(setup, device);
	if (print && !print.known) lost.add('print setup');

	const events = partsOf(drawing, topBlock(drawing, EVENTS)).filter(({ type }) => type === EVENT)
		.map((block) => ({ index: block.index, data: new Uint8Array(vsdBlockData(block)) }))
		.filter(({ data }) => data.length < EVENT_HEAD || dataView(data).getUint16(6, true) !== ADVISE);
	const kept = events.filter(({ data }) => isEvent(data));
	if (kept.length < events.length) lost.add('events of add-ons');

	const headings = headingsOf(drawing);
	if (!headings) lost.add('headers and footers');

	const windows = windowsOf(drawing, pages);
	if (!windows) lost.add('open stencils and other windows');
	const table = topBlock(drawing, WINDOWS);
	const head = table && vsdBlockData(table);

	const solution = dataOf(SOLUTION_DATA);
	const known = !!solution && SOLUTION_HEAD.every((byte, i) => solution[2 + i] === byte);
	if (solution && !known) lost.add('data of programs');
	return {
		...(print?.record ? { print: print.record } : {}),
		...(device && names ? { printer: [device, names] as const } : {}),
		...(kept.length ? { events: kept } : {}),
		...(headings?.length ? { headings } : {}),
		...(windows?.length ? { windows, ...(head && head.length >= FRAME + 4 ? { frame: head.slice(FRAME, FRAME + 4) } : {}) } : {}),
		...(known ? { solution } : {}),
	};
}
