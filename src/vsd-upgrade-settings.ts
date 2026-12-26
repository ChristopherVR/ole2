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

const MARGINS = [0, 9, 18, 27] as const;
const SCALES = [41, 50] as const;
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

/** Record of a page with its print setup, for a setup that differs from that of a new page. It is
 * undefined if the old one says something that no sample explains. */
export interface VsdPrintSetup {
	readonly known: boolean;
	readonly record?: Uint8Array;
}

/** The old setup has a place for each margin, for two scales and two counts of sheets. No sample
 * tells the places apart, so only a setup that has the same value in all of them is taken over. */
export function readVsdPrintSetup(data: Uint8Array): VsdPrintSetup {
	if (data.length < SETUP_LENGTH) return { known: false };
	const view = dataView(data);
	const margin = data.slice(0, 9);
	const length = view.getFloat64(1, true);
	const scale = view.getFloat64(SCALES[0], true);
	const sheets = view.getUint16(SHEETS[0], true);
	const rest = data.slice(0, SETUP_LENGTH);
	for (const at of MARGINS) rest.fill(0, at, at + 9);
	for (const at of SCALES) rest.fill(0, at - 1, at + 8);
	for (const at of SHEETS) rest.fill(0, at, at + 2);
	const same =
		MARGINS.every((at) => margin.every((byte, i) => data[at + i] === byte)) &&
		SCALES.every((at) => view.getFloat64(at, true) === scale) &&
		SHEETS.every((at) => view.getUint16(at, true) === sheets) &&
		!rest.some(Boolean);
	if (!same || !(length >= 0 && scale > 0) || !sheets || sheets > MOST_SHEETS || !Number.isFinite(length + scale)) return { known: false };
	if (length === 0.25 && scale === 100 && sheets === 1) return { known: true };
	const count = Uint8Array.of(sheets & 0xff, sheets >>> 8);
	return {
		known: true,
		// Orientation, paper and its source are those of a new page; the mask marks what the page sets itself.
		record: joinBytes([margin, margin, margin, margin, f64(scale / 100, scale / 100), count, count, Uint8Array.of(0, 1, 1, 0, 7), new Uint8Array(7), Uint8Array.of(1, 0xff, 0, 0)]),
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
	const print = setup && readVsdPrintSetup(setup);
	if (print && !print.known) lost.add('print setup');
	const [device, names] = [dataOf(DEVICE), dataOf(DEVICE_NAMES)];

	const events = partsOf(drawing, topBlock(drawing, EVENTS)).filter(({ type }) => type === EVENT).map((block) => ({ index: block.index, data: new Uint8Array(vsdBlockData(block)) }));
	const kept = events.filter(({ data }) => isEvent(data));
	if (kept.length < events.length) lost.add('events of add-ons');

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
		...(windows?.length ? { windows, ...(head && head.length >= FRAME + 4 ? { frame: head.slice(FRAME, FRAME + 4) } : {}) } : {}),
		...(known ? { solution } : {}),
	};
}
