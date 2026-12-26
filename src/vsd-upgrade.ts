/** Builds a version 11 drawing with the content of one of version 2 to 6.
 *
 * Tables, windows and settings are those of a new drawing. Pages, masters, styles and the sheets
 * of the drawing are built again from the records that the reader gives; the ids of pages,
 * masters, styles and shapes stay, while strings and fonts get new numbers. */
import { VbaError } from './vba-limits.js';
import { writeVbaProject } from './vba-project-write.js';
import { readVsdProject, writeVsdProject } from './vba-store-vsd.js';
import { listCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';
import { buildVsdStyles } from './vsd-create-styles.js';
import { newVsdDocumentSheets, writeVsdDrawing, type VsdNewPart } from './vsd-create.js';
import { dataView, readVsdChunks, type VsdChunk } from './vsd-chunks.js';
import { readVsdNameEntries, vsdBlockData, type VsdNameEntry } from './vsd-edit.js';
import { placeVsdInstances } from './vsd-instance-places.js';
import { newVsdMasterHead } from './vsd-masters.js';
import { vsdPageRoot } from './vsd-pages.js';
import { isVsdBareStream, readVsdDrawing, VsdError, type VsdBlock, type VsdDrawingData } from './vsd-reader.js';
import { joinBytes } from './vsd-records.js';
import { readVsdFonts } from './vsd-styles.js';
import { VsdFormats } from './vsd-format.js';
import { VsdPointerTable } from './vsd-table.js';
import { isUnusedVsdHeadings, upgradeVsdSettings } from './vsd-upgrade-settings.js';
import { noteVsdPointNames, VsdSheetUpgrade, type VsdSheetOwner, type VsdUpgradedStream, type VsdUpgradeMaps } from './vsd-upgrade-sheets.js';

const ROOT = 0x14;
const PAGES = 0x27;
const PAGE = 0x15;
const MASTERS = 0x1d;
const MASTER = 0x1e;
const STYLES = 0x1a;
const STYLE = 0x4a;
const DOCUMENT = 0x31;
const COLORS = 0x16;
const NAMES = 0xc9;
const STRING = 0x33;
const PAGE_SHEET = 0x46;
const WINDOWS = 0x29;
/** How many pages, masters, styles and strings there are. */
const COUNTS = 0xca;
const SHAPES = new Set([PAGE_SHEET, 0x47, 0x48, 0x4d, 0x4e]);
const NONE = 0xffffffff;
const UNNAMED = 0x11;
/** Offset of the background page in the first chunk of a page, behind the chunk's header. */
const BACK_PAGE = 19 + 8;
const LONGEST_FONT = 31;
/** Offsets in the head of the top table and of a master, which version 6 already has. */
const HEAD_SIZE = 252;
const DEFAULT_STYLES = 24;
const TIMES = [180, 225] as const;
const DATE = 0x28;
const MASTER_HEAD = 68;
/** Blocks of a master besides its sheets: icon, prompt, keywords and points of the icon. */
const MASTER_BLOCKS: ReadonlyMap<number, number> = new Map([
	[0x23, 0x42],
	[0x0a, 0x40],
	[0x2b, 0x42],
]);
/** The strings in the order of the language, as a tree. Visio 11 does without it. */
const SORTED_STRINGS = 0xca;
/** Blocks that a new drawing has its own version of, or that only say how the others are stored. */
const REBUILT = new Set([COLORS, 0x18, STYLES, MASTERS, PAGES, WINDOWS, DOCUMENT, SORTED_STRINGS, 0x32, 0x3f, 0x44, COUNTS]);
/** Blocks that are taken over: print setup, printer, events, headers and footers, and data of
 * programs. */
const SETTING_BLOCKS = new Set([0x26, 0x1b, 0x1c, 0x2e, 0xcb, 0xd1]);
/** The margins of headers and footers in drawings that have none. */
const UNUSED_HEADINGS = 0xbc;
/** Blocks that hold nothing in any sample, unless they are tables with something in them. */
const EMPTY = new Set([0x17, 0x20, 0x21, 0x24, 0x3d]);
const PROJECT = 'the VBA project';
const PROJECT_TABLE = 0x0d;
const TABLES: ReadonlyMap<number, string> = new Map([
	[0x17, 'embedded objects'],
]);
const PROPERTY_STREAMS = ['\u0005SummaryInformation', '\u0005DocumentSummaryInformation'];
/** The drawing itself, and what says which program saved it. */
/** Custom XML, which version 11 keeps in the same form. */
const CUSTOM_XML = 'MsoDataStore';
const KNOWN_STREAMS = new Set(['VisioDocument', 'VisioInformation', '\u0001CompObj', '\u0001Ole', '\u0003ObjInfo']);
const SETTINGS = 'drawing settings of an unknown kind';

/** Strings of the new drawing, each of them once. */
class Strings {
	readonly texts: string[] = [];
	readonly #places = new Map<string, number>();

	add(text: string): number {
		let index = this.#places.get(text);
		if (index === undefined) {
			index = this.texts.push(text) - 1;
			this.#places.set(text, index);
		}
		return index;
	}
}

const childrenOf = (drawing: VsdDrawingData, type: number): VsdBlock[] =>
	drawing.blocks.filter(({ parent }) => parent?.type === type && !parent.parent?.parent);

const topBlock = (drawing: VsdDrawingData, type: number): VsdBlock | undefined =>
	drawing.blocks.find((block) => block.type === type && block.parent?.type === ROOT);

function namesOf(blocks: readonly VsdBlock[]): Map<number, VsdNameEntry> {
	const block = blocks.find(({ type }) => type === NAMES);
	return new Map((block ? readVsdNameEntries(vsdBlockData(block)) : []).map((entry) => [entry.owner, entry]));
}

/** Take masters out that cannot be read; shapes made from them keep the cells of their own. */
function dropDamagedMasters(drawing: VsdDrawingData, lost: Set<string>): void {
	const damaged = new Set(drawing.masters.filter(({ issue }) => issue).map(({ id }) => id));
	if (!damaged.size) return;
	lost.add('damaged masters');
	const gone = (block: VsdBlock | undefined): boolean =>
		!!block && ((block.type === MASTER && damaged.has(block.index)) || gone(block.parent));
	drawing.blocks = drawing.blocks.filter((block) => !gone(block));
	drawing.masters = drawing.masters.filter(({ id }) => !damaged.has(id));
}

/** Every string that names a row, a sheet or anything else. */
function namedStrings(drawing: VsdDrawingData): Set<number> {
	const named = new Set<number>();
	const add = (data: Uint8Array): void => {
		for (const { name, universal } of readVsdNameEntries(data)) named.add(name).add(universal);
	};
	for (const block of drawing.blocks) {
		if (block.type === NAMES) add(vsdBlockData(block));
		else if ([8, 12, 13].includes(block.format >>> 4)) {
			for (const chunk of readVsdChunks(block.bytes)) {
				if (chunk.type === NAMES) add(block.bytes.subarray(chunk.start, chunk.start + chunk.length));
			}
		}
	}
	return named;
}

/** Colours of the drawing; records name them by their place. */
function colorsOf(drawing: VsdDrawingData): number[] {
	const block = topBlock(drawing, COLORS);
	if (!block) throw new VsdError('missing-colors');
	const data = vsdBlockData(block);
	const count = Math.min(data[2] ?? 0, Math.max(0, data.length - 4) >>> 2);
	return Array.from({ length: count }, (_, i) => (data[4 + i * 4]! << 16) | (data[5 + i * 4]! << 8) | data[6 + i * 4]!);
}

/** Fonts by their new number. The first three are those that every drawing has. */
function fontsOf(drawing: VsdDrawingData, lost: Set<string>): { names: (string | undefined)[]; map: (id: number) => number } {
	const names: (string | undefined)[] = [undefined, 'Arial', 'Symbol', 'Wingdings'];
	const places = new Map<number, number>();
	for (const { id, name } of readVsdFonts(drawing, new VsdFormats(drawing))) {
		if (!name) continue;
		if (name.length > LONGEST_FONT) lost.add('ends of long font names');
		const kept = name.slice(0, LONGEST_FONT);
		const known = names.findIndex((other) => other?.toLowerCase() === kept.toLowerCase());
		places.set(id, known < 0 ? names.push(kept) - 1 : known);
	}
	return {
		names,
		map: (id) => {
			const place = places.get(id);
			if (place === undefined) lost.add('fonts that the drawing does not name, now Arial');
			return place ?? 1;
		},
	};
}

/** Ids of the styles of new text, lines, fills and guides. */
function defaultStyles(root: Uint8Array, styles: ReadonlySet<number>, guide: number | undefined): number[] {
	const normal = styles.has(3) ? 3 : 0;
	const stored = root.length >= HEAD_SIZE ? Array.from({ length: 4 }, (_, i) => dataView(root).getUint32(DEFAULT_STYLES + i * 4, true)) : [];
	return [normal, normal, normal, guide ?? normal].map((style, i) => (styles.has(stored[i] ?? NONE) ? stored[i]! : style));
}

function masterHead(id: number, block: VsdBlock): Uint8Array {
	const old = vsdBlockData(block);
	const view = dataView(old);
	if (old.length < MASTER_HEAD || view.getUint32(0, true) < MASTER_HEAD) {
		return newVsdMasterHead(id, globalThis.crypto.getRandomValues(new Uint8Array(16)));
	}
	// Its unique id is stored in two halves, the last one first.
	const base = joinBytes([old.subarray(56, 60), old.subarray(52, 56), old.subarray(32, 40)]);
	return newVsdMasterHead(id, base, [0, 1, 2, 3].map((i) => view.getUint16(40 + i * 2, true)));
}

function order(blocks: readonly VsdBlock[], table: VsdBlock | undefined): number[] {
	const known = new Set(blocks.map(({ index }) => index));
	const stored = table ? new VsdPointerTable(table).order.filter((index) => known.has(index)) : [];
	return [...new Set([...stored, ...known])];
}

/** What stands beside the drawing in the file, and what the drawing has blocks of. */
function noteLost(input: Uint8Array, drawing: VsdDrawingData, lost: Set<string>): CompoundFileNode[] {
	const filled = new Set(drawing.blocks.map(({ parent }) => parent));
	for (const block of drawing.blocks) {
		const { type, parent } = block;
		if (parent?.type !== ROOT || parent.parent || REBUILT.has(type) || SETTING_BLOCKS.has(type) || type === PROJECT_TABLE) continue;
		const table = TABLES.has(type) || EMPTY.has(type);
		if (type === UNUSED_HEADINGS && isUnusedVsdHeadings(vsdBlockData(block))) continue;
		if (table ? filled.has(block) : block.bytes.some(Boolean)) lost.add(TABLES.get(type) ?? SETTINGS);
	}
	const others: CompoundFileNode[] = [];
	const { nodes } = isVsdBareStream(input) ? { nodes: [] } : listCompoundFile(input);
	for (const node of nodes) {
		const { path, data } = node;
		if (path[0] === CUSTOM_XML) others.push(node);
		if (!data || path[0] === CUSTOM_XML || (path.length === 1 && KNOWN_STREAMS.has(path[0]!))) continue;
		if (path.length === 1 && PROPERTY_STREAMS.includes(path[0]!)) others.push({ path, data: new Uint8Array(data) });
		else lost.add('other streams of the file');
	}
	return others;
}

const ownerOf = (block: VsdBlock): VsdSheetOwner => `${block.type === PAGE ? 'page' : 'master'} ${block.index}`;

function headers(block: VsdBlock): VsdChunk[] {
	return readVsdChunks(block.bytes);
}

/** Bytes of a new drawing with the content of an old one, and what does not come across. */
export function upgradeVsdDrawing(input: Uint8Array): { bytes: Uint8Array; lost: string[] } {
	const drawing = readVsdDrawing(input, true);
	if (drawing.version === 11) throw new VsdError('current-version');
	const lost = new Set<string>();
	dropDamagedMasters(drawing, lost);
	const others = noteLost(input, drawing, lost);
	const formats = new VsdFormats(drawing);
	const strings = new Strings();
	strings.add('');
	const texts = new Map(drawing.blocks.filter(({ type }) => type === STRING).map(({ index }) => [index, formats.string(index)]));
	const fonts = fontsOf(drawing, lost);
	const styleBlock = topBlock(drawing, STYLES);
	if (!styleBlock) throw new VsdError('missing-styles');
	const styleChunks = headers(styleBlock).filter(({ type }) => type === STYLE);
	const styles = new Set(styleChunks.map(({ id }) => id));
	const masterTable = topBlock(drawing, MASTERS);
	const masterParts = childrenOf(drawing, MASTERS);
	const masters = masterParts.filter(({ type }) => type === MASTER);
	const legacy5 = drawing.version < 6;
	const pageParts = childrenOf(drawing, PAGES);
	const pageBlocks = pageParts.filter(({ type }) => type === PAGE);
	const pointNames = new Map<string, boolean>();
	for (const block of pageBlocks) noteVsdPointNames(block.bytes, ownerOf(block), pointNames);
	for (const block of drawing.blocks) if (block.parent?.type === MASTER && SHAPES.has(block.type)) noteVsdPointNames(block.bytes, ownerOf(block.parent), pointNames);
	const maps: VsdUpgradeMaps = {
		string: (index) => {
			const text = texts.get(index);
			return text ? strings.add(text) : undefined;
		},
		named: namedStrings(drawing),
		font: fonts.map,
		styles,
		masters: new Set(masters.map(({ index }) => index)),
		lost,
		plainNames: legacy5,
		pointNames,
		rowName: (index) => /^Row_\d+$/.test(texts.get(index) ?? ''),
	};
	const upgrade = (block: VsdBlock, owner: VsdBlock): VsdUpgradedStream => new VsdSheetUpgrade(maps, ownerOf(owner)).sheets(block.bytes);
	const part = (block: VsdBlock, names: ReadonlyMap<number, VsdNameEntry>, streams: readonly VsdUpgradedStream[], title: string): VsdNewPart => {
		const entry = names.get(block.index);
		const name = (entry && maps.string(entry.name)) ?? strings.add(uniqueName(names, texts, title, block.index));
		const universal = (entry && maps.string(entry.universal)) ?? name;
		// Version 5 does not say which names Visio made up.
		const invented = !entry || (legacy5 && new RegExp(`^${title}\\d+$`).test(strings.texts[name]!));
		const flag = invented ? UNNAMED : legacy5 ? 0 : entry.flag;
		return {
			index: block.index,
			name: { name, universal, owner: block.index, flag },
			strings: [...new Set([...streams.flatMap((stream) => stream.strings), name, universal])],
			fonts: [...new Set(streams.flatMap((stream) => stream.fonts))],
		};
	};

	const guide = guideStyle(styleBlock, texts);
	const preset = buildVsdStyles(1, 0);
	const upgradedStyles = new VsdSheetUpgrade(maps).styles(styleBlock.bytes, preset);

	const pageTable = topBlock(drawing, PAGES);
	const pageNames = namesOf(pageParts);
	const { print, ...settings } = upgradeVsdSettings(drawing, new Set(pageBlocks.map(({ index }) => index)), lost);
	const pages = pageBlocks.map((block) => {
		const data = drawing.pages.find(({ id }) => id === block.index);
		if (!data) throw new VsdError('missing-page');
		const stream = new VsdSheetUpgrade(maps, ownerOf(block), print).sheets(block.bytes);
		const { width = 8.5, height = 11, background } = data;
		const root = headers(block).find(({ type }) => type === PAGE);
		const next = Math.max(root?.list ?? 1, 1, ...data.shapes.map(({ id }) => id + 1));
		const first = vsdPageRoot(width, height, next);
		const back = root && root.length >= 12 ? dataView(block.bytes).getUint32(root.start + 8, true) : NONE;
		dataView(first).setUint32(BACK_PAGE, pageBlocks.some(({ index }) => index === back) ? back : NONE, true);
		return { ...part(block, pageNames, [stream], 'Page-'), stream: joinBytes([first, placeVsdInstances(stream.bytes)]), background, width, height };
	});
	const foreground = new Set(pages.filter(({ background }) => !background).map(({ index }) => index));
	const pageOrder = order(pageBlocks, pageTable).filter((index) => foreground.has(index));
	const window = settings.windows?.find(({ page }) => page !== undefined);
	const shown = pages.find(({ index }) => index === (window?.page ?? pageOrder[0]));
	if (!shown) throw new VsdError('last-page');

	const masterNames = namesOf(masterParts);
	const newMasters = masters.map((block) => {
		const streams: VsdUpgradedStream[] = [];
		const blocks = drawing.blocks
			.filter(({ parent }) => parent === block)
			.flatMap((child) => {
				const { index, type } = child;
				if (SHAPES.has(type)) {
					const stream = upgrade(child, block);
					streams.push(stream);
					return [{ index, type: headerType(stream.bytes), format: 0xd2, data: placeVsdInstances(stream.bytes) }];
				}
				const format = MASTER_BLOCKS.get(type);
				if (format !== undefined) return [{ index, type, format, data: new Uint8Array(vsdBlockData(child)) }];
				if (type !== 0x3f && type !== 0x44) lost.add('embedded objects');
				return [];
			});
		return { ...part(block, masterNames, streams, 'Master.'), head: masterHead(block.index, block), blocks };
	});
	const masterOrder = order(masters, masterTable);

	const sheetBlock = topBlock(drawing, DOCUMENT);
	const sheets = sheetBlock
		? new VsdSheetUpgrade(maps).document(sheetBlock.bytes)
		: ((names) => ({ bytes: newVsdDocumentSheets(names[0]!, names[1]!), strings: names, fonts: [] }))(
				['TheDoc', 'Gesture Format'].map((text) => strings.add(text)),
			);

	const root = vsdBlockData(drawing.blocks.find(({ parent }) => !parent)!);
	const times = root.length >= HEAD_SIZE && [0, 9, 18, 27, 36].every((at) => root[TIMES[0] + at] === DATE) ? root.slice(...TIMES) : undefined;
	const built = writeVsdDrawing(
		{
			strings: strings.texts,
			fonts: fonts.names,
			colors: colorsOf(drawing),
			styles: upgradedStyles.bytes,
			styleUses: [upgradedStyles.strings, upgradedStyles.fonts],
			defaults: defaultStyles(root, styles, guide),
			sheets: sheets.bytes,
			sheetUses: [sheets.strings, sheets.fonts],
			masters: [...newMasters].sort((a, b) => masterOrder.indexOf(a.index) - masterOrder.indexOf(b.index)),
			pages,
			order: pageOrder,
			view: [shown.width, shown.height, shown.index],
			...(times ? { times } : {}),
			settings,
		},
		others,
	);
	const bytes = withProject(drawing, built, lost);
	return { bytes, lost: [...lost].sort() };
}

/** The new drawing with the macro project of the old one, which has the same form in every version. */
function withProject(old: VsdDrawingData, drawing: Uint8Array, lost: Set<string>): Uint8Array {
	try {
		const project = readVsdProject(old);
		return project ? writeVsdProject(drawing, writeVbaProject(project)) : drawing;
	} catch (error) {
		if (!(error instanceof VbaError)) throw error;
		lost.add(PROJECT);
		return drawing;
	}
}

const headerType = (bytes: Uint8Array): number => dataView(bytes).getUint32(0, true);

/** A name that no other page or master has. */
function uniqueName(names: ReadonlyMap<number, VsdNameEntry>, texts: ReadonlyMap<number, string | undefined>, title: string, index: number): string {
	const taken = new Set([...names.values()].map(({ name }) => texts.get(name)?.toLowerCase()));
	for (let number = index + 1; ; number++) {
		const name = `${title}${number}`;
		if (!taken.has(name.toLowerCase())) return name;
	}
}

/** Id of the style that guides have. */
function guideStyle(block: VsdBlock, texts: ReadonlyMap<number, string | undefined>): number | undefined {
	for (const chunk of headers(block)) {
		if (chunk.type !== NAMES) continue;
		const data = block.bytes.subarray(chunk.start, chunk.start + chunk.length);
		return readVsdNameEntries(data).find(({ name }) => texts.get(name)?.toLowerCase() === 'guide')?.owner;
	}
	return undefined;
}
