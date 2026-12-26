/** Adds, renames and deletes layers of a page, and puts shapes on them. */
import { storeVsdFormulaText } from './vsd-cell-edit.js';
import { vsdChunkData } from './vsd-cells.js';
import {
	readVsdChunks,
	readVsdListIds,
	replaceVsdChunkData,
	replaceVsdListIds,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { validateVsdName, VsdEdit } from './vsd-edit.js';
import { firstVsdString, VsdFormats } from './vsd-format.js';
import { readVsdDrawing, VsdError } from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	joinBytes,
	u32,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
} from './vsd-records.js';
import { editVsdSheets, insertVsdProperty, newVsdRecord } from './vsd-shape-edit.js';
import { findVsdMaster } from './vsd-sheet.js';
import { VsdPageChunks, vsdShapeTree } from './vsd-structure.js';

const LAYERS = 0x6f;
const LAYER = 0xa8;
const LAYER_SECTION = 0xf1;
const MEMBERSHIP = 0xa7;
const DELETED = 13;
const MAX_LAYERS = 1_000;
const NONE = 0xfffffffd;

/** A deleted layer keeps its number, which shapes refer to, but has no name. */
export function isDeletedVsdLayer(data: Uint8Array): boolean {
	return data[DELETED] === 1;
}

function layerData(name: string, deleted: boolean): Uint8Array {
	const text = code.text(name);
	return joinBytes([
		u32(NONE, NONE),
		// No colour; then the status and the visible, print, active, lock, snap and glue switches.
		Uint8Array.of(0xff, 0, 0, 0, 0),
		deleted ? Uint8Array.of(1, 0, 0, 0, 0, 0, 0) : Uint8Array.of(0, 1, 1, 0, 0, 1, 1),
		u32(NONE, 0),
		Uint8Array.of(1, 0xfc, 0x0b, 0, 0),
		vsdFormula(0, text),
		vsdFormula(1, code.text('')),
		vsdFormula(10, text),
	]);
}

function openLayers(input: Uint8Array, pageId: number) {
	const edit = new VsdEdit(input);
	const chunks = new VsdPageChunks(edit.page(pageId));
	const list = chunks.below(chunks.sheet).find((chunk) => chunk.type === LAYERS);
	const layers = list ? chunks.below(list).filter((chunk) => chunk.type === LAYER) : [];
	return { edit, chunks, list, layers };
}

function checkName(
	chunks: VsdPageChunks,
	layers: readonly VsdChunk[],
	name: unknown,
	except?: number,
): asserts name is string {
	validateVsdName(name);
	const lower = name.toLowerCase();
	const taken = layers.some((layer) => {
		const data = vsdChunkData(chunks.bytes, layer);
		if (layer.id === except || isDeletedVsdLayer(data)) return false;
		return firstVsdString(LAYER, data, 0)?.toLowerCase() === lower;
	});
	if (taken) throw new VsdError('duplicate-name');
}

/** Add a visible, printable layer and return its number. */
export function addVsdLayer(
	input: Uint8Array,
	pageId: number,
	name: string,
	data: Uint8Array = layerData(name, false),
): { bytes: Uint8Array; id: number } {
	const { edit, chunks, list, layers } = openLayers(input, pageId);
	checkName(chunks, layers, name);
	if (layers.length >= MAX_LAYERS) throw new VsdError('layer-budget');
	const { sheet, bytes, block } = chunks;
	const id = list?.list ?? 0;
	if (list) {
		const { ids } = readVsdListIds(bytes, list);
		edit.splice(
			block,
			replaceVsdListIds(bytes, list, [...ids, id], id + 1),
			{
				offset: chunks.below(list).at(-1)?.end ?? list.end,
				remove: 0,
				insert: newVsdRecord(LAYER, id, data, list.level + 1),
			},
		);
	} else {
		const level = sheet.level + 1;
		const { ids } = readVsdListIds(bytes, sheet);
		edit.splice(
			block,
			chunks.addList(replaceVsdListIds(bytes, sheet, ids, sheet.list + 1)),
			{
				offset: chunks.below(sheet).at(-1)?.end ?? sheet.end,
				remove: 0,
				insert: joinBytes([
					vsdList(LAYERS, sheet.list, level, [0]),
					newVsdRecord(LAYER, 0, data, level + 1),
				]),
			},
		);
	}
	return { bytes: quoteName(edit.apply(), pageId, id, name), id };
}

function findLayer(layers: readonly VsdChunk[], bytes: Uint8Array, index: number): VsdChunk {
	const layer = layers.find((chunk) => chunk.id === index);
	if (!layer || isDeletedVsdLayer(vsdChunkData(bytes, layer))) throw new VsdError('missing-layer');
	return layer;
}

export function renameVsdLayer(
	input: Uint8Array,
	pageId: number,
	index: number,
	name: string,
): Uint8Array {
	const { edit, chunks, layers } = openLayers(input, pageId);
	const layer = findLayer(layers, chunks.bytes, index);
	checkName(chunks, layers, name, index);
	const data = vsdChunkData(chunks.bytes, layer);
	const next = changeVsdRecordLinks(LAYER, data, {
		// Cells 0 and 10 hold the local and the universal name.
		formula: ({ cell, bytes }) =>
			cell === 0 || cell === 10 ? joinBytes([code.text(name), code.end]) : bytes,
	});
	edit.splice(chunks.block, replaceVsdChunkData(chunks.bytes, layer, next));
	return quoteName(edit.apply(), pageId, index, name);
}

/** A text with quotation marks is kept in the page's list of texts as well. */
function quoteName(input: Uint8Array, pageId: number, row: number, name: string): Uint8Array {
	if (!name.includes('"')) return input;
	return editVsdSheets(input, pageId, (sheets) => {
		for (const cell of [0, 10]) {
			const address = { section: LAYER_SECTION, row, cell };
			storeVsdFormulaText(sheets, sheets.get(0), address, `"${name.replaceAll('"', '""')}"`);
		}
	});
}

const memberData = (indexes: readonly number[]): Uint8Array =>
	joinBytes([u32(NONE), Uint8Array.of(1, 0), vsdFormula(0, code.text(indexes.join(';')))]);

/** Delete a layer. Its shapes stay, without this layer. */
export function deleteVsdLayer(input: Uint8Array, pageId: number, index: number): Uint8Array {
	const { edit, chunks, layers } = openLayers(input, pageId);
	const layer = findLayer(layers, chunks.bytes, index);
	const splices: VsdSplice[] = [
		replaceVsdChunkData(chunks.bytes, layer, layerData('', true)),
	];
	for (const chunk of chunks.chunks) {
		if (chunk.type !== MEMBERSHIP) continue;
		const members = readMembers(vsdChunkData(chunks.bytes, chunk));
		if (!members.includes(index)) continue;
		const rest = members.filter((member) => member !== index);
		splices.push(replaceVsdChunkData(chunks.bytes, chunk, memberData(rest)));
	}
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

function readMembers(data: Uint8Array): number[] {
	const text = firstVsdString(MEMBERSHIP, data, 0);
	return text ? text.split(';').map(Number).filter(Number.isInteger) : [];
}

/** Put a shape on exactly the given layers. */
export function setVsdShapeLayers(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	indexes: readonly number[],
): Uint8Array {
	return storeMembers(input, pageId, shapeId, [...new Set(indexes)].sort((a, b) => a - b));
}

function storeMembers(input: Uint8Array, pageId: number, shapeId: number, members: readonly number[]): Uint8Array {
	const { chunks, layers } = openLayers(input, pageId);
	for (const index of members) findLayer(layers, chunks.bytes, index);
	const data = memberData(members);
	if (data.length > 255 * 2) throw new VsdError('string-length');
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		const stored = sheet.first(MEMBERSHIP);
		if (!stored && !members.length && !sheet.master?.first(MEMBERSHIP)) return;
		sheets.blockEdits.set(
			sheet.block,
			stored
				? [replaceVsdChunkData(sheet.block.bytes, stored, data)]
				: insertVsdProperty(sheet, MEMBERSHIP, data),
		);
	});
}

/** Put the shapes of a new master instance on the layers of the page that have the names of their
 * layers in the master. Layers that the page does not have yet are added, as in Visio. */
export function joinVsdMasterLayers(
	{ bytes: input, id }: { readonly bytes: Uint8Array; readonly id: number },
	pageId: number,
): { bytes: Uint8Array; id: number } {
	const drawing = readVsdDrawing(input);
	const page = drawing.pages.find((item) => item.id === pageId)!;
	const formats = new VsdFormats(drawing);
	let bytes = input;
	for (const shape of vsdShapeTree(page, id)) {
		const sheet = findVsdMaster(drawing, shape, page.shapes);
		const indexes = sheet ? formats.layerIndexes(sheet) : [];
		const master = drawing.masters.find((item) => item.shapes.some(({ headerRecord }) => headerRecord === sheet?.shape.headerRecord));
		const record = master?.sheetRecord;
		if (!indexes.length || !record) continue;
		const known = formats.layers(record);
		const chunks = readVsdChunks(record.block.bytes);
		const members = indexes.flatMap((index) => {
			const layer = known.find((item) => item.index === index);
			const chunk = chunks.find((item) => item.type === LAYER && item.id === index);
			if (!layer?.name || !chunk) return [];
			const current = readVsdDrawing(bytes);
			const present = new VsdFormats(current)
				.layers(current.pages.find((item) => item.id === pageId)!.sheetRecord)
				.find(({ name }) => name.toLowerCase() === layer.name.toLowerCase());
			if (present) return [present.index];
			const added = addVsdLayer(bytes, pageId, layer.name, vsdChunkData(record.block.bytes, chunk));
			bytes = added.bytes;
			return [added.id];
		});
		bytes = storeMembers(bytes, pageId, shape.id, [...new Set(members)]);
	}
	return { bytes, id };
}
