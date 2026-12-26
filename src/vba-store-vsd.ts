/**
 * The macro project of a `.vsd` drawing. It is a compound file inside the
 * drawing's own stream, cut into blocks of 8192 bytes below a table of their own.
 *
 * @module vba-store-vsd
 */

import { VbaDocument } from './vba-document.js';
import { VbaError } from './vba-limits.js';
import { VBA_DOCUMENT_BASES } from './vba-project-create.js';
import type { VbaProject } from './vba-model.js';
import { readVbaProject } from './vba-project-read.js';
import { writeVbaProject } from './vba-project-write.js';
import { VsdEdit, vsdBlockData } from './vsd-edit.js';
import type { VsdBlock, VsdDrawingData } from './vsd-reader.js';

const TRAILER = 0x14;
const PROJECT = 0x0d;
const PART = 0x1f;
/** The pointer that is always near the end of the trailer, in front of the string table. */
const END_MARK = 0xff;
const PART_SIZE = 8192;
/** Bytes of the table in front of its pointers, and where they name the size of the project. */
const TABLE_HEAD = 0x18;
const TABLE_COUNTS = 12;
const MAX_PARTS = 8192;

const projectBlock = (drawing: VsdDrawingData): VsdBlock | undefined => drawing.blocks.find(({ type, parent }) => type === PROJECT && parent?.type === TRAILER);

/** The compound file of the project. */
function readParts(drawing: VsdDrawingData, table: VsdBlock): Uint8Array {
	const parts = drawing.blocks.filter(({ parent, type }) => parent === table && type === PART).sort((a, b) => a.index - b.index);
	const { bytes } = table;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	// Version 5 and older ones do not store the size; the last part is filled up.
	const size = drawing.version <= 5 ? parts.length * PART_SIZE : bytes.length >= TABLE_HEAD ? view.getUint32(8, true) : 0;
	if (parts.length > MAX_PARTS || parts.some(({ index }, at) => index !== at) || size > parts.reduce((sum, part) => sum + vsdBlockData(part).length, 0)) {
		throw new VbaError('malformed-storage', 'The parts of the macro project do not fit together');
	}
	const file = new Uint8Array(parts.length * PART_SIZE);
	parts.forEach((part, at) => file.set(vsdBlockData(part).subarray(0, PART_SIZE), at * PART_SIZE));
	return file.slice(0, size);
}

/** The macro project of a drawing of any version, if it has one. */
export function readVsdProject(drawing: VsdDrawingData): VbaProject | undefined {
	const table = projectBlock(drawing);
	return table && drawing.blocks.some(({ parent }) => parent === table) ? readVbaProject(readParts(drawing, table)) : undefined;
}

/** An empty table for the parts; its counts and pointers are filled in when they are added. */
function emptyTable(size: number, count: number): Uint8Array {
	const table = new Uint8Array(TABLE_HEAD + TABLE_COUNTS);
	const view = new DataView(table.buffer);
	view.setUint32(0, TABLE_HEAD + 4, true);
	view.setUint32(8, size, true);
	view.setUint16(12, count, true);
	view.setUint16(14, PART_SIZE, true);
	return table;
}

/** The drawing with the compound file of a project, or without a project. */
export function writeVsdProject(input: Uint8Array, file: Uint8Array | undefined): Uint8Array {
	const edit = new VsdEdit(input);
	const old = projectBlock(edit.drawing);
	const trailer = edit.drawing.blocks.find(({ type, parent }) => type === TRAILER && !parent)!;
	const table = edit.table(trailer);
	let index = old?.index;
	if (old) edit.removeBlock(old);
	if (file) {
		const count = Math.ceil(file.length / PART_SIZE);
		if (index === undefined) {
			const end = table.find(END_MARK) ?? table.length;
			index = table.isFree(end - 1) ? end - 1 : table.length;
		}
		const owner = edit.addBlock(trailer, index, PROJECT, 0x50, emptyTable(file.length, count));
		for (let part = 0; part < count; part++) {
			const data = new Uint8Array(PART_SIZE);
			data.set(file.subarray(part * PART_SIZE, (part + 1) * PART_SIZE));
			edit.addBlock(owner, part, PART, 0x42, data);
		}
	}
	return edit.apply();
}

/** What the drawing model lends to its macro project. */
export interface VsdVbaHost {
	drawing(): VsdDrawingData;
	edit(change: (file: Uint8Array) => Uint8Array): void;
}

export function vsdVba(host: VsdVbaHost): VbaDocument {
	return new VbaDocument({
		host: 'visio',
		renames: true,
		exists: () => projectBlock(host.drawing()) !== undefined,
		read: () => readVsdProject(host.drawing()),
		parts: (project) => {
			const module = project?.modules.find(({ kind }) => kind === 'document')?.name;
			return [{ owner: { kind: 'document' }, base: VBA_DOCUMENT_BASES.visioDocument, stem: 'ThisDocument', expected: true, ...(module === undefined ? {} : { module }) }];
		},
		write: (project) => {
			const file = project && writeVbaProject(project);
			host.edit((drawing) => writeVsdProject(drawing, file));
		},
	});
}
