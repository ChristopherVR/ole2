/** Text fields of a binary Visio v11 shape: a formula whose result stands in the text.
 *
 * The text holds U+FFFC for each field, and the field rows are in the order of those characters. */
import { storeVsdNamedFormula, readVsdNamedCell, vsdFieldText } from './vsd-cell-edit.js';
import { readVsdListIds, removeVsdChunk, replaceVsdListIds, type VsdSplice } from './vsd-chunks.js';
import { VsdEdit } from './vsd-edit.js';
import { addVsdShapeList, moveVsdReferences } from './vsd-geometry-edit.js';
import { VsdError } from './vsd-reader.js';
import { u32, vsdList } from './vsd-records.js';
import { editVsdSheets, newVsdRecord, type VsdPageSheets } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';
import { VsdPageChunks } from './vsd-structure.js';
import { editVsdText, VSD_FIELD_CHARACTER } from './vsd-text.js';

const LIST = 0x66;
const RECORD = 0xa1;
const SECTION = 8;
const MAX_FIELDS = 10_000;
/** Numbered formats: a number as it is, and text as it is. */
const FORMAT_NUMBER = 0;
const FORMAT_TEXT = 37;
/** A custom formula, among the categories of Visio's Field dialog. */
const CUSTOM = 0xff;
/** Place in a record of what the Field dialog shows: category, code and format. */
const [KIND, KIND_END] = [28, 31];

export interface VsdTextField {
	/** Place of the field's U+FFFC in the shape's text. */
	readonly position: number;
	readonly formula: string;
	/** Number format: a picture such as `"0.00 u"`, or `FIELDPICTURE(n)`. */
	readonly format: string;
	/** What the field shows; absent when that depends on the system. */
	readonly text?: string;
}

export interface VsdFieldChanges {
	readonly formula?: string;
	/** A picture such as `0.00 u`, or the number of one of Visio's own formats. */
	readonly format?: string | number;
}

const cellName = (cell: 'Value' | 'Format', index: number): string =>
	`Fields.${cell}${index ? `[${index + 1}]` : ''}`;

function positions(text: string): number[] {
	return [...text.matchAll(new RegExp(VSD_FIELD_CHARACTER, 'g'))].map(({ index }) => index);
}

/** Fields of a shape, or of the master that supplies its text. */
export function readVsdFields(sheets: VsdPageSheets, shapeId: number): readonly VsdTextField[] {
	const sheet = sheets.get(shapeId);
	const text = sheet.shape.text ?? sheet.master?.shape.text ?? '';
	return Object.freeze(
		positions(text).map((position, index) => {
			const shown = vsdFieldText(sheets, sheet, index);
			return Object.freeze({
				position,
				formula: readVsdNamedCell(sheets, shapeId, cellName('Value', index)).formula,
				format: readVsdNamedCell(sheets, shapeId, cellName('Format', index)).formula,
				...(shown === undefined ? {} : { text: shown }),
			});
		}),
	);
}

function newField(): Uint8Array {
	const data = new Uint8Array(54);
	data[7] = 0x20;
	data[17] = 0xe8;
	data.set(u32(0xfffffffd), 18);
	data[29] = CUSTOM;
	data.set([1, 0xfa, 0x04], 51);
	return data;
}

/** Format cell as a formula. */
function formatFormula(format: unknown): string {
	if (typeof format === 'number' && Number.isInteger(format) && format >= 0 && format <= 0xff) {
		return `FIELDPICTURE(${format})`;
	}
	if (typeof format !== 'string') throw new VsdError('invalid-field-format');
	return `"${format.replaceAll('"', '""')}"`;
}

function store(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	index: number,
	{ formula, format }: VsdFieldChanges,
): void {
	const { id } = sheet.shape;
	if (formula !== undefined) storeVsdNamedFormula(sheets, id, cellName('Value', index), formula);
	if (format === undefined) return;
	storeVsdNamedFormula(sheets, id, cellName('Format', index), formatFormula(format));
	const record = sheet.own({ section: SECTION, row: index, cell: 0 })!;
	const data = new Uint8Array(sheet.data(record));
	data.set([0, CUSTOM, typeof format === 'number' ? format : 0], 28);
	sheet.update(record, data);
}

/** Give a shape the text and the fields that it shows from its master; undefined when there are no
 * fields. As in Visio, they follow the master no longer. */
function ownFields(input: Uint8Array, pageId: number, shapeId: number): Uint8Array | undefined {
	let text = '';
	let fields: (VsdTextField & { readonly kind: Uint8Array })[] = [];
	editVsdSheets(input, pageId, (sheets) => {
		const { master } = sheets.get(shapeId);
		text = master?.shape.text ?? '';
		if (!text.includes(VSD_FIELD_CHARACTER)) return;
		fields = readVsdFields(sheets, shapeId).map((field, row) => {
			const record = master!.own({ section: SECTION, row, cell: 0 });
			if (!record) throw new VsdError('missing-field');
			return { ...field, kind: new Uint8Array(master!.data(record).subarray(KIND, KIND_END)) };
		});
	});
	if (!fields.length) return undefined;
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find(({ id }) => id === shapeId)!;
	const chunks = new VsdPageChunks(page);
	const list = chunks.own(chunks.header(shape)).find(({ type }) => type === LIST);
	// An instance of another size keeps results of the master's fields in records of its own.
	const cached = !!list && readVsdListIds(chunks.bytes, list).ids.length === fields.length;
	if (list && !cached) throw new VsdError('text-field-count');
	const bare = text.replaceAll(VSD_FIELD_CHARACTER, '') || '\n';
	edit.splice(chunks.block, ...editVsdText(shape, cached ? text : bare, { fields: true }));
	let bytes = edit.apply();
	const formats = fields.map(({ format }) => {
		const known = /^FIELDPICTURE\((\d+)\)$/.exec(format);
		if (known) return Number(known[1]);
		if (!/^"(?:[^"]|"")*"$/.test(format)) throw new VsdError('inherited-text-field');
		return format.slice(1, -1).replaceAll('""', '"');
	});
	if (cached) {
		bytes = editVsdSheets(bytes, pageId, (sheets) => {
			const sheet = sheets.get(shapeId);
			fields.forEach(({ formula }, row) => store(sheets, sheet, row, { formula, format: formats[row]! }));
		});
	} else {
		fields.forEach(({ position, formula }, row) => {
			({ bytes } = insertVsdField(bytes, pageId, shapeId, position, formula, formats[row]));
		});
	}
	return editVsdSheets(bytes, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		fields.forEach(({ kind }, row) => {
			const record = sheet.own({ section: SECTION, row, cell: 0 })!;
			const data = new Uint8Array(sheet.data(record));
			data.set(kind, KIND);
			sheet.update(record, data);
		});
	});
}

/** Put a new field into a shape's text and return its place among the fields. */
export function insertVsdField(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	position: number,
	formula: string,
	format?: string | number,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find(({ id }) => id === shapeId);
	if (!shape) throw new VsdError('missing-shape');
	if (shape.text === undefined) {
		const owned = ownFields(input, pageId, shapeId);
		if (owned) return insertVsdField(owned, pageId, shapeId, position, formula, format);
	}
	// A shape without a text of its own shows its master's, which it keeps around the field.
	let inherited = '';
	if (shape.text === undefined) {
		editVsdSheets(input, pageId, (sheets) => {
			inherited = sheets.get(shapeId).master?.shape.text ?? '';
		});
	}
	const from = (shape.text ?? inherited) || '\n';
	if (!Number.isInteger(position) || position < 0 || position >= from.length) {
		throw new VsdError('invalid-text-position');
	}
	const chunks = new VsdPageChunks(page);
	const header = chunks.header(shape);
	const own = chunks.own(header);
	const list = own.find(({ type }) => type === LIST);
	const { ids } = list ? readVsdListIds(chunks.bytes, list) : { ids: [] };
	const index = positions(from.slice(0, position)).length;
	if (ids.length !== positions(from).length) throw new VsdError('text-field-count');
	if (ids.length >= MAX_FIELDS) throw new VsdError('text-field-budget');
	const next = `${from.slice(0, position)}${VSD_FIELD_CHARACTER}${from.slice(position)}`;
	const splices: VsdSplice[] = [];
	if (list) {
		const order = [...ids.slice(0, index), list.list, ...ids.slice(index)];
		const end = chunks.below(list).at(-1)?.end ?? list.end;
		splices.push(
			replaceVsdListIds(chunks.bytes, list, order, list.list + 1),
			{ offset: end, remove: 0, insert: newVsdRecord(RECORD, list.list, newField(), list.level + 1) },
			...moveVsdReferences(
				chunks,
				shapeId,
				{ covers: (section) => section === SECTION, reason: 'referenced-field' },
				(section, row) => ({ section, row: row < index ? row : row + 1 }),
				new Set(),
			),
		);
		edit.splice(chunks.block, ...splices, ...editVsdText(shape, next, { fields: true }));
	} else {
		// A new text and a new list would both change the header, so the text goes first.
		edit.splice(chunks.block, ...editVsdText(shape, next, { fields: true }));
		const texted = new VsdEdit(edit.apply());
		const target = texted.page(pageId);
		const parts = new VsdPageChunks(target);
		const head = parts.header(target.shapes.find(({ id }) => id === shapeId)!);
		const level = head.level + 1;
		texted.splice(
			parts.block,
			...addVsdShapeList(
				parts,
				head,
				concat(
					vsdList(LIST, head.list, level, [0], 1),
					newVsdRecord(RECORD, 0, newField(), level + 1),
				),
			),
		);
		return finish(texted.apply(), pageId, shapeId, index, formula, format);
	}
	return finish(edit.apply(), pageId, shapeId, index, formula, format);
}

const concat = (a: Uint8Array, b: Uint8Array): Uint8Array => {
	const output = new Uint8Array(a.length + b.length);
	output.set(a);
	output.set(b, a.length);
	return output;
};

function finish(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
	formula: string,
	format: string | number | undefined,
): { bytes: Uint8Array; id: number } {
	const bytes = editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		store(sheets, sheet, index, { formula });
		const { value } = readVsdNamedCell(sheets, shapeId, cellName('Value', index));
		const standard = typeof value === 'string' ? FORMAT_TEXT : FORMAT_NUMBER;
		store(sheets, sheet, index, { format: format ?? standard });
	});
	return { bytes, id: index };
}

/** Change the formula or the format of a field. */
export function editVsdField(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
	changes: VsdFieldChanges,
): Uint8Array {
	const { formula, format } = { ...changes };
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		if (!Number.isInteger(index) || !sheet.own({ section: SECTION, row: index, cell: 0 })) {
			throw new VsdError('missing-field');
		}
		store(sheets, sheet, index, {
			...(formula === undefined ? {} : { formula }),
			...(format === undefined ? {} : { format }),
		});
	});
}

/** Take a field out of the text. Refused while a formula reads it. */
export function deleteVsdField(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find(({ id }) => id === shapeId);
	if (!shape) throw new VsdError('missing-shape');
	const text = shape.text ?? '';
	const position = positions(text)[index];
	const chunks = new VsdPageChunks(page);
	const list = chunks.own(chunks.header(shape)).find(({ type }) => type === LIST);
	const { ids } = list ? readVsdListIds(chunks.bytes, list) : { ids: [] };
	const row = list && chunks.below(list).find(({ id, type }) => type === RECORD && id === ids[index]);
	if (position === undefined || !list || !row) throw new VsdError('missing-field');
	edit.splice(
		chunks.block,
		...moveVsdReferences(
			chunks,
			shapeId,
			{ covers: (section) => section === SECTION, reason: 'referenced-field' },
			(section, at) => (at === index ? undefined : { section, row: at < index ? at : at - 1 }),
			new Set([row]),
		),
		replaceVsdListIds(chunks.bytes, list, ids.filter((id) => id !== row.id)),
		removeVsdChunk(row),
		...editVsdText(shape, text.slice(0, position) + text.slice(position + 1), { fields: true }),
	);
	return edit.apply();
}
