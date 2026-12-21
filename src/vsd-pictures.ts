/** Embedded bitmaps: which formats Visio stores as they are, and how to replace one. */
import { vsdChunkData } from './vsd-cells.js';
import { dataView, replaceVsdChunkData } from './vsd-chunks.js';
import { VsdError } from './vsd-reader.js';
import { joinBytes, u32, vsdCellBlock, vsdDependent, vsdFormula, vsdFormulaCode as code } from './vsd-records.js';
import { editVsdSheets, newVsdRecord } from './vsd-shape-edit.js';

const IMAGE = 0x98;
const PICTURE = 0x0c;
const BITMAP = 1;
/** Offsets in an image record. */
const KIND = 36;
const FORMAT = 49;
/** The image record is row 9 of a shape's object section. */
export const VSD_IMAGE_ROW = 9;
const OBJECT = 1;
const SIGNATURES: readonly (readonly [format: number, bytes: readonly number[]])[] = [
	[1, [0xff, 0xd8, 0xff]],
	[2, [0x47, 0x49, 0x46, 0x38]],
	[3, [0x49, 0x49, 0x2a, 0]],
	[3, [0x4d, 0x4d, 0, 0x2a]],
	[4, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]],
];
const MAX_PICTURE = 256 * 1024 * 1024;

/** Stored format number of JPEG, GIF, TIFF or PNG data. */
export function vsdPictureFormat(data: unknown): number {
	if (!(data instanceof Uint8Array)) throw new VsdError('invalid-picture');
	const found = SIGNATURES.find(([, bytes]) => bytes.every((byte, i) => data[i] === byte));
	if (!found) throw new VsdError('unsupported-picture-format');
	if (data.length > MAX_PICTURE) throw new VsdError('picture-size');
	return found[0];
}

/** Image record of a picture that fills its shape. */
export function vsdImageRecord(
	shapeId: number,
	recordId: number,
	width: number,
	height: number,
	format: number,
): Uint8Array {
	const inches = (value: number): Uint8Array =>
		joinBytes([Uint8Array.of(0x40), new Uint8Array(new Float64Array([value]).buffer)]);
	const scaled = (cell: number, factor: number): Uint8Array =>
		joinBytes([code.cell(cell), code.number(factor), code.multiply]);
	const reader = (cell: number): Uint8Array =>
		vsdCellBlock(
			3,
			cell,
			vsdDependent(shapeId, { section: OBJECT, row: VSD_IMAGE_ROW, cell: cell - 2 }),
		);
	const offset = (cell: number): Uint8Array =>
		vsdFormula(
			cell,
			code.row(VSD_IMAGE_ROW, OBJECT, cell + 2),
			code.number(0),
			code.multiply,
		);
	const data = joinBytes([
		...[0, 0, width, height].map(inches),
		u32(BITMAP),
		// Gamma, contrast and similar settings at their defaults.
		Uint8Array.of(0x21, 0x9a, 0x99, 0x99, 0x99, 0x99, 0x99, 0xa9, 0x3f),
		u32(format),
		new Uint8Array(6),
		Uint8Array.of(1, 0, 0),
		vsdFormula(4, code.text('')),
		vsdFormula(2, scaled(2, 1)),
		vsdFormula(3, scaled(3, 1)),
		reader(2),
		offset(0),
		reader(3),
		offset(1),
	]);
	return newVsdRecord(IMAGE, recordId, data);
}

/** Put other image data in a picture shape, which keeps its size and cropping. */
export function replaceVsdPicture(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	picture: Uint8Array,
): Uint8Array {
	const format = vsdPictureFormat(picture);
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		const image = sheet.first(IMAGE);
		const stored = sheet.first(PICTURE);
		if (!image || !stored) throw new VsdError('missing-picture');
		const { bytes } = sheet.block;
		const data = new Uint8Array(vsdChunkData(bytes, image));
		const view = dataView(data);
		if (data.length < FORMAT + 4 || view.getUint16(KIND, true) !== BITMAP) {
			throw new VsdError('unsupported-picture-kind');
		}
		view.setUint32(FORMAT, format, true);
		sheets.blockEdits.set(sheet.block, [
			replaceVsdChunkData(bytes, image, data),
			replaceVsdChunkData(bytes, stored, new Uint8Array(picture)),
		]);
	});
}
