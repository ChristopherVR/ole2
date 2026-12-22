/**
 * Creates and changes embedded OLE objects: the picture that shows the object,
 * its `OBJ`, and the storage that holds its file.
 *
 * @module legacy-excel-ole-edit
 */
import { art, objectId, objectType, type DrawingShape, type XlsDrawing } from './legacy-excel-drawing.js';
import { DrawingEdit, naturalSize, objectRecord, parseImage, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { pictureIndex, PICTURE_OBJECT } from './legacy-excel-object-read.js';
import { isOleObject, OLE_FLAGS, oleData } from './legacy-excel-ole-read.js';
import { addShape } from './legacy-excel-shape-edit.js';
import { objectStorageName } from './legacy-excel-storages.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { newStorage, withFile } from './ppt/edit/objects.js';
import { PROP, setProps } from './ppt/edit/shape-props.js';

export interface XlsOleObjectInput {
	/** The file to embed. A Word, Excel or PowerPoint file opens in its application. */
	data: Uint8Array;
	/**
	 * Name of the file. Needed for files of other kinds, which are embedded as a package
	 * that opens like the file itself; with a name, Office files are embedded this way too.
	 */
	fileName?: string;
	/** Picture that shows the object: PNG, JPEG, BMP, EMF or placeable WMF. */
	preview: Uint8Array;
	/** Say that the picture is an icon and not the contents. */
	icon?: boolean;
}

const bytesOf = (data: Uint8Array): Uint8Array =>
	data instanceof Uint8Array && data.length ? new Uint8Array(data) : refuse('invalid-embedded-file');

function setPreview(edit: DrawingEdit, shape: DrawingShape, file: Uint8Array): void {
	const picture = parseImage(file);
	edit.drop(pictureIndex(shape.node));
	const index = edit.group.addPicture(picture);
	art(() => setProps(shape.node, new Map([[PROP.pictureIndex, index]])));
}

/** `FtPictFmla` for embedded data: a token that stands for the storage, its class and its number. */
function embeddedSource(progId: string, number: number): Uint8Array {
	const formula = new ByteWriter().u16(5).u32(0).u8(0x02).u32(0).u8(3).u8(progId.length).u8(0).u8(0).chars(progId, false);
	if (formula.length & 1) formula.u8(0);
	return new ByteWriter().u16(formula.length).bytes(formula.done()).u32(number).done();
}

export function insertOleObject(editor: XlsWorkbookEditor, tab: number, input: XlsOleObjectInput & XlsObjectInput): number {
	const { data, fileName, preview, icon = false, ...place } = input;
	if (typeof icon !== 'boolean') refuse('invalid-embedded-file');
	const { storage, progId } = newStorage(bytesOf(data), { fileName });
	const edit = new DrawingEdit(editor, tab);
	const number = editor.storages.newObject();
	editor.storages.write(objectStorageName(number), storage);
	const source = embeddedSource(progId, number);
	const metafile = parseImage(preview).metafile !== undefined;
	const shape = addShape(edit, {
		type: 75,
		// The shape shows an OLE object.
		flags: 0x10,
		input: place,
		natural: naturalSize(parseImage(preview), preview),
		label: 'Object',
		props: [
			[PROP.protection, 0x00800080],
			[PROP.fillFlags, 0x00100000],
			[PROP.lineFlags, 0x00080000],
		],
		obj: (id) =>
			objectRecord(
				PICTURE_OBJECT,
				id,
				new ByteWriter()
					.u16(7)
					.u16(2)
					.u16(metafile ? 2 : 0xffff)
					.u16(8)
					.u16(2)
					.u16(1 | (icon ? OLE_FLAGS.icon : 0))
					.u16(9)
					.u16(source.length)
					.bytes(source),
			),
	});
	setPreview(edit, shape, preview);
	edit.finish();
	return objectId(shape.obj!);
}

/** Put another file in an embedded object, stored the way the old one is. */
export function replaceOleObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	input: { data?: Uint8Array; fileName?: string; preview?: Uint8Array },
): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id, isOleObject);
	if (input.data !== undefined) {
		const data = oleData(shape);
		if (!data || !('number' in data) || viewOf(shape.obj!.data).byteLength === 0) refuse('object-has-no-embedded-file');
		const name = objectStorageName(data.number);
		const old = editor.storages.read(name) ?? refuse('object-has-no-embedded-file');
		editor.storages.write(name, withFile(old, bytesOf(input.data), input.fileName));
	} else if (input.fileName !== undefined) refuse('invalid-embedded-file');
	if (input.preview !== undefined) setPreview(edit, shape, input.preview);
	edit.finish();
}

/** Numbers of the storages the objects of a drawing use. */
export const objectStorages = (drawing: XlsDrawing): number[] =>
	drawing.shapes().flatMap((shape) => {
		const data = objectType(shape.obj) === PICTURE_OBJECT ? oleData(shape) : undefined;
		return data && 'number' in data ? [data.number] : [];
	});

/** Give the objects of a copied drawing data of their own. */
export function copyObjectData(editor: XlsWorkbookEditor, drawing: XlsDrawing): void {
	for (const shape of drawing.shapes()) {
		const data = objectType(shape.obj) === PICTURE_OBJECT ? oleData(shape) : undefined;
		if (!data) continue;
		let copy: number;
		if ('number' in data) {
			const file = editor.storages.read(objectStorageName(data.number)) ?? refuse('embedded-object-is-missing');
			copy = editor.storages.newObject();
			editor.storages.write(objectStorageName(copy), file);
		} else copy = editor.storages.copyControl(data.position, data.size);
		const record = shape.obj!;
		record.data = new Uint8Array(record.data);
		viewOf(record.data).setUint32(data.at, copy, true);
	}
}
