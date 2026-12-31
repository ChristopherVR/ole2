/**
 * Creates and changes embedded OLE objects: the picture that shows the object,
 * its `OBJ`, and the storage that holds its file.
 *
 * @module legacy-excel-ole-edit
 */
import { art, objectId, objectType, type DrawingShape, type XlsDrawing } from './legacy-excel-drawing.js';
import { DrawingEdit, naturalSize, objectRecord, officeImage, parseImage, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { pictureIndex, PICTURE_OBJECT } from './legacy-excel-object-read.js';
import { ObjectParts, objectFormula, objectTokens } from './legacy-excel-object-parts.js';
import { FT } from './legacy-excel-object-record.js';
import { addOleLink, changeOleLink, OleLinkTable } from './legacy-excel-ole-links.js';
import { classFormula, isOleObject, OLE_FLAGS, oleData } from './legacy-excel-ole-read.js';
import { addShape } from './legacy-excel-shape-edit.js';
import { objectStorageName } from './legacy-excel-storages.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { drawObjectPicture } from './object-picture/index.js';
import { newStorage, withFile } from './ppt/edit/objects.js';
import { PROP, setProps } from './ppt/edit/shape-props.js';

export interface XlsOleObjectInput {
	/** The file to embed. A Word, Excel or PowerPoint file opens in its application. */
	data?: Uint8Array;
	/** File to link to instead of embedding one. It is not opened, and need not exist. */
	path?: string;
	/**
	 * Part of the linked file to show, in the words of its application: `Sheet1!R1C1:R5C3` in a
	 * workbook, a bookmark in a document. `null` goes back to the whole file.
	 */
	part?: string | null;
	/** Cells to show a live picture of, such as `Data!$A$1:$B$3`, instead of a file. */
	range?: string;
	/** Let Excel update a linked object by itself; otherwise only on request. */
	autoUpdate?: boolean;
	/**
	 * Name of the file. Needed for files of other kinds, which are embedded as a package
	 * that opens like the file itself; with a name, Office files are embedded this way too.
	 */
	fileName?: string;
	/** Picture that shows the object: PNG, JPEG, BMP, EMF or placeable WMF. Drawn with `drawObjectPicture` when left out; a camera picture then shows its cells. */
	preview?: Uint8Array;
	/** Say that the picture is an icon and not the contents. */
	icon?: boolean;
}

const bytesOf = (data: Uint8Array | undefined): Uint8Array =>
	data instanceof Uint8Array && data.length ? new Uint8Array(data) : refuse('invalid-embedded-file');

function setPreview(edit: DrawingEdit, shape: DrawingShape, file: Uint8Array): void {
	const picture = parseImage(file);
	edit.drop(pictureIndex(shape.node));
	const index = edit.group.addPicture(picture);
	art(() => setProps(shape.node, new Map([[PROP.pictureIndex, index]])));
}

/** `FtPictFmla` for embedded data: its class and the number of its storage. */
const embeddedSource = (progId: string, number: number): Uint8Array =>
	new ByteWriter().bytes(classFormula(progId)).u32(number).done();

export function insertOleObject(editor: XlsWorkbookEditor, tab: number, input: XlsOleObjectInput & XlsObjectInput): number {
	const { data, path, part, range, autoUpdate, fileName, preview: image, icon = false, ...place } = input;
	if (typeof icon !== 'boolean') refuse('invalid-embedded-file');
	const linked = path !== undefined;
	const camera = range !== undefined;
	if ([data, path, range].filter((item) => item !== undefined).length > 1) refuse('object-is-linked-or-embedded');
	if ((!linked && (autoUpdate !== undefined || part != null)) || ((linked || camera) && fileName !== undefined) || (camera && icon)) refuse('object-is-linked-or-embedded');
	const { width, height } = place;
	if (camera && image === undefined) refuse('picture-format-not-supported');
	const preview = image === undefined ? drawObjectPicture({ data, path, fileName, icon, dpi: editor.dpi }, width && height ? { width, height } : undefined) : officeImage(image);
	const metafile = parseImage(preview).metafile !== undefined;
	const edit = new DrawingEdit(editor, tab);
	let source: Uint8Array;
	if (linked) source = objectFormula(addOleLink(editor, { path, part: part ?? undefined, autoUpdate: autoUpdate ?? false, icon }));
	else if (camera) source = objectFormula(objectTokens(editor, tab, range, true));
	else {
		const { storage, progId } = newStorage(bytesOf(data), { fileName });
		const number = editor.storages.newObject();
		editor.storages.write(objectStorageName(number), storage);
		source = embeddedSource(progId, number);
	}
	const shape = addShape(edit, {
		type: 75,
		// The shape shows an OLE object. A camera picture is none, and Excel stops when it prints one that says so.
		flags: camera ? 0 : 0x10,
		input: place,
		natural: naturalSize(parseImage(preview), preview),
		label: 'Object',
		props: [
			[PROP.protection, 0x00800080],
			[PROP.fillFlags, 0x00100000],
			[PROP.lineFlags, 0x00080000],
		],
		obj: (id) => {
			const record = objectRecord(
				PICTURE_OBJECT,
				id,
				new ByteWriter()
					.u16(7)
					.u16(2)
					.u16(metafile && !camera ? 2 : 0xffff)
					.u16(8)
					.u16(2)
					.u16(camera ? OLE_FLAGS.camera : 1 | (icon ? OLE_FLAGS.icon : 0) | (linked ? OLE_FLAGS.linked : 0))
					.u16(9)
					.u16(source.length)
					.bytes(source),
			);
			if (camera) viewOf(record.data).setUint16(8, 0x6011, true);
			return record;
		},
	});
	setPreview(edit, shape, preview);
	edit.finish();
	return objectId(shape.obj!);
}

/** Put another file in an embedded object, stored the way the old one is, or link to another one. */
export function replaceOleObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	input: { data?: Uint8Array; fileName?: string; preview?: Uint8Array; path?: string; part?: string | null; autoUpdate?: boolean; range?: string },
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
	if (input.path !== undefined || input.part !== undefined || input.autoUpdate !== undefined) relink(edit, shape, input);
	if (input.range !== undefined) {
		if (oleData(shape) || !(viewOf(new ObjectParts(shape).get(FT.pictureFlags)!).getUint16(0, true) & OLE_FLAGS.camera)) refuse('object-is-not-a-camera-picture');
		const parts = new ObjectParts(shape);
		parts.set(FT.pictureFormula, objectFormula(objectTokens(editor, tab, input.range, true)));
		parts.write();
	}
	if (input.preview !== undefined) setPreview(edit, shape, officeImage(input.preview));
	edit.finish();
}

function relink({ editor }: DrawingEdit, shape: DrawingShape, change: { path?: string; part?: string | null; autoUpdate?: boolean }): void {
	const link = new OleLinkTable(editor.stream.globals).find(shape.obj!.data) ?? refuse('object-is-not-linked');
	if (changeOleLink(editor, link, change)) return;
	// A copy of the object keeps the old file.
	const parts = new ObjectParts(shape);
	const flags = viewOf(parts.get(FT.pictureFlags)!).getUint16(0, true);
	const { path = link.path, autoUpdate = link.autoUpdate } = change;
	const part = change.part === undefined ? link.part : (change.part ?? undefined);
	const formula = addOleLink(editor, { path, part, autoUpdate, icon: (flags & OLE_FLAGS.icon) !== 0 });
	parts.set(FT.pictureFormula, objectFormula(formula));
	parts.write();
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
