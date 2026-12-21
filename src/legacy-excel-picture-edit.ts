/**
 * Inserts, replaces, moves and removes worksheet pictures: the shape in the
 * sheet's drawing, its `OBJ` and the image in the workbook's picture store.
 *
 * @module legacy-excel-picture-edit
 */
import {
	readAnchor,
	SheetGrid,
	writeAnchor,
	type XlsPlacementInput,
} from './legacy-excel-anchor.js';
import {
	art,
	shapeId,
	XlsDrawing,
	XlsDrawingGroup,
	type ArtNode,
	type DrawingShape,
} from './legacy-excel-drawing.js';
import { isPicture, pictureIndex, PICTURE_OBJECT, shapeName } from './legacy-excel-object-read.js';
import { ByteWriter, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { imagePixelSize } from './doc-blip.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { atom, childOf, container } from './ppt/edit/record-node.js';
import { getProp, setComplexProp, setProps } from './ppt/edit/shape-props.js';
import { OA } from './ppt/record-types.js';
import type { WPictureData } from './ppt/writer/write-model.js';

/** Position, size and labels of an object. Everything left out keeps its value. */
export interface XlsObjectInput extends XlsPlacementInput {
	name?: string;
	/** Alternative text. */
	description?: string;
}

const NAME = 896;
const DESCRIPTION = 897;
const EMU_PER_POINT = 12700;

/** An image file in one of the supported formats. */
function readImage(data: Uint8Array): WPictureData {
	if (!(data instanceof Uint8Array)) refuse('invalid-picture');
	try {
		return encodePicture(new Uint8Array(data));
	} catch {
		return refuse('picture-format-not-supported');
	}
}

/** Size Excel shows an image at, in points: its pixels at its own resolution, or 96 dpi. */
function naturalSize(picture: WPictureData, file: Uint8Array): { width: number; height: number } {
	if (picture.metafile) {
		const { widthEmu, heightEmu } = picture.metafile;
		return { width: widthEmu / EMU_PER_POINT, height: heightEmu / EMU_PER_POINT };
	}
	const { extension } = picture;
	const format = extension === 'jpg' ? 'jpeg' : extension === 'png' ? 'png' : 'bmp';
	const size = imagePixelSize(file, format);
	if (!size || !size[0] || !size[1]) refuse('picture-format-not-supported');
	const [x, y] = resolution(format, file);
	return { width: (size[0] / x) * 72, height: (size[1] / y) * 72 };
}

/** Dots per inch of a bitmap file. */
function resolution(format: 'png' | 'jpeg' | 'bmp', file: Uint8Array): [number, number] {
	const view = viewOf(file);
	const PER_METRE = 0.0254;
	let found: [number, number] = [0, 0];
	if (format === 'bmp' && file.length >= 46)
		found = [view.getInt32(38, true) * PER_METRE, view.getInt32(42, true) * PER_METRE];
	if (format === 'jpeg' && file.length >= 18 && view.getUint32(6) === 0x4a464946) {
		const scale = file[13] === 1 ? 1 : file[13] === 2 ? 2.54 : 0;
		found = [view.getUint16(14) * scale, view.getUint16(16) * scale];
	}
	if (format === 'png') {
		for (let at = 8; at + 12 <= file.length; at += 12 + view.getUint32(at)) {
			const type = view.getUint32(at + 4);
			if (type === 0x49444154) break;
			if (type !== 0x70485973 || at + 17 > file.length || file[at + 16] !== 1) continue;
			found = [view.getUint32(at + 8) * PER_METRE, view.getUint32(at + 12) * PER_METRE];
			break;
		}
	}
	return found.every((value) => value >= 10 && value <= 10000) ? found : [96, 96];
}

function text(value: string | undefined, limit: number): string | undefined {
	if (value === undefined) return undefined;
	if (typeof value !== 'string' || value.length > limit || value.includes('\u0000'))
		refuse('invalid-object-text');
	return value;
}

/** Set the labels of a shape; an empty text removes one. */
export function setLabels(shape: ArtNode, { name, description }: XlsObjectInput): void {
	const labels: [number, string | undefined][] = [
		[NAME, text(name, 255)],
		[DESCRIPTION, text(description, 32767)],
	];
	for (const [id, value] of labels) {
		if (value === undefined) continue;
		if (value)
			setComplexProp(shape, id, new ByteWriter().chars(value, true).u16(0).done());
		else setProps(shape, new Map([[id, undefined]]));
	}
}

/** `OBJ` with the common data every drawing object has. */
export function objectRecord(type: number, id: number, extra: ByteWriter): XlsRec {
	return rec(
		0x005d,
		new ByteWriter()
			.u16(0x15)
			.u16(0x12)
			.u16(type)
			.u16(id)
			// Locked, printed, with automatic fill and line.
			.u16(0x6011)
			.bytes(new Uint8Array(12))
			.bytes(extra.done())
			.u32(0)
			.done(),
	);
}

export function insertPicture(
	editor: XlsWorkbookEditor,
	tab: number,
	data: Uint8Array,
	input: XlsObjectInput,
): number {
	const sheet = editor.sheet(tab);
	const picture = readImage(data);
	const grid = new SheetGrid(editor.stream.globals, sheet.records);
	const anchor = grid.place(input, undefined, naturalSize(picture, data));
	const group = new XlsDrawingGroup(editor.stream.globals);
	const drawing = new XlsDrawing(sheet.records);
	const shape = group.reserve(drawing);
	const id = drawing.newObjectId();
	const index = group.addPicture(picture);
	const properties = new ByteWriter()
		// Keep the aspect ratio when resized; the picture; no fill; no line.
		.u16(0x007f)
		.u32(0x00800080)
		.u16(0x4104)
		.u32(index)
		.u16(0x01bf)
		.u32(0x00100000)
		.u16(0x01ff)
		.u32(0x00080000);
	const node = container(OA.SpContainer, [
		atom(OA.FSP, new ByteWriter().u32(shape).u32(0x0a00).done(), 75, 2),
		atom(OA.FOPT, properties.done(), 4, 3),
		atom(OA.ClientAnchor, writeAnchor(anchor)),
		atom(OA.ClientData, new Uint8Array()),
	]);
	art(() => setLabels(node, { ...input, name: input.name ?? freeName(drawing, 'Picture', id) }));
	const extra = new ByteWriter().u16(7).u16(2).u16(0xffff).u16(8).u16(2).u16(0);
	drawing.add(node, shape, [objectRecord(PICTURE_OBJECT, id, extra)]);
	drawing.write();
	group.write();
	return id;
}

/** Name for a new object, numbered like its id unless that name is taken. */
export function freeName(drawing: XlsDrawing, kind: string, id: number): string {
	const used = new Set(drawing.shapes().map((shape) => shapeName(shape.node)));
	let number = id;
	while (used.has(`${kind} ${number}`)) number++;
	return `${kind} ${number}`;
}

function findPicture(drawing: XlsDrawing, id: number): DrawingShape {
	const shape = drawing.find(id);
	return shape && isPicture(shape) ? shape : refuse('picture-not-found');
}

/** Show another image in a picture, which keeps its position, size and labels. */
export function replacePicture(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	data: Uint8Array,
): void {
	const picture = readImage(data);
	const drawing = new XlsDrawing(editor.sheet(tab).records);
	const { node } = findPicture(drawing, id);
	const group = new XlsDrawingGroup(editor.stream.globals);
	const old = art(() => pictureIndex(node));
	const index = group.addPicture(picture);
	// The new image is stored in the file, not linked, and is shown completely.
	const changes: [number, number | undefined][] = [
		[260, index],
		[261, undefined],
		[262, undefined],
		...[256, 257, 258, 259].map((item): [number, undefined] => [item, undefined]),
	];
	art(() => {
		if (getProp(node, 260) === undefined) {
			setProps(node, new Map([[0x4104, index]]));
			changes.shift();
		}
		setProps(node, new Map(changes));
	});
	drawing.write();
	if (old) release(editor, group, old);
	group.write();
}

/** Move, resize or relabel a top-level object. */
export function placeObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	input: XlsObjectInput,
	check: (shape: DrawingShape) => boolean,
): void {
	const sheet = editor.sheet(tab);
	const drawing = new XlsDrawing(sheet.records);
	const shape = drawing.find(id);
	if (!shape || !check(shape)) refuse('object-not-found');
	const { name, description, ...place } = input;
	art(() => setLabels(shape.node, { name, description }));
	if (Object.values(place).some((value) => value !== undefined)) {
		if (shape.grouped) refuse('object-in-group');
		const node = childOf(shape.node, OA.ClientAnchor);
		const current = readAnchor(node?.data);
		if (!node || !current) refuse('drawing-layout-not-supported');
		const grid = new SheetGrid(editor.stream.globals, sheet.records);
		node.data = writeAnchor(grid.place(place, current, { width: 0, height: 0 }));
	}
	drawing.write();
}

export function removeObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	check: (shape: DrawingShape) => boolean,
): void {
	const drawing = new XlsDrawing(editor.sheet(tab).records);
	const shape = drawing.find(id);
	if (!shape || !check(shape)) refuse('object-not-found');
	const used = art(() => pictureIndex(shape.node));
	shapeId(shape.node);
	const removed = drawing.remove(shape);
	const group = new XlsDrawingGroup(editor.stream.globals);
	group.forget(removed.length);
	drawing.write();
	if (used) release(editor, group, used);
	group.write();
}

/** Take one use off a stored picture and drop the image when nothing shows it any more. */
export function release(editor: XlsWorkbookEditor, group: XlsDrawingGroup, index: number): void {
	try {
		group.release(index, [...drawings(editor)]);
	} catch (error) {
		// A drawing that cannot be read may use the picture, which then stays.
		if (!(error instanceof XlsRefusal)) throw error;
	}
}

/** Every drawing of the workbook, including those inside charts. */
function* drawings(editor: XlsWorkbookEditor): Generator<ArtNode> {
	for (const { records } of editor.stream.substreams) {
		let depth = 0;
		const starts: number[] = [];
		for (let at = 0; at < records.length; at++) {
			if (records[at]!.op === 0x0809) starts[depth++] = at;
			if (records[at]!.op !== 0x000a) continue;
			const { root } = new XlsDrawing(records.slice(starts[--depth]!, at + 1));
			if (root) yield root;
		}
	}
}
