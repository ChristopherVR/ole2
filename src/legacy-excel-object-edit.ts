/**
 * What every edit of a drawing object shares: labels, `OBJ` records, images and
 * the bookkeeping of shapes and stored pictures.
 *
 * @module legacy-excel-object-edit
 */
import type { XlsPlacementInput } from './legacy-excel-anchor.js';
import { openChart, sheetGrid, type OpenChart, type ShapeGrid, type ShapeTarget } from './legacy-excel-chart-grid.js';
import { imagePixelSize } from './doc-blip.js';
import {
	art,
	XlsDrawing,
	XlsDrawingGroup,
	type ArtNode,
	type DrawingShape,
} from './legacy-excel-drawing.js';
import { chartSubstream, shapeName } from './legacy-excel-object-read.js';
import { writeControls } from './legacy-excel-control-data.js';
import { pictureSource } from './legacy-excel-object-record.js';
import { dropOleLink, OleLinkTable } from './legacy-excel-ole-links.js';
import { refit } from './legacy-excel-shape-frame.js';
import { usedStorages } from './legacy-excel-ole-read.js';
import { isShape } from './legacy-excel-shape-read.js';
import { objectStorageName } from './legacy-excel-storages.js';
import { ByteWriter, rec, refuse, viewOf, XlsRefusal, type XlsRec, type XlsSubstream } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { convertPictureForOffice } from './utils/picture-convert.js';
import { childOf, walk } from './ppt/edit/record-node.js';
import { getProps, PROP, setComplexProp, setProps } from './ppt/edit/shape-props.js';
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
const PICTURES = [PROP.pictureIndex, PROP.fillPicture, PROP.linePicture];

/** The image as Office stores it: GIF and TIFF files become PNG or JPEG, SVG files EMF, others stay as they are. */
export function officeImage(data: Uint8Array): Uint8Array {
	if (!(data instanceof Uint8Array)) refuse('invalid-picture');
	const file = new Uint8Array(data);
	return convertPictureForOffice(file, { explain: true })?.bytes ?? file;
}

/** An image file in one of the formats of a drawing. */
export function parseImage(data: Uint8Array): WPictureData {
	if (!(data instanceof Uint8Array)) refuse('invalid-picture');
	try {
		return encodePicture(new Uint8Array(data));
	} catch {
		return refuse('picture-format-not-supported');
	}
}

/** Size Excel shows an image at, in points: its pixels at its own resolution, or 96 dpi. */
export function naturalSize(picture: WPictureData, file: Uint8Array): { width: number; height: number } {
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

/** Name for a new object, numbered like its id unless that name is taken. */
export function freeName(drawing: XlsDrawing, kind: string, id: number): string {
	const used = new Set(drawing.shapes().map((shape) => shapeName(shape.node)));
	let number = id;
	while (used.has(`${kind} ${number}`)) number++;
	return `${kind} ${number}`;
}

/** One edit of the drawing of a sheet or chart, written back by `finish`. */
export class DrawingEdit {
	readonly drawing: XlsDrawing;
	readonly group: XlsDrawingGroup;
	/** The tab of the sheet, or of the one the chart is on. */
	readonly tab: number;
	readonly #chart: OpenChart | undefined;
	#grid: ShapeGrid | undefined;
	readonly #dropped: number[] = [];
	readonly #storages: number[] = [];
	readonly #objects: XlsRec[] = [];

	constructor(
		readonly editor: XlsWorkbookEditor,
		target: ShapeTarget,
	) {
		this.tab = typeof target === 'number' ? target : target.tab;
		this.#chart = typeof target === 'number' ? undefined : openChart(editor.stream, target.tab, target.chart, editor.dpi);
		this.drawing = new XlsDrawing(this.#chart?.records ?? editor.sheet(this.tab).records);
		this.group = new XlsDrawingGroup(editor.stream.globals);
	}
	get grid(): ShapeGrid {
		return (this.#grid ??= this.#chart?.grid ?? sheetGrid(this.editor.stream.globals, this.editor.sheet(this.tab).records, this.editor.dpi));
	}
	find(id: number, check: (shape: DrawingShape) => boolean = isShape): DrawingShape {
		const shape = this.drawing.find(id);
		return shape && check(shape) ? shape : refuse('object-not-found');
	}
	/** A stored picture that one property no longer shows. */
	drop(index: number | undefined): void {
		if (index) this.#dropped.push(index);
	}
	/** Remove a shape with its members and the pictures they show. */
	remove(shape: DrawingShape): ArtNode[] {
		const removed = this.drawing.remove(shape);
		this.#objects.push(...removed.flatMap((node) => {
			const data = childOf(node, OA.ClientData);
			return (data && this.drawing.hosts.get(data))?.slice(0, 1) ?? [];
		}));
		const inner = removed.flatMap((node) => {
			const data = childOf(node, OA.ClientData);
			const own = usedStorages([{ records: (data && this.drawing.hosts.get(data)) ?? [] }]);
			this.#storages.push(...own);
			const chart = chartSubstream((data && this.drawing.hosts.get(data)) ?? []);
			const { root } = new XlsDrawing(chart);
			return root ? [...walk(root)].flatMap((item) => (item.node.type === OA.SpContainer ? [item.node] : [])) : [];
		});
		this.group.forget(removed.length + inner.length);
		for (const node of [...removed, ...inner]) for (const id of PICTURES) art(() => getProps(node, id)).forEach((index) => this.drop(index));
		if (shape.grouped) refit(shape.groups, this.grid);
		return removed;
	}
	finish(): void {
		this.drawing.write();
		this.#chart?.commit(this.drawing.records);
		for (const index of this.#dropped) release(this.editor, this.group, index);
		releaseStorages(this.editor, this.#storages);
		releaseObjectData(this.editor, this.#objects);
		this.group.write();
	}
}

/** Remove the storages that no object uses any more. */
export function releaseStorages(editor: XlsWorkbookEditor, numbers: Iterable<number>): void {
	const list = [...numbers];
	if (!list.length) return;
	const used = usedStorages(editor.stream.substreams);
	for (const number of list) if (!used.has(number)) editor.storages.remove(objectStorageName(number));
}

/** Drop the links and the control data that only these removed objects used. */
export function releaseObjectData(editor: XlsWorkbookEditor, objects: readonly XlsRec[]): void {
	let controls = false;
	for (const { op, data } of objects) {
		if (op !== 0x005d) continue;
		const source = pictureSource(data);
		if (source?.size !== undefined) controls = true;
		// Dropping a link keeps the number of every other one.
		const link = source && source.location === undefined ? new OleLinkTable(editor.stream.globals).find(data) : undefined;
		if (link) dropOleLink(editor, link);
	}
	if (controls && editor.storages.controls()) writeControls(editor);
}

/** Take one use off a stored picture and drop the image when nothing shows it any more. */
export function release(editor: XlsWorkbookEditor, group: XlsDrawingGroup, index: number): void {
	try {
		group.release(index, drawingsOf(editor.stream.substreams));
	} catch (error) {
		// A drawing that cannot be read may use the picture, which then stays.
		if (!(error instanceof XlsRefusal)) throw error;
	}
}

/** Indexes of the pictures in a drawing, once for each use. */
export const picturesOf = (root: ArtNode): number[] =>
	[...walk(root)]
		.flatMap(({ node }) => (node.type === OA.SpContainer && node.children ? PICTURES.flatMap((id) => getProps(node, id)) : []))
		.filter((index) => index > 0);

/** Every drawing of some sheets, including those inside charts. */
export function drawingsOf(sheets: readonly XlsSubstream[]): ArtNode[] {
	const out: ArtNode[] = [];
	for (const { records } of sheets) {
		let depth = 0;
		const starts: number[] = [];
		for (let at = 0; at < records.length; at++) {
			if (records[at]!.op === 0x0809) starts[depth++] = at;
			if (records[at]!.op !== 0x000a) continue;
			const { root } = new XlsDrawing(records.slice(starts[--depth]!, at + 1));
			if (root) out.push(root);
		}
	}
	return out;
}
