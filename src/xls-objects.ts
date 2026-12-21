/** Handles for drawing objects of a worksheet. A handle follows its object by id, also when the sheet moves. */
import { SheetGrid, type XlsAnchor, type XlsBounds, type XlsPlacementInput } from './legacy-excel-anchor.js';
import { XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { isPicture, pictureIndex, readStoredPicture, type XlsPicture, type XlsPictureFormat } from './legacy-excel-object-read.js';
import { insertPicture, placeObject, removeObject, replacePicture, type XlsObjectInput } from './legacy-excel-picture-edit.js';
import { parseXlsStream, type XlsStreamModel } from './legacy-excel-stream-model.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';

export type { XlsObjectInput } from './legacy-excel-picture-edit.js';

/** Position, size and labels of a new object. The cell of its top left corner is required. */
export type XlsNewObjectInput = XlsObjectInput & { row: number; col: number };

const MIME: Readonly<Record<XlsPictureFormat, string>> = {
	png: 'image/png',
	jpeg: 'image/jpeg',
	bmp: 'image/bmp',
	emf: 'image/emf',
	wmf: 'image/wmf',
	pict: 'image/x-pict',
	tiff: 'image/tiff',
};

export function streamOf(document: XlsDocument): XlsStreamModel {
	return parseXlsStream(document.getStream('Workbook') ?? new Uint8Array());
}
export function recordsOf(stream: XlsStreamModel, tab: number) {
	const bound = stream.globals.filter((record) => record.op === 0x0085)[tab];
	return stream.bounds.get(bound!)!.records;
}

/** Detach a caller's input: it could change or run code while an edit is applied. */
export const detach = <T extends XlsPlacementInput>(input: T): T => ({
	...input,
	...(input.to ? { to: { ...input.to } } : {}),
});

/** A picture on a worksheet. Reads are snapshots; every change commits one document revision. */
export class XlsPictureNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet. */
	readonly id: number;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		Object.freeze(this);
	}
	get snapshot(): XlsReadonly<XlsPicture> {
		const found = this.#document.sheetObjects(this.#sheet.index).pictures.find((item) => item.id === this.id);
		if (!found) throw new UnsupportedOle2EditError('picture-not-found');
		return found;
	}
	get name(): string | undefined { return this.snapshot.name; }
	set name(name: string) { this.place({ name }); }
	/** Alternative text. */
	get description(): string | undefined { return this.snapshot.description; }
	set description(description: string) { this.place({ description }); }
	get format(): XlsPictureFormat | undefined { return this.snapshot.format; }
	get mime(): string | undefined { const { format } = this.snapshot; return format && MIME[format]; }
	/** The cells the picture reaches from and to. */
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points, for the column widths Excel uses at 96 dpi. */
	get bounds(): XlsBounds | undefined {
		const { anchor } = this.snapshot;
		if (!anchor) return undefined;
		const stream = streamOf(this.#document);
		return new SheetGrid(stream.globals, recordsOf(stream, this.#sheet.index)).bounds(anchor as XlsAnchor);
	}
	/** The image file as stored; undefined for a linked picture. */
	get data(): Uint8Array | undefined {
		if (!this.snapshot.format) return undefined;
		const stream = streamOf(this.#document);
		const shape = new XlsDrawing(recordsOf(stream, this.#sheet.index)).find(this.id)!;
		return readStoredPicture(new XlsDrawingGroup(stream.globals).entries()[pictureIndex(shape.node) - 1]);
	}
	/** Moves, resizes or relabels the picture. What `input` leaves out stays. */
	place(input: XlsObjectInput): void {
		const own = detach(input), tab = this.#sheet.index;
		this.#document.editRules(tab, 'pictures', (editor) => placeObject(editor, tab, this.id, own, isPicture));
	}
	/** Shows another PNG, JPEG, BMP, EMF or placeable WMF image at the same position and size. */
	replace(data: Uint8Array): void {
		const tab = this.#sheet.index;
		this.#document.editRules(tab, 'pictures', (editor) => replacePicture(editor, tab, this.id, data));
	}
	remove(): void {
		const tab = this.#sheet.index;
		this.#document.editRules(tab, 'pictures', (editor) => removeObject(editor, tab, this.id, isPicture));
	}
}

/** Used by `XlsSheetNode.insertPicture`. */
export function addPictureNode(document: XlsDocument, sheet: XlsSheetNode, data: Uint8Array, input: XlsNewObjectInput): XlsPictureNode {
	const own = detach(input), tab = sheet.index;
	let id = 0;
	document.editRules(tab, 'pictures', (editor) => { id = insertPicture(editor, tab, data, own); });
	return new XlsPictureNode(document, sheet, id);
}
