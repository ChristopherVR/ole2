/** Handles for drawing objects of a worksheet. A handle follows its object by id, also when the sheet moves. */
import { openDrawing, type ShapeTarget } from './legacy-excel-chart-grid.js';
import type { XlsAnchor, XlsBounds, XlsPlacementInput } from './legacy-excel-anchor.js';
import { XlsDrawingGroup } from './legacy-excel-drawing.js';
import { isPicture, pictureIndex, readStoredPicture, type XlsPicture, type XlsPictureFormat } from './legacy-excel-object-read.js';
import type { XlsObjectInput } from './legacy-excel-object-edit.js';
import { adjustPicture, insertPicture, replacePicture, type XlsImageSource, type XlsPictureInput, type XlsPictureLooks } from './legacy-excel-picture-edit.js';
import { sitePosition, sitesOf } from './legacy-excel-connection-sites.js';
import { moveObject, removeObject } from './legacy-excel-shape-edit.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { parseXlsStream, type XlsStreamModel } from './legacy-excel-stream-model.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsSheet } from './legacy-excel-workbook-types.js';
import { inChart, type XlsChartPlacementInput } from './xls-shapes.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';

export type { XlsObjectInput } from './legacy-excel-object-edit.js';
export type { XlsImageSource, XlsPictureInput, XlsPictureLooks } from './legacy-excel-picture-edit.js';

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

/** Position and size of a drawing object in points on its sheet or in its chart, before it is turned. */
export function boundsOf(document: XlsDocument, target: ShapeTarget, id: number): XlsBounds | undefined {
	const { drawing, grid } = openDrawing(streamOf(document), target);
	const shape = drawing.find(id), frame = shape && frameOf(shape, grid);
	if (!frame) return undefined;
	const { left, top, width, height } = frame;
	return { left, top, width, height };
}

/** Connection sites of a shape in points on the sheet or in the chart; undefined when they are unknown. */
export function connectionSitesOf(document: XlsDocument, target: ShapeTarget, id: number): ({ x: number; y: number } | undefined)[] | undefined {
	const { drawing, grid } = openDrawing(streamOf(document), target);
	const shape = drawing.find(id), frame = shape && frameOf(shape, grid);
	const sites = frame && sitesOf(shape.node, frame);
	return sites?.map((site) => site && sitePosition(frame!, site));
}

/** Detach a caller's input: it could change or run code while an edit is applied. */
export const detach = <T extends XlsPlacementInput>(input: T): T => ({
	...input,
	...(input.to ? { to: { ...input.to } } : {}),
});

/** A picture on a worksheet or in a chart. Reads are snapshots; every change commits one document revision. */
export class XlsPictureNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet, or in its chart. */
	readonly id: number;
	/** Object id of the chart the picture is in, 0 for a chart sheet; undefined on a worksheet. */
	readonly chartId: number | undefined;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number, chartId?: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		this.chartId = chartId;
		Object.freeze(this);
	}
	get #target(): ShapeTarget { return this.chartId === undefined ? this.#sheet.index : { tab: this.#sheet.index, chart: this.chartId }; }
	#edit(apply: (editor: XlsWorkbookEditor, target: ShapeTarget) => void): void {
		const target = this.#target;
		void this.snapshot;
		this.#document.editRules(this.#sheet.index, this.chartId === undefined ? 'pictures' : 'charts', (editor) => apply(editor, target));
	}
	get snapshot(): XlsReadonly<XlsPicture> {
		const found = picturesOf(this.#document.sheetObjects(this.#sheet.index), this.chartId)?.find((item) => item.id === this.id);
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
	get bounds(): XlsBounds | undefined { void this.snapshot; return boundsOf(this.#document, this.#target, this.id); }
	/** The image file as stored; undefined for a linked picture. */
	get data(): Uint8Array | undefined {
		if (!this.snapshot.format) return undefined;
		const stream = streamOf(this.#document);
		const shape = openDrawing(stream, this.#target).drawing.find(this.id)!;
		return readStoredPicture(new XlsDrawingGroup(stream.globals).entries()[pictureIndex(shape.node) - 1]);
	}
	/** Moves, resizes or relabels the picture: by cells on a worksheet, by `left` and `top` in a chart. What `input` leaves out stays. */
	place(input: XlsObjectInput | XlsChartPlacementInput): void {
		const own = this.chartId === undefined ? detach(input as XlsObjectInput) : inChart(input);
		this.#edit((editor, target) => moveObject(editor, target, this.id, own, isPicture));
	}
	/** Changes cropping, rotation, flips, brightness, contrast, colours or outline. */
	adjust(looks: XlsPictureLooks): void {
		const own = structuredClone(looks);
		this.#edit((editor, target) => adjustPicture(editor, target, this.id, own));
	}
	/** Shows another PNG, JPEG, BMP, EMF or placeable WMF image, or a linked file, at the same position and size. */
	replace(source: XlsImageSource): void {
		const data = source instanceof Uint8Array ? source : { ...source };
		this.#edit((editor, target) => replacePicture(editor, target, this.id, data));
	}
	remove(): void {
		this.#edit((editor, target) => removeObject(editor, target, this.id, isPicture));
	}
}

const picturesOf = ({ pictures, charts }: XlsReadonly<Pick<XlsSheet, 'pictures' | 'charts'>>, chart: number | undefined): readonly XlsReadonly<XlsPicture>[] | undefined =>
	chart === undefined ? pictures : charts.find((item) => item.id === chart)?.pictures;

/** Used by `XlsSheetNode.insertPicture` and, with an object id, by `XlsChartNode.insertPicture`. */
export function addPictureNode(document: XlsDocument, sheet: XlsSheetNode, source: XlsImageSource, input: XlsPictureInput, chart?: number): XlsPictureNode {
	const own = structuredClone(input), data = source instanceof Uint8Array ? source : { ...source }, tab = sheet.index;
	let id = 0;
	document.editRules(tab, chart === undefined ? 'pictures' : 'charts', (editor) => { id = insertPicture(editor, chart === undefined ? tab : { tab, chart }, data, own); },
		(next) => !!picturesOf(next, chart)?.some((item) => item.id === id));
	return new XlsPictureNode(document, sheet, id, chart);
}
