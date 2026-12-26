/**
 * Reads the pictures of a worksheet from its drawing and the workbook's picture
 * store. Image data is described here and decoded only on request.
 *
 * @module legacy-excel-object-read
 */
import { decodeBlip, imagePixelSize, isBlipRecord } from './doc-blip.js';
import { readArtRecord, type ArtRecord } from './doc-officeart.js';
import { readAnchor, type XlsAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import { describeControl, isControl, shareLinkedCells, type XlsControl } from './legacy-excel-control-read.js';
import { describeOleObject, isOleObject, type XlsOleObject } from './legacy-excel-ole-read.js';
import { ChartGrid } from './legacy-excel-chart-space.js';
import { describeShape, isShape, ShapeIndex, type ShapeContext, type XlsShape } from './legacy-excel-shape-read.js';
import { readChart, type ChartContext, type XlsChart } from './legacy-excel-chart-read.js';
import {
	objectId,
	objectType,
	XlsDrawing,
	XlsDrawingGroup,
	type ArtNode,
	type DrawingShape,
} from './legacy-excel-drawing.js';
import { rec, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsRecord } from './legacy-excel-workbook-records.js';
import type { XlsSheet } from './legacy-excel-workbook-types.js';
import { childOf } from './ppt/edit/record-node.js';
import { getComplexProp, getProp } from './ppt/edit/shape-props.js';
import { FSP, rotationOf, shapeFlags } from './ppt/edit/shape-tree.js';
import { OA } from './ppt/record-types.js';

export type XlsPictureFormat = 'png' | 'jpeg' | 'bmp' | 'emf' | 'wmf' | 'pict' | 'tiff';

/** A picture on a worksheet. */
export interface XlsPicture {
	/** Object id, unique on its sheet. */
	id: number;
	name?: string;
	/** Alternative text. */
	description?: string;
	/** Missing when the file holds no image data, as for a linked picture. */
	format?: XlsPictureFormat;
	/** Path or address of the file a linked picture comes from. */
	link?: string;
	/** Pixel size of a bitmap. */
	widthPx?: number;
	heightPx?: number;
	/** Digest that identifies the image; pictures with the same image share it. */
	uid?: string;
	/** Of a picture in a chart: its rectangle, in fractions of the size of the chart. */
	position?: XlsBounds;
	/** Missing for a picture in a group, whose position belongs to the group. */
	anchor?: XlsAnchor;
	/** Part cut off each side, as a fraction of the image. */
	crop?: { left: number; top: number; right: number; bottom: number };
	/** Clockwise, in degrees; missing for a picture that is not turned. */
	rotation?: number;
	flipH?: boolean;
	flipV?: boolean;
	/** -1 (black) to 1 (white); missing when unchanged. */
	brightness?: number;
	/** -1 (grey) to 1 (only full colours); missing when unchanged. */
	contrast?: number;
	/** Missing for the picture's own colours. */
	colorMode?: 'grayscale' | 'blackAndWhite';
	/** Colour shown as transparent, `RRGGBB`. */
	transparentColor?: string;
	hidden: boolean;
	grouped: boolean;
	/** Id of the group the picture is in. */
	groupId?: number;
}

/** Shape properties of a picture's looks (MS-ODRAW 2.3.23). */
export const PICTURE_PROPS = {
	index: 260,
	link: 261,
	linkFlags: 262,
	transparent: 263,
	contrast: 264,
	brightness: 265,
	flags: 319,
} as const;
/** `pibFlags`: the name is a file or an address, the image is not in the workbook, and is a link. */
export const LINK = { file: 1, url: 2, notSaved: 4, linked: 8 } as const;
export const GRAYSCALE = 4;
export const BLACK_AND_WHITE = 2;

export const PICTURE_OBJECT = 0x08;
export const CHART_OBJECT = 0x05;
/** Pictures, charts and comments. */
const KNOWN = [PICTURE_OBJECT, CHART_OBJECT, 0x19];
/** In `unsupported` until the drawing shows what the sheet has. */
export const SHAPES = 'shapes and form controls';
/** In `unsupported` of a chart with objects drawn in it, until they turn out to be shapes. */
const DRAWINGS = 'drawings';
const PICTURE_INDEX = 260;
const PICTURE_LINK = 261;
const CROP = { top: 256, bottom: 257, left: 258, right: 259 } as const;
const NAME = 896;
const DESCRIPTION = 897;
const GROUP_FLAGS = 959;
const FBSE_SIZE = 36;
const FT_PICTURE_FORMULA = 0x0009;
const MAX_IMAGE = 256 * 1024 * 1024;
const FORMATS: Readonly<Record<number, XlsPictureFormat>> = {
	0xf01a: 'emf',
	0xf01b: 'wmf',
	0xf01c: 'pict',
	0xf01d: 'jpeg',
	0xf02a: 'jpeg',
	0xf01e: 'png',
	0xf01f: 'bmp',
	0xf029: 'tiff',
};

/** Records of the reader as separate physical records. */
export function physicalRecords(records: readonly XlsRecord[]): XlsRec[] {
	return records.flatMap(({ opcode, data, continues }) => [
		rec(opcode, data),
		...continues.map((part) => rec(0x003c, part)),
	]);
}

function textProperty(shape: ArtNode, id: number): string | undefined {
	const data = getComplexProp(shape, id);
	if (!data) return undefined;
	const view = viewOf(data);
	let text = '';
	for (let at = 0; at + 2 <= data.length; at += 2) {
		const unit = view.getUint16(at, true);
		if (!unit) break;
		text += String.fromCharCode(unit);
	}
	return text || undefined;
}
export const shapeName = (shape: ArtNode): string | undefined => textProperty(shape, NAME);
export const shapeDescription = (shape: ArtNode): string | undefined =>
	textProperty(shape, DESCRIPTION);
export const isShapeHidden = (shape: ArtNode): boolean =>
	((getProp(shape, GROUP_FLAGS) ?? 0) & 0x00020002) === 0x00020002;

/** Whether an object is a plain picture, not the preview of an embedded object or a control. */
export function isPicture({ obj }: DrawingShape): boolean {
	if (objectType(obj) !== PICTURE_OBJECT) return false;
	const { data } = obj!;
	const view = viewOf(data);
	for (let at = 0; at + 4 <= data.length; ) {
		const type = view.getUint16(at, true);
		if (type === FT_PICTURE_FORMULA) return false;
		if (type === 0) break;
		at += 4 + view.getUint16(at + 2, true);
	}
	return true;
}

export const pictureIndex = (shape: ArtNode): number => getProp(shape, PICTURE_INDEX) ?? 0;

/** The image record inside a store entry. */
function storedImage(entry: ArtNode | undefined): { bytes: Uint8Array; record: ArtRecord } | undefined {
	const data = entry?.type === OA.FBSE ? entry.data : undefined;
	if (!data || data.length < FBSE_SIZE) return undefined;
	const record = readArtRecord(data, FBSE_SIZE + data[33]!, data.length);
	return record && isBlipRecord(record) ? { bytes: data, record } : undefined;
}

/** Decode the file of a stored picture. A WMF gets the placeable header its size needs. */
export function readStoredPicture(entry: ArtNode | undefined): Uint8Array | undefined {
	const image = storedImage(entry);
	if (!image) return undefined;
	const budget = { maxBlipBytes: MAX_IMAGE, maxTotalBlipBytes: MAX_IMAGE, used: 0 };
	const blip = decodeBlip(image.bytes, image.record, 1, budget, false);
	if (!blip) return undefined;
	const bounds = blip.metafile?.boundsEmu;
	const width = blip.metafile?.sizeEmu[0] ?? 0;
	if (blip.format !== 'wmf' || !bounds || width <= 0) return blip.data;
	if (viewOf(blip.data).getUint32(0, true) === 0x9ac6cdd7) return blip.data;
	const units = Math.round((Math.abs(bounds[2] - bounds[0]) * 914400) / width);
	if (units < 1 || units > 0xffff || bounds.some((item) => item < -32768 || item > 32767))
		return blip.data;
	const out = new Uint8Array(22 + blip.data.length);
	const view = viewOf(out);
	view.setUint32(0, 0x9ac6cdd7, true);
	bounds.forEach((item, i) => view.setInt16(6 + i * 2, item, true));
	view.setUint16(14, units, true);
	let checksum = 0;
	for (let at = 0; at < 20; at += 2) checksum ^= view.getUint16(at, true);
	view.setUint16(20, checksum, true);
	out.set(blip.data, 22);
	return out;
}

const rounded = (value: number): number => Math.round(value * 10000) / 10000;

/** Rotation, flips and colour changes that differ from the image itself. */
function pictureLooks(node: ArtNode): Partial<XlsPicture> {
	const out: Partial<XlsPicture> = {};
	const rotation = rounded(rotationOf(node));
	const flags = shapeFlags(node);
	if (rotation) out.rotation = rotation;
	if (flags & FSP.flipH) out.flipH = true;
	if (flags & FSP.flipV) out.flipV = true;
	const brightness = getProp(node, PICTURE_PROPS.brightness);
	if (brightness) out.brightness = rounded((brightness | 0) / 0x8000);
	const contrast = getProp(node, PICTURE_PROPS.contrast);
	if (contrast !== undefined && contrast !== 0x10000) {
		const gain = (contrast | 0) / 0x10000;
		out.contrast = rounded(gain <= 1 ? gain - 1 : 1 - 1 / gain);
	}
	const mode = getProp(node, PICTURE_PROPS.flags) ?? 0;
	const on = (bit: number): boolean => (mode & bit) !== 0 && (mode & (bit << 16)) !== 0;
	if (on(BLACK_AND_WHITE)) out.colorMode = 'blackAndWhite';
	else if (on(GRAYSCALE)) out.colorMode = 'grayscale';
	const transparent = getProp(node, PICTURE_PROPS.transparent);
	if (transparent !== undefined && transparent >>> 24 === 0)
		out.transparentColor = [transparent, transparent >>> 8, transparent >>> 16]
			.map((part) => (part & 0xff).toString(16).padStart(2, '0').toUpperCase())
			.join('');
	return out;
}

const fraction = (value: number | undefined): number => ((value ?? 0) | 0) / 65536;

export function describePicture(shape: DrawingShape, group: XlsDrawingGroup): XlsPicture {
	const { node, obj, grouped } = shape;
	const picture: XlsPicture = {
		id: objectId(obj!),
		hidden: isShapeHidden(node),
		grouped,
	};
	const name = shapeName(node);
	const description = shapeDescription(node);
	const link = textProperty(node, PICTURE_LINK);
	const anchor = grouped ? undefined : readAnchor(childOf(node, OA.ClientAnchor)?.data);
	if (name) picture.name = name;
	if (description) picture.description = description;
	if (anchor) picture.anchor = anchor;
	const image = storedImage(group.entries()[pictureIndex(node) - 1]);
	if (image) {
		const { bytes, record } = image;
		const format = FORMATS[record.type]!;
		picture.format = format;
		const uid = bytes.subarray(record.body, record.body + 16);
		picture.uid = Array.from(uid, (byte) => byte.toString(16).padStart(2, '0')).join('');
		const head = record.body + (record.inst & 1 ? 33 : 17);
		if (format === 'bmp' && head + 12 <= record.end) {
			picture.widthPx = viewOf(bytes).getInt32(head + 4, true);
			picture.heightPx = Math.abs(viewOf(bytes).getInt32(head + 8, true));
		} else {
			const size = imagePixelSize(bytes.subarray(head, record.end), format);
			if (size) [picture.widthPx, picture.heightPx] = size;
		}
	}
	if (link && (!image || (getProp(node, PICTURE_PROPS.linkFlags) ?? 0) & LINK.linked)) picture.link = link;
	const crop = {
		left: fraction(getProp(node, CROP.left)),
		top: fraction(getProp(node, CROP.top)),
		right: fraction(getProp(node, CROP.right)),
		bottom: fraction(getProp(node, CROP.bottom)),
	};
	if (Object.values(crop).some((value) => value !== 0)) picture.crop = crop;
	Object.assign(picture, pictureLooks(node));
	return picture;
}

/** Whether an object is a chart with its records. */
export const isChart = ({ obj, host }: DrawingShape): boolean =>
	objectType(obj) === CHART_OBJECT && host.some((record) => record.op === 0x0809);

/** The chart substream among the records of a drawing object. */
export function chartSubstream(host: readonly XlsRec[]): XlsRec[] {
	const start = host.findIndex((record) => record.op === 0x0809);
	const end = host.map((record) => record.op).lastIndexOf(0x000a);
	return start < 0 || end < start ? [] : host.slice(start, end + 1);
}

/** Read a chart with the shapes, pictures and controls in it. */
function readWithShapes(records: XlsRec[], context: ShapeContext): ReturnType<typeof readChart> {
	const chart = readChart(records, context);
	if (!chart?.unsupported.includes(DRAWINGS)) return chart;
	const drawing = new XlsDrawing(records);
	const index = new ShapeIndex(drawing);
	const all = drawing.shapes();
	// Fractions of any chart are the points of one with a size of one point.
	const fractions = new ChartGrid(1, 1);
	const placed = <T extends { anchor?: XlsAnchor }>(shape: DrawingShape, { anchor: _cells, ...own }: T) => {
		const place = shape.grouped ? undefined : fractions.read(childOf(shape.node, OA.ClientAnchor)?.data);
		return place ? { ...own, position: fractions.bounds(place) } : own;
	};
	const controls = all.filter((shape) => isControl(shape) === true);
	chart.shapes = all.filter(isShape).map((shape) => placed(shape, describeShape(shape, index, context)));
	chart.pictures = all.filter(isPicture).map((shape) => {
		const groupId = index.groupOf(shape);
		return placed(shape, { ...describePicture(shape, context.group), ...(groupId === undefined ? {} : { groupId }) });
	});
	chart.controls = controls.map((shape) => placed(shape, describeControl(shape, index, context)));
	shareLinkedCells(chart.controls, all);
	const known = (shape: DrawingShape): boolean => isShape(shape) || isPicture(shape) || controls.includes(shape);
	if (all.every(known) && chart.pictures.every((picture) => picture.format || picture.link)) chart.unsupported = chart.unsupported.filter((item) => item !== DRAWINGS);
	return chart;
}

function describeChart(shape: DrawingShape, context: ShapeContext): XlsChart | undefined {
	const { node, obj, grouped, host } = shape;
	let chart: ReturnType<typeof readChart>;
	try {
		chart = readWithShapes(chartSubstream(host), context);
	} catch {
		return undefined;
	}
	const name = shapeName(node);
	const description = shapeDescription(node);
	const anchor = grouped ? undefined : readAnchor(childOf(node, OA.ClientAnchor)?.data);
	return (
		chart && {
			id: objectId(obj!),
			...(name ? { name } : {}),
			...(description ? { description } : {}),
			...(anchor ? { anchor } : {}),
			hidden: isShapeHidden(node),
			grouped,
			...chart,
		}
	);
}

export interface SheetObjects {
	pictures: XlsPicture[];
	charts: XlsChart[];
	/** False when a chart holds something its model does not describe. */
	chartsComplete: boolean;
	/** False when a picture object could not be read as one. */
	complete: boolean;
	shapes: XlsShape[];
	controls: XlsControl[];
	oleObjects: XlsOleObject[];
	/** Whether the sheet has objects that are none of the above. */
	others: boolean;
}

/** Pictures of one sheet substream; undefined when its drawing cannot be read. */
export function readSheetObjects(
	records: XlsRec[],
	group: XlsDrawingGroup,
	context: ChartContext,
): SheetObjects | undefined {
	try {
		const drawing = new XlsDrawing(records);
		const index = new ShapeIndex(drawing);
		const shapes = drawing.shapes();
		const pictures = shapes.filter(isPicture).map((shape) => {
			const groupId = index.groupOf(shape);
			return { ...describePicture(shape, group), ...(groupId === undefined ? {} : { groupId }) };
		});
		const ole = shapes.filter(isOleObject);
		const objects = shapes.filter((shape) => objectType(shape.obj) === PICTURE_OBJECT);
		const chartShapes = shapes.filter(isChart);
		const charts = chartShapes.flatMap((shape) => describeChart(shape, { ...context, group }) ?? []);
		const controls = shapes.filter((shape) => isControl(shape) === true).map((shape) => describeControl(shape, index, { ...context, group }));
		shareLinkedCells(controls, shapes);
		return {
			pictures,
			charts,
			shapes: shapes.filter(isShape).map((shape) => describeShape(shape, index, { ...context, group })),
			controls,
			oleObjects: ole.map((shape) => describeOleObject(shape, index, { ...context, group })),
			others: shapes.some((shape) => shape.obj && !isShape(shape) && !isControl(shape) && !KNOWN.includes(objectType(shape.obj)!)),
			chartsComplete:
				charts.length > 0 &&
				charts.length === chartShapes.length &&
				charts.every((chart) => !chart.unsupported.length),
			complete:
				objects.length === pictures.length + ole.length &&
				pictures.every((picture) => picture.format || picture.link),
		};
	} catch {
		// The rest of the workbook is still readable.
		return undefined;
	}
}

function readChartSheet(sheet: XlsSheet, records: XlsRec[], context: ShapeContext): void {
	try {
		const chart = readWithShapes(records, context);
		if (chart) sheet.charts = [{ id: 0, hidden: false, grouped: false, ...chart }];
	} catch {
		// The sheet stays listed without its chart.
	}
	if (!sheet.charts[0] || sheet.charts[0].unsupported.length) sheet.unsupported.push('charts');
}

/** Add the drawing objects to sheets already read. `starts` are the positions of their `BOF`. */
export function readDrawings(
	records: readonly XlsRecord[],
	starts: readonly (number | undefined)[],
	sheets: readonly XlsSheet[],
	workbook: Omit<ChartContext, 'budget'>,
): void {
	const drawn = sheets.map(
		({ unsupported, kind }) =>
			kind === 'chart' || ['pictures', 'charts', SHAPES].some((item) => unsupported.includes(item)),
	);
	if (!drawn.includes(true)) return;
	// Points a file really stores need a record each; the rest is room for sparse series.
	const context: ChartContext = {
		...workbook,
		budget: { points: 262144 + records.length * 4, work: 262144 + records.length * 64 },
	};
	let group: XlsDrawingGroup;
	try {
		const end = records.findIndex((record) => record.opcode === 0x000a);
		group = new XlsDrawingGroup(physicalRecords(records.slice(0, end + 1)));
	} catch {
		return;
	}
	sheets.forEach((sheet, index) => {
		const start = starts[index];
		if (!drawn[index] || start === undefined) return;
		let depth = 0;
		let end = start;
		for (; end < records.length; end++) {
			if (records[end]!.opcode === 0x0809) depth++;
			if (records[end]!.opcode === 0x000a && --depth === 0) break;
		}
		const own = physicalRecords(records.slice(start, end + 1));
		if (sheet.kind === 'chart') {
			readChartSheet(sheet, own, { ...context, group });
			return;
		}
		const objects = readSheetObjects(own, group, context);
		if (!objects) return;
		sheet.pictures = objects.pictures;
		sheet.charts = objects.charts;
		sheet.shapes = objects.shapes;
		sheet.controls = objects.controls;
		sheet.oleObjects = objects.oleObjects;
		if (!objects.others) sheet.unsupported = sheet.unsupported.filter((item) => item !== SHAPES);
		if (objects.chartsComplete)
			sheet.unsupported = sheet.unsupported.filter((item) => item !== 'charts');
		if (objects.complete)
			sheet.unsupported = sheet.unsupported.filter((item) => item !== 'pictures');
	});
}
