/**
 * Reads the pictures of a worksheet from its drawing and the workbook's picture
 * store. Image data is described here and decoded only on request.
 *
 * @module legacy-excel-object-read
 */
import { decodeBlip, imagePixelSize, isBlipRecord } from './doc-blip.js';
import { readArtRecord, type ArtRecord } from './doc-officeart.js';
import { readAnchor, type XlsAnchor } from './legacy-excel-anchor.js';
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
	/** Missing for a picture in a group, whose position belongs to the group. */
	anchor?: XlsAnchor;
	/** Part cut off each side, as a fraction of the image. */
	crop?: { left: number; top: number; right: number; bottom: number };
	hidden: boolean;
	grouped: boolean;
}

export const PICTURE_OBJECT = 0x08;
export const CHART_OBJECT = 0x05;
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
	} else if (link) picture.link = link;
	const crop = {
		left: fraction(getProp(node, CROP.left)),
		top: fraction(getProp(node, CROP.top)),
		right: fraction(getProp(node, CROP.right)),
		bottom: fraction(getProp(node, CROP.bottom)),
	};
	if (Object.values(crop).some((value) => value !== 0)) picture.crop = crop;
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

function describeChart(shape: DrawingShape, context: ChartContext): XlsChart | undefined {
	const { node, obj, grouped, host } = shape;
	let chart: ReturnType<typeof readChart>;
	try {
		chart = readChart(chartSubstream(host), context);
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
}

/** Pictures of one sheet substream; undefined when its drawing cannot be read. */
export function readSheetObjects(
	records: XlsRec[],
	group: XlsDrawingGroup,
	context: ChartContext,
): SheetObjects | undefined {
	try {
		const shapes = new XlsDrawing(records).shapes();
		const pictures = shapes.filter(isPicture).map((shape) => describePicture(shape, group));
		const objects = shapes.filter((shape) => objectType(shape.obj) === PICTURE_OBJECT);
		const chartShapes = shapes.filter(isChart);
		const charts = chartShapes.flatMap((shape) => describeChart(shape, context) ?? []);
		return {
			pictures,
			charts,
			chartsComplete:
				charts.length > 0 &&
				charts.length === chartShapes.length &&
				charts.every((chart) => !chart.unsupported.length),
			complete:
				objects.length === pictures.length &&
				pictures.every((picture) => picture.format || picture.link),
		};
	} catch {
		// The rest of the workbook is still readable.
		return undefined;
	}
}

function readChartSheet(sheet: XlsSheet, records: XlsRec[], context: ChartContext): void {
	try {
		const chart = readChart(records, context);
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
			kind === 'chart' || unsupported.includes('pictures') || unsupported.includes('charts'),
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
			readChartSheet(sheet, own, context);
			return;
		}
		const objects = readSheetObjects(own, group, context);
		if (!objects) return;
		sheet.pictures = objects.pictures;
		sheet.charts = objects.charts;
		if (objects.chartsComplete)
			sheet.unsupported = sheet.unsupported.filter((item) => item !== 'charts');
		if (objects.complete)
			sheet.unsupported = sheet.unsupported.filter((item) => item !== 'pictures');
	});
}
