/**
 * The exact colour of a chart line. `LineFormat` can only name a palette colour;
 * Excel 2007 and later store others as DrawingML in a `ShapePropsStream`, which
 * counts as long as its checksum fits the records it goes with.
 *
 * @module legacy-excel-chart-line-xml
 */
import { CH, field, find, node, nodeData, type ChartNode } from './legacy-excel-chart-records.js';
import { ByteWriter, viewOf } from './legacy-excel-stream-model.js';
import { msoCrc32 } from './legacy-excel-style-editor.js';

/** By `we + 1`, in EMU: the widths Excel gives the four weights. */
const WIDTHS = [3175, 12700, 25400, 38100];
const DASHES = ['', 'dash', 'sysDot', 'dashDot', 'lgDashDotDot'];

/** `LinePropertiesForShapePropsStreamChecksum` (MS-XLS 2.5.173). */
function lineChecksum(line: ChartNode): number {
	const { data } = line.rec;
	return msoCrc32([
		Uint8Array.of(data[10]!, data[4]!, (field(line, 6) + 1) & 0xff, data[8]! & 1),
		data.subarray(0, 4),
	]);
}

/** The line next to a fill that is automatic; with any other fill the checksum covers more. */
function plainLine(list: readonly ChartNode[] | undefined): ChartNode | undefined {
	const line = find(list, CH.lineFormat);
	const area = find(list, CH.areaFormat);
	return line && line.rec.data.length >= 12 && (!area || field(area, 10) & 1) ? line : undefined;
}

/** `context` is the element of the parent the stream is for, such as the gridlines (1) of an axis. */
export function readLineXml(list: readonly ChartNode[] | undefined, context = 0): string | undefined {
	const line = plainLine(list);
	const stream = line && list?.find((item) => item.rec.op === CH.shapeProperties && field(item, 12) === context);
	if (!stream || stream.rec.data.length < 25) return undefined;
	if (viewOf(stream.rec.data).getUint32(16, true) !== lineChecksum(line)) return undefined;
	const bytes = nodeData(stream).subarray(24, 24 + 4096);
	const xml = String.fromCharCode(...bytes);
	const match = /<a:ln\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"\s*\/>/.exec(xml);
	return match?.[1]!.toUpperCase();
}

/** Undefined when the line cannot have an exact colour. */
export function lineXml(list: readonly ChartNode[], rgb: string, context = 0): ChartNode | undefined {
	const line = plainLine(list);
	const dash = line && DASHES[field(line, 4)];
	if (!line || dash === undefined || field(line, 8) & 1) return undefined;
	const width = WIDTHS[(field(line, 6) + 1) & 0xffff] ?? 12700;
	const xml =
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
		'<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
		`<a:ln w="${width}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>` +
		`${dash ? `<a:prstDash val="${dash}"/>` : ''}</a:ln></a:spPr>`;
	return node(
		CH.shapeProperties,
		new ByteWriter()
			.u16(CH.shapeProperties)
			.bytes(new Uint8Array(10))
			.u16(context)
			.u16(0)
			.u32(lineChecksum(line))
			.u32(xml.length)
			.chars(xml, false),
	);
}
