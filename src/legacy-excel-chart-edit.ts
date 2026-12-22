/**
 * Changes a chart: its title, legend, axes, groups, series and formatting. The
 * records of everything else stay as they are. Formatting Excel 2007 and later
 * store next to a changed element as XML is dropped, because it would describe
 * the old state; Excel then uses the records changed here.
 *
 * @module legacy-excel-chart-edit
 */
import {
	AXIS_LABELS,
	AXIS_TARGETS,
	AXIS_TICKS,
	axisNodes,
	chartGroups,
	dataSeries,
	EMPTY_CELLS,
	groupRecord,
	groupType,
	LEGEND_POSITIONS,
	legendNode,
	LINE_STYLES,
	LINE_WEIGHTS,
	MARKERS,
	readCache,
	referenceNode,
	titleNode,
	type CacheTable,
	type XlsAxisLabels,
	type XlsAxisTicks,
	type XlsChart,
	type XlsChartAxisName,
	type XlsChartGrouping,
	type XlsChartLineStyle,
	type XlsChartLineWeight,
	type XlsChartMarkerType,
	type XlsLegendPosition,
} from './legacy-excel-chart-read.js';
import {
	CH,
	chartBody,
	field,
	find,
	findAll,
	node,
	seriesText,
	setField,
	textTarget,
	type ChartNode,
} from './legacy-excel-chart-records.js';
import { lineXml, readLineXml } from './legacy-excel-chart-line-xml.js';
import { compileFormula } from './legacy-excel-formula-compile.js';
import { ptgTokens } from './legacy-excel-ptg-rewrite.js';
import { ByteWriter, needsWide, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue, XlsRange } from './legacy-excel-workbook-types.js';

/** Chart types that can be created. */
export type XlsNewChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';

/** Plain text, or the cell the text comes from: `{ formula: 'Data!$B$1' }`. */
export type XlsChartTextInput = string | { formula: string };
/** `null` makes the formatting automatic again. */
export type XlsChartFillInput = { type: 'none' } | { type?: 'solid'; rgb: string } | null;
export type XlsChartLineInput =
	| { style?: XlsChartLineStyle; weight?: XlsChartLineWeight; rgb?: string }
	| null;
export type XlsChartMarkerInput =
	| { type: XlsChartMarkerType; size?: number; rgb?: string; borderRgb?: string }
	| null;

export interface XlsChartPointPatch {
	fill?: XlsChartFillInput;
	line?: XlsChartLineInput;
	/** Line and scatter charts. */
	marker?: XlsChartMarkerInput;
	/** Pie and doughnut: distance from the centre, as a percentage. */
	explosion?: number;
}
/** Changes to a series. `null` removes a name or the categories. */
export interface XlsChartSeriesPatch extends XlsChartPointPatch {
	name?: XlsChartTextInput | null;
	/** Reference to the values, such as `Data!$B$2:$B$9` or a defined name. */
	values?: string;
	/** Reference to the category labels, or to the horizontal values of a scatter chart. */
	categories?: string | null;
	/** Line and scatter charts. */
	smooth?: boolean;
}
export interface XlsChartSeriesInput extends XlsChartSeriesPatch {
	values: string;
	/** Position in `groups` of the group that shows the series. */
	group?: number;
}

/** Changes to an axis. `null` makes a value automatic again or removes the title. */
export interface XlsChartAxisPatch {
	title?: XlsChartTextInput | null;
	min?: number | null;
	max?: number | null;
	majorUnit?: number | null;
	minorUnit?: number | null;
	crossesAt?: number | 'max' | null;
	logarithmic?: boolean;
	betweenCategories?: boolean;
	labelInterval?: number;
	tickInterval?: number;
	reversed?: boolean;
	numFmt?: string | null;
	labels?: XlsAxisLabels;
	majorTicks?: XlsAxisTicks;
	minorTicks?: XlsAxisTicks;
	majorGridlines?: boolean;
	minorGridlines?: boolean;
	line?: boolean;
}

export interface XlsChartGroupPatch {
	/** Column, bar, line and area can replace each other, and so can pie and doughnut. */
	type?: XlsNewChartType;
	grouping?: XlsChartGrouping;
	overlap?: number;
	gap?: number;
	firstSliceAngle?: number;
	holeSize?: number;
	varyColors?: boolean;
}

export interface XlsChartOptions {
	emptyCells?: XlsChart['emptyCells'];
	visibleOnly?: boolean;
}

/** Values of a range, by row, for the copy a chart keeps of its data. */
export type ChartValues = (tab: number, range: XlsRange) => XlsCellValue[];

const MAX_POINTS = 32000;
const MAX_SERIES = 255;
const TEXT_AUTOMATIC = 0x10 | 0x20;
const TEXT_DELETED = 0x40;

function check(condition: boolean, reason = 'invalid-chart-value'): asserts condition {
	if (!condition) refuse(reason);
}
function position<T>(list: readonly T[], value: T): number {
	const index = list.indexOf(value);
	check(index >= 0);
	return index;
}
const integer = (value: number, low: number, high: number): number => {
	check(Number.isInteger(value) && value >= low && value <= high);
	return value;
};
const flag = (value: boolean): boolean => {
	check(typeof value === 'boolean');
	return value;
};

/** Order of the records that make up formatting; others follow them. */
const FORMAT_ORDER: readonly number[] = [
	0x105f,
	CH.lineFormat,
	CH.areaFormat,
	CH.pieFormat,
	CH.seriesFormat,
	CH.gelFrame,
	CH.markerFormat,
	CH.attachedLabel,
];
/** Order inside an axis. */
const AXIS_ORDER: readonly number[] = [
	CH.valueRange,
	CH.catSerRange,
	CH.axisExtension,
	0x0856,
	CH.numberFormat,
	CH.tick,
	CH.fontX,
];
const GROUP_ORDER: readonly number[] = [
	CH.bar,
	CH.line,
	0x1067,
	CH.pie,
	CH.area,
	CH.scatter,
	CH.crtLink,
	CH.seriesList,
	CH.chart3d,
	CH.legend,
];
const isMarker = ({ rec: { op } }: ChartNode): boolean =>
	op === CH.startBlock || op === CH.endBlock;

/** Replace the record of the same type, or insert one where the order puts it. */
function put(list: ChartNode[], item: ChartNode, order: readonly number[]): void {
	const { op } = item.rec;
	const at = list.findIndex((entry) => entry.rec.op === op);
	if (at >= 0) {
		list[at] = item;
		return;
	}
	const rank = order.indexOf(op);
	let to = 0;
	list.forEach((entry, i) => {
		const other = order.indexOf(entry.rec.op);
		if (other >= 0 && other < rank) to = i + 1;
	});
	list.splice(to, 0, item);
}
function drop(list: ChartNode[], test: (item: ChartNode) => boolean): void {
	for (let at = list.length - 1; at >= 0; at--) if (test(list[at]!)) list.splice(at, 1);
}

/** Shape formatting stored as XML. `part` is the element a shape format is for. */
const isXmlFormat =
	(part: number) =>
	(item: ChartNode): boolean =>
		item.rec.op === CH.shapeProperties && field(item, 12) === part;

interface ChartColor {
	index: number;
	/** The palette colour and the exact one, as the three bytes of a colour field. */
	value: number;
	exact: number;
	hex: string;
}
export class ChartEditor {
	readonly body: ChartNode[];
	readonly #cache: CacheTable[];
	#cacheChanged = false;

	constructor(
		private readonly editor: XlsWorkbookEditor,
		readonly root: ChartNode[],
		private readonly values: ChartValues,
	) {
		this.body = chartBody(root);
		this.#cache = readCache(root);
	}

	// --- formatting -----------------------------------------------------------

	#color(rgb: string): ChartColor {
		check(typeof rgb === 'string' && /^#?[0-9A-Fa-f]{6}$/.test(rgb), 'invalid-color');
		const hex = rgb.replace('#', '');
		const encoded = this.editor.styles.color({ rgb: hex }, 0x4d);
		const bytes = (text: string): number =>
			parseInt(text.slice(4, 6) + text.slice(2, 4) + text.slice(0, 2), 16);
		return {
			index: encoded.index,
			value: bytes(this.editor.styles.paletteColor(encoded.index) ?? hex),
			exact: bytes(hex),
			hex: hex.toUpperCase(),
		};
	}

	#line(input: XlsChartLineInput, old: ChartNode | undefined, more = 0): ChartNode {
		const out = new ByteWriter();
		if (!input) return node(CH.lineFormat, out.u32(0).u16(0).u16(0xffff).u16(9 | more).u16(0x4d));
		const automatic = !old || (field(old, 8) & 1) !== 0;
		const style = input.style ?? (automatic || field(old, 4) === 5 ? 'solid' : undefined);
		if (style === 'none')
			return node(CH.lineFormat, out.u32(0).u16(5).u16(0xffff).u16(8).u16(0x4d));
		const pattern = style === undefined ? field(old, 4) : position(LINE_STYLES, style);
		const weight =
			input.weight === undefined
				? automatic || field(old, 4) === 5
					? 0
					: field(old, 6)
				: position(LINE_WEIGHTS, input.weight) - 1;
		if (input.rgb !== undefined) {
			const color = this.#color(input.rgb);
			return node(
				CH.lineFormat,
				out.u32(color.value).u16(pattern).u16(weight & 0xffff).u16(more).u16(color.index),
			);
		}
		const kept = old && !automatic && field(old, 10) !== 0x4d;
		const color = kept ? viewOf(old.rec.data).getUint32(0, true) : 0;
		return node(
			CH.lineFormat,
			out
				.u32(color)
				.u16(pattern)
				.u16(weight & 0xffff)
				.u16(more | (kept ? 0 : 8))
				.u16(kept ? field(old, 10) : 0x4d),
		);
	}

	#fill(list: ChartNode[], input: XlsChartFillInput, frame: boolean): void {
		drop(list, (item) => item.rec.op === CH.gelFrame);
		const out = new ByteWriter();
		const automatic = frame ? 0x4e : 0x4d;
		if (!input) out.u32(frame ? 0xffffff : 0).u32(0).u16(1).u16(1).u16(automatic).u16(0x4d);
		else if (input.type === 'none') out.u32(0xffffff).u32(0).u16(0).u16(0).u16(0x4e).u16(0x4d);
		else {
			check(input.type === undefined || input.type === 'solid');
			const color = this.#color(input.rgb);
			out.u32(color.value).u32(0xffffff).u16(1).u16(0).u16(color.index).u16(9);
			// The record above can only name a palette colour.
			if (color.exact !== color.value) put(list, gelFrame(color.exact), FORMAT_ORDER);
		}
		put(list, node(CH.areaFormat, out), FORMAT_ORDER);
	}

	/** Make the area of a series automatic without touching the fill of its markers. */
	#area(list: ChartNode[]): void {
		const out = new ByteWriter().u32(0).u32(0).u16(1).u16(1).u16(0x4d).u16(0x4d);
		put(list, node(CH.areaFormat, out), FORMAT_ORDER);
	}

	#marker(input: XlsChartMarkerInput, old: ChartNode | undefined): ChartNode {
		const out = new ByteWriter();
		if (!input)
			return node(CH.markerFormat, out.u32(0).u32(0).u16(2).u16(1).u16(0x4d).u16(0x4d).u32(100));
		const type = position(MARKERS, input.type);
		const { size = old ? viewOf(old.rec.data).getUint32(16, true) / 20 : 5 } = input;
		check(typeof size === 'number' && size >= 2 && size <= 72);
		const fill = input.rgb === undefined ? undefined : this.#color(input.rgb);
		const edge = input.borderRgb === undefined ? fill : this.#color(input.borderRgb);
		return node(
			CH.markerFormat,
			out
				.u32(edge?.value ?? 0)
				.u32(fill?.value ?? 0)
				.u16(type)
				.u16(type && !fill && edge ? 0x10 : 0)
				.u16(edge?.index ?? 0x4d)
				.u16(fill?.index ?? 0x4d)
				.u32(Math.round(size * 20)),
		);
	}

	/** `lines` marks a series drawn as a line, `frame` an area that is not a series. */
	#format(list: ChartNode[], patch: XlsChartPointPatch, { frame = false, lines = false } = {}): void {
		if (patch.fill !== undefined || patch.line !== undefined) {
			const line = find(list, CH.lineFormat);
			const input = patch.line?.rgb;
			const rgb = input === undefined ? patch.line !== null && readLineXml(list) : this.#color(input).hex;
			if (!line || patch.line !== undefined)
				put(list, this.#line(patch.line ?? null, line), FORMAT_ORDER);
			if (!find(list, CH.areaFormat) || patch.fill !== undefined)
				this.#fill(list, patch.fill ?? null, frame);
			drop(list, isXmlFormat(0));
			const color = rgb && this.#color(rgb);
			// An area Excel wrote for a line is unused, but would enter the checksum.
			if (lines) this.#area(list);
			const xml = color && color.exact !== color.value && lineXml(list, color.hex);
			if (xml) {
				let end = list.length;
				while (end > 0 && list[end - 1]!.rec.op === CH.endBlock) end--;
				list.splice(end, 0, xml);
				this.#allowExtensions();
			}
		}
		if (patch.marker !== undefined) {
			put(list, this.#marker(patch.marker, find(list, CH.markerFormat)), FORMAT_ORDER);
			drop(list, isXmlFormat(1));
			// A line has no area to fill, so the exact fill is that of the markers.
			drop(list, (item) => item.rec.op === CH.gelFrame);
			const rgb = patch.marker?.rgb;
			const color = rgb === undefined ? undefined : this.#color(rgb);
			if (color && color.exact !== color.value) put(list, gelFrame(color.exact), FORMAT_ORDER);
		}
		if (patch.explosion !== undefined)
			put(
				list,
				node(CH.pieFormat, new ByteWriter().u16(integer(patch.explosion, 0, 400))),
				FORMAT_ORDER,
			);
		// The three records only occur together.
		if (!frame && (find(list, CH.lineFormat) || find(list, CH.pieFormat))) {
			if (!find(list, CH.lineFormat)) put(list, this.#line(null, undefined), FORMAT_ORDER);
			if (!find(list, CH.areaFormat)) this.#fill(list, null, false);
			if (!find(list, CH.pieFormat)) put(list, node(CH.pieFormat, [0, 0]), FORMAT_ORDER);
		}
	}

	setArea(part: 'chart' | 'plot', patch: Pick<XlsChartPointPatch, 'fill' | 'line'>): void {
		const { fill, line } = patch;
		const list = part === 'chart' ? this.body : findAll(this.body, CH.axisParent)[0]?.children;
		check(!!list, 'chart-layout-not-supported');
		let frame: ChartNode | undefined;
		if (part === 'chart') frame = find(list, CH.frame);
		else {
			const at = list.findIndex((item) => item.rec.op === CH.plotArea);
			frame = at < 0 ? undefined : list[at + 1];
			if (frame?.rec.op !== CH.frame) {
				frame = node(CH.frame, [0, 0, 3, 0], []);
				const group = list.findIndex((item) => item.rec.op === CH.chartFormat);
				list.splice(at < 0 ? group : at + 1, 0, ...(at < 0 ? [node(CH.plotArea)] : []), frame);
			}
		}
		if (!frame) {
			frame = node(CH.frame, [0, 0, 2, 0], []);
			const after = [0x00a0, 0x1064];
			const last = list.map((item) => after.includes(item.rec.op)).lastIndexOf(true);
			list.splice(last + 1, 0, frame);
		}
		frame.children ??= [];
		this.#format(frame.children, { fill, line }, { frame: true });
	}

	// --- references and texts -------------------------------------------------

	/** Tokens of a chart reference: absolute areas on sheets of this workbook, or a name. */
	#reference(text: string): Uint8Array {
		check(typeof text === 'string', 'invalid-chart-reference');
		const { references } = this.editor;
		const { rgce, extra } = compileFormula(text, references, { kind: 'name' });
		const tokens = ptgTokens(rgce);
		const first = tokens[0];
		if (tokens.length === 1 && first && (first.base === 0x23 || first.base === 0x39)) {
			const view = viewOf(rgce);
			const known = first.base === 0x23;
			const index = known ? view.getUint32(1, true) : view.getUint16(3, true);
			const ixti = known ? references.workbookXti() : view.getUint16(1, true);
			return new ByteWriter().u8(0x39).u16(ixti).u16(index).u16(0).done();
		}
		const allowed = [0x3a, 0x3b, 0x29, 0x10, 0x15];
		const areas = tokens.filter(({ base }) => base === 0x3a || base === 0x3b);
		if (extra.length || !areas.length || tokens.some(({ base }) => !allowed.includes(base)))
			refuse('invalid-chart-reference');
		const out = rgce.slice();
		const view = viewOf(out);
		const self = references.selfXtis();
		for (const { at, base } of areas) {
			if (!self.has(view.getUint16(at + 1, true))) refuse('invalid-chart-reference');
			out[at] = base;
			for (const col of base === 0x3a ? [at + 5] : [at + 7, at + 9])
				view.setUint16(col, view.getUint16(col, true) & 0xff, true);
		}
		return out;
	}

	/** Current values of a reference. A name must stand for cells to have any. */
	#points(rgce: Uint8Array, followed = false): XlsCellValue[] {
		const { references, stream } = this.editor;
		const xtis = references.xtis();
		const view = viewOf(rgce);
		const out: XlsCellValue[] = [];
		for (const { at, base } of ptgTokens(rgce)) {
			if (base === 0x39 || base === 0x23) {
				const index = base === 0x39 ? view.getUint16(at + 3, true) : view.getUint32(at + 1, true);
				const entry = references.names()[index - 1];
				const data = entry && stream.globals[entry.at]!.data;
				if (!data || followed) return [];
				const start = 15 + data[3]! * (data[14]! & 1 ? 2 : 1);
				return this.#points(data.slice(start, start + viewOf(data).getUint16(4, true)), true);
			}
			if (base !== 0x3a && base !== 0x3b) {
				if (![0x29, 0x10, 0x15].includes(base)) return [];
				continue;
			}
			const u16 = (offset: number): number => view.getUint16(at + offset, true);
			const span = xtis[u16(1)];
			const range =
				base === 0x3a
					? { firstRow: u16(3), lastRow: u16(3), firstCol: u16(5) & 0xff, lastCol: u16(5) & 0xff }
					: { firstRow: u16(3), lastRow: u16(5), firstCol: u16(7) & 0xff, lastCol: u16(9) & 0xff };
			if (!span || span.first !== span.last) refuse('invalid-chart-reference');
			const count =
				(range.lastRow - range.firstRow + 1) * (range.lastCol - range.firstCol + 1) + out.length;
			if (count > MAX_POINTS) refuse('chart-range-too-large');
			out.push(...this.values(span.first, range));
		}
		return out;
	}

	#setText(item: ChartNode, input: XlsChartTextInput | null): void {
		const list = (item.children ??= []);
		const old = referenceNode(item, 0);
		const at = old ? list.indexOf(old) : refuse('chart-layout-not-supported');
		const count = list[at + 1]?.rec.op === CH.seriesText ? 2 : 1;
		let text = '';
		let rgce = new Uint8Array();
		if (typeof input === 'string') text = input;
		else if (input) {
			rgce = new Uint8Array(this.#reference(input.formula));
			const value = this.#points(rgce)[0] ?? '';
			text = (typeof value === 'object' ? value.error : String(value)).slice(0, 255);
		}
		check(typeof text === 'string' && text.length <= 255 && !text.includes('\u0000'), 'invalid-chart-text');
		list.splice(
			at,
			count,
			reference(0, rgce.length ? 2 : input === null ? 0 : 1, rgce),
			...(input === null ? [] : [seriesText(text)]),
		);
	}

	setTitle(input: XlsChartTextInput | null): void {
		const old = titleNode(this.body, 1);
		if (input === null) {
			drop(this.body, (item) => item === old);
			// Excel titles a chart of one series by itself unless a deleted title says not to.
			if (dataSeries(this.body).length <= 1) this.#addTitle(this.#title(1, true));
			return;
		}
		if (old) this.#retitle(old, input);
		else {
			const title = this.#title(1, false);
			this.#setText(title, input);
			this.#addTitle(title);
		}
	}

	#addTitle(title: ChartNode): void {
		const list = this.body;
		const before = [CH.axisParent, CH.layout, 0x08a7, CH.dataTable] as number[];
		const last = list.map((item) => before.includes(item.rec.op)).lastIndexOf(true);
		check(last >= 0, 'chart-layout-not-supported');
		list.splice(last + 1, 0, title);
	}

	#retitle(title: ChartNode, input: XlsChartTextInput): void {
		if (field(title, 24) & TEXT_DELETED) {
			// Only a marker: it has neither position nor font.
			const fresh = this.#title(textTarget(title)!, false);
			title.rec = fresh.rec;
			title.children = fresh.children;
		}
		this.#setText(title, input);
		setField(title, 24, field(title, 24) & ~TEXT_AUTOMATIC);
		// Both describe the characters of the old text.
		drop(title.children!, ({ rec: { op } }) => op === CH.richText || op === CH.textRuns);
	}

	/** `Text` for a title: centred, automatic colour, at its default place. */
	#title(target: number, deleted: boolean): ChartNode {
		const flags = 0x01 | 0x80 | (deleted ? TEXT_DELETED | TEXT_AUTOMATIC : 0);
		const { index } = this.editor.styles.font(0, { size: target === 1 ? 12 : 10, bold: true });
		const data = new ByteWriter()
			.u8(2)
			.u8(2)
			.u16(1)
			.bytes(new Uint8Array(20))
			.u16(flags)
			.u16(0x4d)
			.u16(0)
			// The title of a vertical axis reads upwards.
			.u16(target === 2 && !this.#horizontal() ? 90 : 0);
		return node(CH.text, data, [
			positionNode(2, 2),
			// Unlike `XF`, this record counts fonts from 1.
			node(CH.fontX, new ByteWriter().u16(index < 4 ? index + 1 : index)),
			reference(0, 0),
			node(CH.objectLink, new ByteWriter().u16(target).u16(0).u16(0)),
		]);
	}

	#horizontal(): boolean {
		const group = chartGroups(this.body)[0];
		return !!group && groupType(group.node)?.type === 'bar';
	}

	// --- legend, axes, groups -------------------------------------------------

	setLegend(place: XlsLegendPosition | null): void {
		const old = legendNode(this.body);
		if (place === null) {
			if (old) drop(old.group.children!, (item) => item === old.node);
			return;
		}
		const type = position(LEGEND_POSITIONS, place);
		const vertical = place === 'left' || place === 'right' || place === 'corner';
		const data = new ByteWriter()
			.bytes(new Uint8Array(16))
			.u8(type)
			.u8(1)
			.u16(0x0f | (vertical ? 0x10 : 0));
		if (old) {
			const list = (old.node.children ??= []);
			old.node.rec.data = data.done();
			put(list, legendPosition(), [CH.position]);
			// Where the legend used to be.
			drop(list, ({ rec: { op } }) => op === CH.layout);
			const frame = find(list, CH.frame);
			if (frame) setField(frame, 2, 3);
			const last = [CH.position, CH.text, CH.frame] as number[];
			list.splice(
				list.map((item) => last.includes(item.rec.op)).lastIndexOf(true) + 1,
				0,
				legendLayout(type, frame ? 1 : 0),
			);
			return;
		}
		const group = chartGroups(this.body)[0]?.node;
		check(!!group?.children, 'chart-layout-not-supported');
		const text = node(
			CH.text,
			new ByteWriter().u8(2).u8(2).u16(1).bytes(new Uint8Array(20)).u16(0xb1).u16(0x4d).u32(0),
			[positionNode(2, 2), reference(0, 0)],
		);
		const frame = node(CH.frame, [0, 0, 3, 0], []);
		this.#format(frame.children!, { fill: null, line: null }, { frame: true });
		put(
			group.children,
			node(CH.legend, data, [legendPosition(), text, frame, legendLayout(type, 1)]),
			GROUP_ORDER,
		);
		this.#allowExtensions();
	}

	/** Extension records of charts need the record that announces them. */
	#allowExtensions(): void {
		if (find(this.root, 0x0850)) return;
		const ranges: [number, number][] = [
			[0x0850, 0x085a],
			[0x0861, 0x0861],
			[0x086a, 0x086b],
			[0x089d, 0x08a6],
		];
		const out = new ByteWriter().u16(0x0850).u16(0).u8(0x0e).u8(0x0e).u16(ranges.length);
		for (const [first, last] of ranges) out.u16(first).u16(last);
		this.root.splice(1, 0, node(0x0850, out));
	}

	setAxis(name: XlsChartAxisName, patch: XlsChartAxisPatch): void {
		const axis = axisNodes(this.body).find((item) => item.name === name);
		check(!!axis?.node.children, 'axis-not-found');
		const list = axis.node.children;
		if (patch.title !== undefined) this.#axisTitle(axis.parent, AXIS_TARGETS[axis.type]!, patch.title);
		this.#scale(list, patch);
		if (patch.numFmt !== undefined) {
			drop(list, (item) => item.rec.op === CH.numberFormat);
			if (patch.numFmt !== null) {
				const id = this.editor.styles.numberFormat(patch.numFmt);
				put(list, node(CH.numberFormat, new ByteWriter().u16(id)), AXIS_ORDER);
			}
		}
		const { labels, majorTicks, minorTicks } = patch;
		if (labels !== undefined || majorTicks !== undefined || minorTicks !== undefined) {
			const old = find(list, CH.tick);
			const data =
				old?.rec.data.slice() ??
				new ByteWriter().u8(2).u8(0).u8(3).u8(1).bytes(new Uint8Array(20)).u16(0x23).u16(0x4d).u16(0).done();
			check(data.length >= 30, 'malformed-records');
			if (majorTicks !== undefined) data[0] = position(AXIS_TICKS, majorTicks);
			if (minorTicks !== undefined) data[1] = position(AXIS_TICKS, minorTicks);
			if (labels !== undefined) data[2] = position(AXIS_LABELS, labels);
			put(list, node(CH.tick, data), AXIS_ORDER);
		}
		if (patch.line !== undefined) this.#axisLine(list, 0, flag(patch.line));
		if (patch.majorGridlines !== undefined) this.#axisLine(list, 1, flag(patch.majorGridlines));
		if (patch.minorGridlines !== undefined) this.#axisLine(list, 2, flag(patch.minorGridlines));
	}

	/** The axis line (0) or gridlines (1 major, 2 minor): an `AxisLine` and the `LineFormat` after it. */
	#axisLine(list: ChartNode[], part: number, shown: boolean): void {
		const at = list.findIndex((item) => item.rec.op === CH.axisLine && field(item, 0) === part);
		const old = at >= 0 && list[at + 1]?.rec.op === CH.lineFormat ? list[at + 1] : undefined;
		if (old && shown && field(old, 4) !== 5) return;
		if (at >= 0) list.splice(at, old ? 2 : 1);
		drop(list, isXmlFormat(part));
		if (!shown && part) return;
		const line = shown ? this.#line(null, undefined, part ? 0 : 4) : this.#line({ style: 'none' }, undefined);
		let to = -1;
		list.forEach((item, i) => {
			if (item.rec.op === CH.axisLine && field(item, 0) < part)
				to = i + (list[i + 1]?.rec.op === CH.lineFormat ? 2 : 1);
		});
		if (to < 0) {
			to = 0;
			list.forEach((item, i) => {
				if (AXIS_ORDER.includes(item.rec.op) || isMarker(item)) to = i + 1;
			});
			// Blocks opened for records further on stay in front of those.
			while (to > 0 && isMarker(list[to - 1]!)) to--;
		}
		list.splice(to, 0, node(CH.axisLine, [part, 0]), line);
	}

	#scale(list: ChartNode[], patch: XlsChartAxisPatch): void {
		const { min, max, majorUnit, minorUnit, crossesAt, logarithmic, reversed } = patch;
		const { betweenCategories, labelInterval, tickInterval } = patch;
		const range = find(list, CH.valueRange);
		const scale = [min, max, majorUnit, minorUnit];
		const between = [betweenCategories, labelInterval, tickInterval];
		const changed = (items: readonly unknown[]): boolean => items.some((item) => item !== undefined);
		if (range) {
			check(!changed(between), 'not-a-category-axis');
			if (!changed([...scale, crossesAt, logarithmic, reversed])) return;
			check(range.rec.data.length >= 42, 'malformed-records');
			const data = range.rec.data.slice();
			const view = viewOf(data);
			let flags = view.getUint16(40, true);
			const bit = (mask: number, on: boolean): void => {
				flags = on ? flags | mask : flags & ~mask;
			};
			[...scale, crossesAt === 'max' ? undefined : crossesAt].forEach((value, i) => {
				if (value === undefined) return;
				bit(1 << i, value === null);
				if (value === null) return;
				check(typeof value === 'number' && Number.isFinite(value));
				check((i !== 2 && i !== 3) || value > 0);
				view.setFloat64(i * 8, value, true);
			});
			if (crossesAt !== undefined) bit(0x80, crossesAt === 'max');
			if (logarithmic !== undefined) bit(0x20, flag(logarithmic));
			if (reversed !== undefined) bit(0x40, flag(reversed));
			const own = (i: number): number | undefined =>
				flags & (1 << i) ? undefined : view.getFloat64(i * 8, true);
			const [low, high, major, minor] = [own(0), own(1), own(2), own(3)];
			check(low === undefined || high === undefined || low < high);
			check(major === undefined || minor === undefined || minor <= major);
			check(!(flags & 0x20) || ((low ?? 1) > 0 && (high ?? 1) > 0));
			view.setUint16(40, flags, true);
			range.rec.data = data;
			return;
		}
		check(!changed([...scale, logarithmic]), 'not-a-value-axis');
		if (!changed([...between, crossesAt, reversed])) return;
		const categories = find(list, CH.catSerRange);
		const data = categories?.rec.data.slice() ?? new ByteWriter().u16(1).u16(1).u16(1).u16(1).done();
		check(data.length >= 8, 'malformed-records');
		const view = viewOf(data);
		let flags = view.getUint16(6, true);
		const bit = (mask: number, on: boolean): void => {
			flags = on ? flags | mask : flags & ~mask;
		};
		if (crossesAt !== undefined) {
			bit(2, crossesAt === 'max');
			if (crossesAt !== 'max') view.setUint16(0, integer(crossesAt ?? 1, 1, 31999), true);
		}
		if (labelInterval !== undefined) view.setUint16(2, integer(labelInterval, 1, 31999), true);
		if (tickInterval !== undefined) view.setUint16(4, integer(tickInterval, 1, 31999), true);
		if (betweenCategories !== undefined) bit(1, flag(betweenCategories));
		if (reversed !== undefined) bit(4, flag(reversed));
		view.setUint16(6, flags, true);
		put(list, node(CH.catSerRange, data), AXIS_ORDER);
		// Whether labels are left out automatically is stored apart.
		if (labelInterval !== undefined) drop(list, (item) => item.rec.op === 0x0856);
	}

	#axisTitle(parent: ChartNode, target: number, input: XlsChartTextInput | null): void {
		const list = parent.children!;
		const old = titleNode(list, target);
		if (input === null) drop(list, (item) => item === old);
		else if (old) this.#retitle(old, input);
		else {
			const title = this.#title(target, false);
			this.#setText(title, input);
			const last = list.map(({ rec: { op } }) => op === CH.axis || op === CH.text).lastIndexOf(true);
			list.splice(last + 1, 0, title);
		}
	}

	setGroup(index: number, patch: XlsChartGroupPatch): void {
		const group = chartGroups(this.body)[index]?.node;
		const old = group && groupType(group);
		const kind = group && groupRecord(group);
		check(!!group && !!old && !!kind, 'chart-group-not-found');
		const type = patch.type ?? old.type;
		const grouping = patch.grouping ?? (patch.type === undefined ? old.grouping : 'standard');
		const stacked = position(['standard', 'stacked', 'percent'], grouping);
		const stack = [0, 1, 3][stacked]!;
		const families: readonly string[][] = [
			['column', 'bar', 'line', 'area'],
			['pie', 'doughnut'],
			['scatter'],
		];
		if (type !== old.type && !families.some((all) => all.includes(type) && all.includes(old.type)))
			refuse('chart-type-change-not-supported');
		const { overlap, gap, firstSliceAngle, holeSize, varyColors } = patch;
		const bars = type === 'column' || type === 'bar';
		const wasBars = old.type === 'column' || old.type === 'bar';
		check(bars || (overlap === undefined && gap === undefined), 'not-a-bar-chart');
		check(families[1]!.includes(type) || firstSliceAngle === undefined, 'not-a-pie-chart');
		check(type === 'doughnut' || holeSize === undefined, 'not-a-doughnut-chart');
		check(!stacked || families[0]!.includes(type), 'grouping-not-supported');
		// Shadows and leader lines keep their bits.
		if (bars) {
			const flags = wasBars ? field(kind, 4) & ~7 : 0;
			const covers =
				overlap ??
				(wasBars && grouping === old.grouping ? undefined : stacked ? 100 : 0);
			const stored = covers === undefined ? field(kind, 0) : -integer(covers, -100, 100) & 0xffff;
			kind.rec = node(
				CH.bar,
				new ByteWriter()
					.u16(stored)
					.u16(gap === undefined ? (wasBars ? field(kind, 2) : 150) : integer(gap, 0, 500))
					.u16(flags | (type === 'bar' ? 1 : 0) | (stack << 1)),
			).rec;
		} else if (type === 'line' || type === 'area') {
			const flags = type === old.type ? field(kind, 0) & ~3 : 0;
			kind.rec = node(type === 'line' ? CH.line : CH.area, new ByteWriter().u16(flags | stack)).rec;
		} else if (type === 'pie' || type === 'doughnut') {
			const hole = type === 'pie' ? 0 : integer(holeSize ?? (field(kind, 2) || 50), 10, 90);
			const angle = firstSliceAngle === undefined ? field(kind, 0) : integer(firstSliceAngle, 0, 360);
			kind.rec = node(CH.pie, new ByteWriter().u16(angle).u16(hole).u16(field(kind, 4))).rec;
		}
		if (varyColors !== undefined)
			setField(group, 16, (field(group, 16) & ~1) | (flag(varyColors) ? 1 : 0));
	}

	setOptions({ emptyCells, visibleOnly }: XlsChartOptions): void {
		const item = find(this.body, CH.sheetProperties);
		check(!!item && item.rec.data.length >= 4, 'chart-layout-not-supported');
		if (visibleOnly !== undefined)
			setField(item, 0, (field(item, 0) & ~2) | (flag(visibleOnly) ? 2 : 0));
		if (emptyCells !== undefined) setField(item, 2, position(EMPTY_CELLS, emptyCells));
	}

	// --- series ---------------------------------------------------------------

	#series(index: number): ChartNode {
		return dataSeries(this.body)[index] ?? refuse('chart-series-not-found');
	}

	/** The formatting record of a series (`point` 0xffff) or one of its points. */
	#dataFormat(item: ChartNode, point: number): ChartNode {
		const list = item.children!;
		const formats = findAll(list, CH.dataFormat);
		const own = formats.find((entry) => field(entry, 0) === point);
		if (own) {
			own.children ??= [];
			return own;
		}
		const first = formats[0];
		const at = findAll(this.body, CH.series).indexOf(item);
		const added = node(
			CH.dataFormat,
			new ByteWriter().u16(point).u16(at).u16(first ? field(first, 4) : at).u16(0),
			[],
		);
		let to = list.map((entry) => entry.rec.op).lastIndexOf(CH.reference) + 1;
		while (list[to]?.rec.op === CH.seriesText) to++;
		// The series comes first, then its points in order.
		if (point !== 0xffff)
			for (const entry of formats)
				if (field(entry, 0) === 0xffff || field(entry, 0) < point) to = list.indexOf(entry) + 1;
		list.splice(to, 0, added);
		return added;
	}

	/** The series of a pivot chart follow its pivot table. */
	#ownData(): void {
		const pivot = [...this.root, ...this.body].some(
			({ rec: { op } }) => op === CH.pivotReference || op === CH.pivotLink,
		);
		check(!pivot, 'pivot-chart');
	}

	/** Whether a series is drawn as a line with markers; the others have a fill instead. */
	#drawsLines(item: ChartNode, patch: XlsChartPointPatch): boolean {
		const group = chartGroups(this.body)[field(find(item.children, CH.seriesToGroup), 0)];
		const type = group && groupType(group.node)?.type;
		const lines = type === 'line' || type === 'scatter' || type === 'radar';
		check(lines || patch.marker === undefined, 'series-has-no-markers');
		check(!lines || patch.fill === undefined, 'series-has-no-fill');
		check(patch.explosion === undefined || type === 'pie' || type === 'doughnut', 'not-a-pie-chart');
		return lines;
	}

	setSeries(index: number, patch: XlsChartSeriesPatch): void {
		const item = this.#series(index);
		const { name, values, categories, smooth, fill, line, marker, explosion } = patch;
		if (name !== undefined) this.#setText(item, name);
		if (values !== undefined) this.#setData(item, 1, values);
		if (categories !== undefined) this.#setData(item, 2, categories);
		const lines = this.#drawsLines(item, patch);
		check(lines || smooth === undefined, 'series-has-no-line');
		const formatted = [fill, line, marker, explosion].some((value) => value !== undefined);
		if (formatted || smooth !== undefined) {
			const { children } = this.#dataFormat(item, 0xffff);
			this.#format(children!, { fill, line, marker, explosion }, { lines });
			if (smooth !== undefined) {
				const old = field(find(children, CH.seriesFormat), 0);
				const next = (old & ~1) | (flag(smooth) ? 1 : 0);
				put(children!, node(CH.seriesFormat, new ByteWriter().u16(next)), FORMAT_ORDER);
			}
		}
	}

	setPoint(index: number, point: number, patch: XlsChartPointPatch): void {
		const item = this.#series(index);
		integer(point, 0, 31999);
		const { fill, line, marker, explosion } = patch;
		const lines = this.#drawsLines(item, patch);
		const { children } = this.#dataFormat(item, point);
		this.#format(children!, { fill, line, marker, explosion }, { lines });
	}

	#setData(item: ChartNode, id: 1 | 2, text: string | null): void {
		check(id === 2 || typeof text === 'string', 'invalid-chart-reference');
		this.#ownData();
		const list = item.children!;
		const old = referenceNode(item, id);
		check(!!old, 'chart-layout-not-supported');
		const rgce = text === null ? new Uint8Array() : this.#reference(text);
		const points = text === null ? [] : this.#points(rgce);
		const next = reference(id, rgce.length ? 2 : 0, rgce);
		// The number format stays with the axis unless the chart follows its cells.
		setField(next, 2, field(old, 2));
		setField(next, 4, field(old, 4));
		list[list.indexOf(old)] = next;
		const series = findAll(this.body, CH.series).indexOf(item);
		const table = this.#cache[id]!;
		table.delete(series);
		const cached = points.flatMap((value, i): [number, XlsCellValue][] =>
			value === null ? [] : [[i, value]],
		);
		if (cached.length) table.set(series, new Map(cached));
		setField(item, id === 1 ? 6 : 4, points.length);
		if (id === 2) setField(item, 0, points.some((value) => typeof value === 'string') ? 3 : 1);
		this.#cacheChanged = true;
	}

	addSeries(input: XlsChartSeriesInput): number {
		this.#ownData();
		const all = findAll(this.body, CH.series);
		check(all.length < MAX_SERIES, 'chart-series-limit');
		const { group = 0, ...patch } = input;
		const target = chartGroups(this.body)[group];
		check(!!target, 'chart-group-not-found');
		// Excel cannot save a bubble series without sizes.
		check(groupType(target!.node)?.type !== 'bubble', 'bubble-series-not-supported');
		check(patch.values !== undefined, 'invalid-chart-reference');
		const order = 1 + Math.max(-1, ...dataSeries(this.body).map((item) => {
			const format = find(item.children, CH.dataFormat);
			return format ? field(format, 4) : 0;
		}));
		const item = node(
			CH.series,
			new ByteWriter().u16(1).u16(1).u16(0).u16(0).u16(1).u16(0),
			[
				reference(0, 0),
				reference(1, 0),
				reference(2, 0),
				reference(3, 1),
				node(
					CH.dataFormat,
					new ByteWriter().u16(0xffff).u16(all.length).u16(order).u16(0),
					[],
				),
				node(CH.seriesToGroup, new ByteWriter().u16(group)),
			],
		);
		const list = this.body;
		const last = all[all.length - 1];
		const at = last
			? list.indexOf(last)
			: list.map(({ rec: { op } }) => op === 0x00a0 || op === 0x1064 || op === CH.frame).lastIndexOf(true);
		list.splice(at + 1, 0, item);
		const index = dataSeries(list).indexOf(item);
		this.setSeries(index, patch);
		return index;
	}

	/** Remove a series with its trend line, error bars and labels, and close the gap in every index. */
	removeSeries(index: number): void {
		this.#ownData();
		const item = this.#series(index);
		check(dataSeries(this.body).length > 1, 'last-chart-series');
		const all = findAll(this.body, CH.series);
		const at = all.indexOf(item);
		const gone = new Set([at]);
		all.forEach((entry, i) => {
			if (field(find(entry.children, CH.seriesParent), 0) === at + 1) gone.add(i);
		});
		const next = (i: number): number | undefined =>
			gone.has(i) ? undefined : i - [...gone].filter((other) => other < i).length;
		const order = this.#order(item, at);
		drop(this.body, (entry) => gone.has(all.indexOf(entry)));
		// A label is a `Text`, which later versions wrap in records of their own.
		for (const text of findAll(this.body, CH.text)) {
			const link = find(text.children, CH.objectLink);
			if (!link || field(link, 0) !== 4) continue;
			const series = next(field(link, 2));
			if (series === undefined) drop(this.body, (entry) => entry === text);
			else setField(link, 2, series);
		}
		for (const entry of findAll(this.body, CH.series)) {
			const list = entry.children!;
			for (const format of findAll(list, CH.dataFormat)) {
				setField(format, 2, next(field(format, 2)) ?? refuse('chart-layout-not-supported'));
				if (!find(list, CH.seriesParent) && field(format, 4) > order)
					setField(format, 4, field(format, 4) - 1);
				for (const block of blocks(format.children, 0x0e))
					setField(block, 6, next(field(block, 6)) ?? 0);
			}
			for (const block of blocks(list, 0x0c)) setField(block, 8, next(field(block, 8)) ?? 0);
			const parent = find(list, CH.seriesParent);
			if (parent) setField(parent, 0, next(field(parent, 0) - 1)! + 1);
		}
		for (const { node: group } of chartGroups(this.body)) {
			const list = find(group.children, CH.seriesList);
			if (!list) continue;
			const kept = Array.from({ length: field(list, 0) }, (_, i) => next(field(list, 2 + i * 2) - 1))
				.filter((i) => i !== undefined);
			const out = new ByteWriter().u16(kept.length);
			for (const i of kept) out.u16(i + 1);
			list.rec.data = out.done();
		}
		for (const table of this.#cache) {
			const moved = [...table].flatMap(([series, points]): [number, Map<number, XlsCellValue>][] => {
				const to = next(series);
				return to === undefined ? [] : [[to, points]];
			});
			table.clear();
			for (const [series, points] of moved) table.set(series, points);
		}
		// The one series left would give the chart its name as title.
		if (!titleNode(this.body, 1)) this.setTitle(null);
		this.#cacheChanged = true;
	}

	#order(item: ChartNode, fallback: number): number {
		const format = find(item.children, CH.dataFormat);
		return format ? field(format, 4) : fallback;
	}

	// --- data stored with the chart -------------------------------------------

	/** Read the values that the chart stores with it from the cells again. */
	refresh(): void {
		findAll(this.body, CH.series).forEach((item, series) => {
			for (const id of [1, 2] as const) {
				const data = referenceNode(item, id)?.rec.data;
				if (!data || data.length <= 8) continue;
				const points = this.#points(data.slice(8, 8 + viewOf(data).getUint16(6, true)));
				const cached = points.flatMap((value, i): [number, XlsCellValue][] => (value === null ? [] : [[i, value]]));
				this.#cache[id]!.set(series, new Map(cached));
			}
		});
		this.#cacheChanged = true;
	}

	/** The changed records. */
	finish(): ChartNode[] {
		balanceBlocks(this.root);
		if (this.#cacheChanged) this.#writeCache();
		return this.root;
	}

	#writeCache(): void {
		const { root } = this;
		const stored = new Set([CH.dimensions, CH.cacheIndex, 0x0201, 0x0203, 0x0204, 0x0205] as number[]);
		const start = root.findIndex((item) => stored.has(item.rec.op));
		check(start >= 0, 'chart-layout-not-supported');
		let end = start;
		while (root[end] && stored.has(root[end]!.rec.op)) end++;
		let rows = 0;
		const out: ChartNode[] = [];
		for (const id of [2, 1, 3]) {
			out.push(node(CH.cacheIndex, new ByteWriter().u16(id)));
			const cells = [...this.#cache[id]!].flatMap(([series, points]) =>
				[...points].map(([row, value]) => ({ row, series, value })),
			);
			cells.sort((a, b) => a.row - b.row || a.series - b.series);
			for (const { row, series, value } of cells) {
				rows = Math.max(rows, row + 1);
				out.push(cacheCell(row, series, value));
			}
		}
		const count = findAll(this.body, CH.series).length;
		const size = new ByteWriter().u32(0).u32(rows).u16(0).u16(count).u16(0);
		root.splice(start, end - start, node(CH.dimensions, size), ...out);
	}
}

/**
 * Future records lie in blocks that may start inside one element and end in
 * another. Without the element that held one end, the other end goes too.
 */
function balanceBlocks(root: ChartNode[]): void {
	const open: { list: ChartNode[]; item: ChartNode }[] = [];
	const orphans: { list: ChartNode[]; item: ChartNode }[] = [];
	const visit = (list: ChartNode[]): void => {
		for (const item of list) {
			if (item.rec.op === CH.startBlock) open.push({ list, item });
			else if (item.rec.op === CH.endBlock) {
				const kind = field(item, 4);
				const at = open.map((entry) => field(entry.item, 4)).lastIndexOf(kind);
				if (at < 0) orphans.push({ list, item });
				else orphans.push(...open.splice(at).slice(1));
			}
			if (item.children) visit(item.children);
		}
	};
	visit(root);
	for (const { list, item } of [...orphans, ...open]) list.splice(list.indexOf(item), 1);
}

const blocks = (list: readonly ChartNode[] | undefined, kind: number): ChartNode[] =>
	findAll(list, CH.startBlock).filter((item) => item.rec.data.length >= 12 && field(item, 4) === kind);

/** `BRAI`: data source of one part, by type (0 automatic, 1 literal, 2 reference). */
export const reference = (id: number, type: number, rgce: Uint8Array = new Uint8Array()): ChartNode =>
	node(CH.reference, new ByteWriter().u8(id).u8(type).u16(0).u16(0).u16(rgce.length).bytes(rgce));

export const positionNode = (topLeft: number, bottomRight: number, box: readonly number[] = [0, 0, 0, 0]): ChartNode => {
	const out = new ByteWriter().u16(topLeft).u16(bottomRight);
	for (const value of box) out.u32(value);
	return node(CH.position, out);
};
const legendPosition = (): ChartNode => positionNode(5, 2);

/**
 * `CrtLayout12`: the side of the chart a legend is on. Its checksum combines the
 * position, size and automatic flags of the legend (MS-XLS 2.4.66), which are 0
 * and 1 here.
 */
function legendLayout(type: number, automaticSize: number): ChartNode {
	return node(
		CH.layout,
		new ByteWriter()
			.u16(CH.layout)
			.bytes(new Uint8Array(10))
			.u32(automaticSize)
			.u16(type << 1)
			.bytes(new Uint8Array(42)),
	);
}

/** Solid fill with an exact colour, as the property table of a `GelFrame`. */
function gelFrame(color: number): ChartNode {
	const properties: [number, number][] = [
		[0x0180, 0],
		[0x0181, (color | 0x02000000) >>> 0],
		[0x0182, 0x10000],
		[0x0183, 0x02ffffff],
		[0x0184, 0x10000],
		[0x01bf, 0x001f001c],
	];
	const out = new ByteWriter().u16((properties.length << 4) | 3).u16(0xf00b).u32(properties.length * 6);
	for (const [id, value] of properties) out.u16(id).u32(value);
	return node(CH.gelFrame, out.u16(0x0003).u16(0xf122).u32(0));
}

function cacheCell(row: number, series: number, value: XlsCellValue): ChartNode {
	const out = new ByteWriter().u16(row).u16(series).u16(0);
	if (typeof value === 'number') return node(0x0203, out.f64(value));
	if (typeof value === 'string') {
		const text = value.slice(0, 255);
		const wide = needsWide(text);
		return node(0x0204, out.u16(text.length).u8(wide ? 1 : 0).chars(text, wide));
	}
	if (typeof value === 'boolean') return node(0x0205, out.u8(value ? 1 : 0).u8(0));
	const code = Object.entries(BIFF_ERRORS).find(([, text]) => text === value?.error)?.[0];
	return node(0x0205, out.u8(Number(code ?? 0x0f)).u8(1));
}
