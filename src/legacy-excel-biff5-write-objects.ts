/**
 * Drawing objects and form controls of BIFF8 in the form of Excel 5.0/95, where each
 * object is one `OBJ` record. Shapes that came later become rectangles.
 *
 * @module legacy-excel-biff5-write-objects
 */
import { biff5Formula, BIFF5_ROWS, type Biff5Links } from './legacy-excel-biff5-formulas.js';
import type { Biff5Losses } from './legacy-excel-biff5-losses.js';
import { biff5EmptyPreview, biff5Image, biff5Preview } from './legacy-excel-biff5-write-pictures.js';
import { writeAnchor, type XlsAnchor } from './legacy-excel-anchor.js';
import { chartFrame } from './legacy-excel-biff5-write-charts.js';
import type { ShapeGrid } from './legacy-excel-chart-grid.js';
import { isControl } from './legacy-excel-control-read.js';
import { objectId, objectType, type DrawingShape, type XlsDrawing, type XlsDrawingGroup } from './legacy-excel-drawing.js';
import { chartSubstream, describePicture, isChart, isPicture, pictureIndex, readStoredPicture, shapeName, isShapeHidden } from './legacy-excel-object-read.js';
import { FT, objectParts, pictureSource } from './legacy-excel-object-record.js';
import { isOleObject } from './legacy-excel-ole-read.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import type { XlsPathStep, XlsShapePath } from './legacy-excel-shape-path.js';
import { textRecordsOf, type XlsShape, type XlsShapeFill, type XlsShapeLine } from './legacy-excel-shape-read.js';
import { ByteWriter, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import { parseTxoText } from './legacy-excel-workbook-sheet-extras.js';
import type { XlsColor } from './legacy-excel-workbook-types.js';
import { childOf } from './ppt/edit/record-node.js';
import { OA } from './ppt/record-types.js';

const TYPE = {
	group: 0, line: 1, rectangle: 2, oval: 3, arc: 4, chart: 5, text: 6, button: 7, picture: 8, polygon: 9,
	checkBox: 11, option: 12, editBox: 13, label: 14, dialog: 15, spinner: 16, scrollBar: 17, list: 18, groupBox: 19, dropDown: 20,
} as const;
/** `OBJ` flags: size and move with the cells, locked, in a group, hidden, always set, printed, made by Excel. */
const FLAG = { size: 0x02, move: 0x04, locked: 0x10, grouped: 0x80, hidden: 0x100, own: 0x200, print: 0x400, arrow: 0x8000 } as const;
/** `MSOLINEDASHING` names by the line styles of this version. */
const DASHES: Readonly<Record<string, number>> = {
	solid: 0, systemDash: 1, dash: 1, longDash: 1, systemDot: 2, dot: 2, systemDashDot: 3, dashDot: 3, longDashDot: 3, systemDashDotDot: 4, longDashDotDot: 4,
};
const NO_LINE = 0xff;
const SYSTEM_TEXT = 0x40;
const SYSTEM_BACK = 0x41;
const COMMENT = 0x19;
/** `FtPioGrbit`: a control, and one with its own data. */
const ACTIVEX = 0x30;
/** Points of a freeform lie in a square of this size. */
const SQUARE = 0x4000;
const MAX_POINTS = 500;
/** Parts of the size of a chart that positions in it count in. */
const CHART_UNITS = 4000;
const CURVE_PARTS = 8;

interface Item {
	type: number;
	flags: number;
	anchor: XlsAnchor;
	/** What follows the common part. `name` writes the name at its place. */
	body(name: ByteWriter): Uint8Array;
	/** Size of the formula of a macro, which is part of the common fields. */
	macro?: number;
	more?: XlsRec[];
}

export interface ObjectContext {
	links: Biff5Links;
	losses: Biff5Losses;
	palette: readonly string[];
	tab: number;
	drawing: XlsDrawing;
	pictures: XlsDrawingGroup;
	grid: ShapeGrid;
	shapes: readonly XlsShape[];
	/** Set for the shapes in a chart, whose positions are parts of its size. */
	inChart?: boolean;
	/** Converted records of a chart with this object number. */
	chart(records: readonly XlsRec[], id: number): XlsRec[];
	/** Whether macros of the workbook are kept, as those of macro sheets are. */
	macros: boolean;
	/** Turns a picture of another format into a PNG or BMP file. */
	convertPicture?: (picture: Uint8Array) => Uint8Array | undefined;
}

/** `RRGGBB` or a palette entry as an entry of the palette. */
export function paletteIndex(color: XlsColor | undefined, palette: readonly string[], automatic: number): number {
	if (!color || color.auto) return automatic;
	if (color.index !== undefined && color.index <= SYSTEM_BACK && color.index >= 8) return color.index;
	const rgb = color.rgb ?? palette[color.index ?? -1];
	if (!rgb) return automatic;
	const parts = (value: string): number[] => [0, 2, 4].map((at) => parseInt(value.slice(at, at + 2), 16));
	const wanted = parts(rgb);
	let best = 8;
	let least = Infinity;
	palette.slice(0, 64).forEach((entry, i) => {
		if (i < 8) return;
		const own = parts(entry);
		const distance = own.reduce((sum, value, k) => sum + (value - wanted[k]!) ** 2, 0);
		if (distance < least) [least, best] = [distance, i];
	});
	return best;
}

const pictureFlags = (data: Uint8Array): number => objectParts(data)?.find(({ ft }) => ft === FT.pictureFlags)?.data[0] ?? 0;
const isActiveX = (shape: DrawingShape): boolean => shape.obj !== undefined && isOleObject(shape) && (pictureFlags(shape.obj.data) & ACTIVEX) !== 0;

export class Biff5ObjectWriter {
	/** New object numbers by the old ones. */
	readonly numbers = new Map<number, number>();
	/** Storages of embedded and linked files that are used. */
	readonly storages: number[] = [];
	#count = 0;

	constructor(private readonly context: ObjectContext) {}

	#lose(part: string): void {
		this.context.losses.add(part, 1, this.context.tab);
	}

	records(): XlsRec[] {
		const all = this.context.drawing.shapes().filter(({ obj }) => objectType(obj) !== COMMENT);
		const made = all.map((shape) => {
			const item = this.#convert(shape);
			if (!item) return undefined;
			const id = ++this.#count;
			if (shape.obj) this.numbers.set(objectId(shape.obj), id);
			return { shape, item, id };
		});
		return made.flatMap((entry, at) => {
			if (!entry) return [];
			const { shape, item, id } = entry;
			let next = 0;
			if (item.type === TYPE.group) {
				// The object after the last member of the group.
				const outside = made.slice(at + 1).find((other) => other && !other.shape.groups.some(({ owner }) => owner === shape.owner));
				next = outside?.id ?? 0;
			}
			return this.#records(shape, item, id, next);
		});
	}

	#records(shape: DrawingShape, item: Item, id: number, next: number): XlsRec[] {
		const text = this.context.links.text.encode(shapeName(shape.node) ?? '', 255);
		const name = new ByteWriter();
		if (text.length) name.u8(text.length).bytes(text);
		if (name.length % 2) name.u8(0);
		const body = item.body(name);
		if (item.type === TYPE.group) viewOf(body).setUint16(4, next, true);
		const out = new ByteWriter().u32(id).u16(item.type).u16(id).u16(item.flags);
		out.bytes(this.#cells(item.anchor)).u16(item.macro ?? 0).u16(0).u16(text.length).u16(0).bytes(body);
		return [rec(0x005d, out.done()), ...(item.more ?? [])];
	}

	#cells(anchor: XlsAnchor): Uint8Array {
		if (!this.context.inChart) return writeAnchor(anchor).subarray(2);
		const out = new ByteWriter();
		for (const { x, y } of [anchor.from, anchor.to]) for (const value of [x, y]) out.u16(0).u16(Math.round(Math.max(0, Math.min(1, value)) * CHART_UNITS));
		return out.done();
	}

	#convert(shape: DrawingShape): Item | undefined {
		const type = objectType(shape.obj);
		const part = isChart(shape) ? 'charts' : isActiveX(shape) ? 'ActiveX controls' : isOleObject(shape) ? 'embedded objects' : isPicture(shape) ? 'pictures' : isControl(shape) ? 'controls' : 'drawings';
		try {
			if (type === undefined) return refuse('object-not-convertible');
			const anchor = this.#anchor(shape);
			const base = { flags: this.#flags(shape, anchor), anchor };
			if (part === 'charts') return { ...base, ...this.#chart(shape) };
			if (part === 'embedded objects' || part === 'ActiveX controls') return { ...base, ...this.#embedded(shape) };
			if (part === 'pictures') return { ...base, ...this.#picture(shape) };
			if (part === 'controls') return { ...base, ...this.#control(shape, type) };
			return { ...base, ...this.#shape(shape) };
		} catch (error) {
			if (!(error instanceof XlsRefusal)) throw error;
			this.#lose(part);
			return undefined;
		}
	}

	#anchor(shape: DrawingShape): XlsAnchor {
		const { grid } = this.context;
		let anchor = shape.grouped ? undefined : grid.read(childOf(shape.node, OA.ClientAnchor)?.data);
		if (!anchor) {
			const frame = frameOf(shape, grid);
			if (!frame) return refuse('object-not-convertible');
			anchor = grid.locate(frame, 'move');
		}
		if (anchor.from.row >= BIFF5_ROWS) refuse('row-limit');
		if (anchor.to.row >= BIFF5_ROWS) anchor = { ...anchor, to: { ...anchor.to, row: BIFF5_ROWS - 1, y: 1 } };
		return anchor;
	}

	#flags({ obj, node, grouped }: DrawingShape, { placement }: XlsAnchor): number {
		const own = viewOf(obj!.data).getUint16(8, true);
		let flags = FLAG.own | (placement === 'moveAndSize' ? FLAG.size | FLAG.move : placement === 'move' ? FLAG.move : 0);
		if (own & 0x01) flags |= FLAG.locked;
		if (own & 0x10) flags |= FLAG.print;
		if (own & 0x100) flags |= FLAG.arrow;
		if (grouped) flags |= FLAG.grouped;
		if (isShapeHidden(node)) flags |= FLAG.hidden;
		return flags;
	}

	/** A formula of a control with its size; an empty one when it has no form here. */
	#formula(shape: DrawingShape, ft: number): Uint8Array {
		const part = objectParts(shape.obj!.data)?.find((item) => item.ft === ft);
		return part && part.data.length > 6 ? this.#converted(part.data) : new Uint8Array();
	}
	#converted(formula: Uint8Array): Uint8Array {
		const size = viewOf(formula).getUint16(0, true) & 0x7fff;
		const tokens = biff5Formula(formula.subarray(6), size, this.context.links);
		if (!tokens || tokens.cut || tokens.bytes.length !== tokens.size) {
			this.#lose('references of controls');
			return new Uint8Array();
		}
		const out = new ByteWriter().u16(tokens.size).u32(0).bytes(tokens.bytes);
		return (out.length % 2 ? out.u8(0) : out).done();
	}
	#macro(shape: DrawingShape): Uint8Array {
		const part = objectParts(shape.obj!.data)?.find((item) => item.ft === FT.macro);
		if (!part || part.data.length <= 6) return new Uint8Array();
		if (this.context.macros) return this.#converted(part.data);
		this.#lose('macros assigned to objects');
		return new Uint8Array();
	}

	#fill(fill: XlsShapeFill | undefined): number[] {
		if (!fill?.visible) return [9, 9, 0, 0];
		if (fill.type !== 'solid' && fill.type !== 'background') this.#lose('patterns, gradients and pictures behind shapes');
		return [9, paletteIndex(fill.color, this.context.palette, SYSTEM_BACK), 1, 0];
	}
	#line(line: XlsShapeLine | undefined): number[] {
		if (!line?.visible) return [8, NO_LINE, 1, 0];
		const width = line.width < 0.375 ? 0 : line.width < 1.05 ? 1 : line.width < 1.65 ? 2 : 3;
		return [paletteIndex(line.color, this.context.palette, SYSTEM_TEXT), DASHES[line.dash] ?? 0, width, 0];
	}

	#shape(shape: DrawingShape): Pick<Item, 'type' | 'body' | 'macro'> {
		const { node, obj } = shape;
		const model = this.context.shapes.find(({ id }) => id === objectId(obj!)) ?? refuse('object-not-convertible');
		if (model.kind === 'group') return { type: TYPE.group, body: (name) => new ByteWriter().bytes(new Uint8Array(22)).bytes(name.done()).done() };
		if (model.kind === 'wordArt') return refuse('object-not-convertible');
		const macro = this.#macro(shape);
		if (model.rotation) this.#lose('rotation of shapes');
		const fill = this.#fill(model.fill);
		const line = this.#line(model.line);
		const named = (out: ByteWriter, name: ByteWriter): Uint8Array => out.bytes(name.done()).bytes(macro).done();
		const head = (frame: number): ByteWriter => new ByteWriter().bytes(Uint8Array.from([...fill, ...line])).u16(frame);
		const own = { macro: macro.length };
		const start = model.flipH ? (model.flipV ? 2 : 1) : model.flipV ? 3 : 0;
		if (model.kind === 'line' || model.kind === 'connector') {
			if (model.type !== 'line' && model.type !== 'straightConnector1') this.#lose('bends of connectors');
			return { ...own, type: TYPE.line, body: (name) => named(new ByteWriter().bytes(Uint8Array.from(line)).u16(arrows(model.line)).u8(start).u8(0), name) };
		}
		const shadow = 0;
		const text = textRecordsOf(node, this.context.drawing);
		if (text.length && viewOf(text[0]!.data).getUint16(10, true)) {
			if (!['textBox', 'rectangle'].includes(model.type ?? model.kind) && model.kind !== 'textBox') this.#lose('outlines of shapes');
			return { ...own, type: TYPE.text, body: (name) => this.#text(head(shadow), text, named(new ByteWriter(), name)) };
		}
		if (model.kind === 'freeform' && model.path) {
			const points = polygon(model.path);
			if (!points) return refuse('object-not-convertible');
			const closed = model.path.steps.some((step) => 'close' in step);
			return {
				...own,
				type: TYPE.polygon,
				more: [rec(0x00a9, points)],
				body: (name) => named(head(closed || model.fill?.visible ? 0x51 : 0x50).u16(1).bytes(new Uint8Array(8)).u16(points.length / 4).bytes(new Uint8Array(10)), name),
			} as Pick<Item, 'type' | 'body' | 'macro'>;
		}
		if (model.type === 'ellipse') return { ...own, type: TYPE.oval, body: (name) => named(head(shadow), name) };
		if (model.type === 'arc') return { ...own, type: TYPE.arc, body: (name) => named(new ByteWriter().bytes(Uint8Array.from([...fill, ...line])).u8(start).u8(0), name) };
		const round = model.type === 'roundRectangle' || model.type === 'roundedRectangle';
		if (!round && model.type !== 'rectangle' && model.kind !== 'textBox') this.#lose('outlines of shapes');
		return { ...own, type: TYPE.rectangle, body: (name) => named(head(shadow | (round ? 1 : 0)), name) };
	}

	/** Text of a text box, button or label from its `TXO`; `name` stands between its settings and characters. */
	#text(out: ByteWriter, records: readonly XlsRec[], name: Uint8Array, button = 0): Uint8Array {
		const [head, ...rest] = records;
		const { text } = this.context.links;
		const view = head && viewOf(head.data);
		const value = head ? parseTxoText({ opcode: head.op, offset: 0, data: head.data, continues: rest.map(({ data }) => data) }).replace(/\r\n?/g, '\n') : '';
		const bytes = text.encode(value, 0xffff);
		const runs = new ByteWriter();
		const formatting = view && view.getUint16(12, true) ? rest.at(-1)?.data : undefined;
		if (bytes.length && formatting) {
			const fields = viewOf(formatting);
			for (let at = 0; at + 8 <= formatting.length; at += 8) {
				const start = Math.min(fields.getUint16(at, true), value.length);
				runs.u16(text.measure(value.slice(0, start))).u16(fields.getUint16(at + 2, true)).u32(0);
			}
		}
		out.u16(bytes.length).u16(0).u16(runs.length).u32(0);
		out.u16(view ? view.getUint16(0, true) & 0x027e : 0x0212).u16(view ? view.getUint16(2, true) & 3 : 0).u32(0);
		out.u16(0).u16(button).u32(0).bytes(name).bytes(bytes);
		if (bytes.length % 2) out.u8(0);
		return out.bytes(runs.done()).done();
	}

	#picture(shape: DrawingShape): Pick<Item, 'type' | 'body' | 'macro' | 'more'> {
		const { pictures, losses, tab } = this.context;
		const picture = describePicture(shape, pictures);
		const image = this.#image(shape, (file) => biff5Image(file, picture.crop));
		if (!image) return refuse('picture-format-not-supported');
		if (picture.rotation || picture.flipH || picture.flipV || picture.brightness || picture.contrast || picture.colorMode) losses.add('rotation and colour changes of pictures', 1, tab);
		const macro = this.#macro(shape);
		return { type: TYPE.picture, macro: macro.length, more: [rec(0x007f, image)], body: (name) => pictureBody(image, 1, new Uint8Array(), name.bytes(macro)) };
	}

	/** The picture of a shape in the form that `make` gives it, by way of the caller's converter if need be. */
	#image(shape: DrawingShape, make: (file: Uint8Array | undefined) => Uint8Array | undefined): Uint8Array | undefined {
		const { pictures, convertPicture } = this.context;
		const file = readStoredPicture(pictures.entries()[pictureIndex(shape.node) - 1]);
		return make(file) ?? (file && convertPicture ? make(convertPicture(file.slice())) : undefined);
	}

	#embedded(shape: DrawingShape): Pick<Item, 'type' | 'body' | 'macro' | 'more'> {
		const { data } = shape.obj!;
		const source = pictureSource(data);
		const flags = pictureFlags(data);
		// Controls of other programs came later. Excel keeps a picture of them.
		if (flags & ACTIVEX) {
			const picture = this.#picture(shape);
			this.#lose('ActiveX controls');
			return picture;
		}
		if (!source?.formula) return refuse('object-not-convertible');
		const frame = frameOf(shape, this.context.grid);
		let image = this.#image(shape, biff5Preview);
		const tail = new ByteWriter();
		let formula: Uint8Array;
		if (source.location !== undefined) {
			const progId = this.context.links.text.encode(source.className ?? 'Package', 255);
			const own = new ByteWriter().u16(5).u32(0).u8(2).u32(0).u8(3).u8(progId.length).u8(0).bytes(progId);
			formula = (own.length % 2 ? own.u8(0) : own).done();
			const storage = viewOf(data).getUint32(source.location, true);
			this.storages.push(storage);
			tail.u32(storage);
		} else {
			const part = objectParts(data)!.find(({ ft }) => ft === FT.pictureFormula)!;
			formula = this.#converted(part.data.subarray(2));
			if (!formula.length) return refuse('object-not-convertible');
		}
		if (!image) {
			image = biff5EmptyPreview(frame?.width ?? 72, frame?.height ?? 72);
			this.#lose('previews of embedded objects');
		}
		const macro = this.#macro(shape);
		return {
			type: TYPE.picture,
			macro: macro.length,
			more: [rec(0x007f, image)],
			body: (name) => new ByteWriter().bytes(pictureBody(image, 1 | (flags & 0x0a), formula, name.bytes(macro))).bytes(tail.done()).done(),
		};
	}

	#chart(shape: DrawingShape): Pick<Item, 'type' | 'body' | 'macro' | 'more'> {
		const source = chartSubstream(shape.host);
		const records = this.context.chart(source, objectId(shape.obj!));
		const macro = this.#macro(shape);
		const { palette } = this.context;
		const { fill, line, shadow } = chartFrame(source);
		const color = (rgb: string, automatic: number): number => paletteIndex({ rgb }, palette, automatic);
		const fills = fill ? [color(fill.back, 9), color(fill.color, SYSTEM_BACK), fill.pattern, 0] : [9, SYSTEM_BACK, 1, 0];
		const lines = line ? [color(line.color, SYSTEM_TEXT), line.style === 5 ? NO_LINE : line.style, Math.max(0, Math.min(3, line.width + 1)), 0] : [8, 0, 1, 1];
		return {
			type: TYPE.chart,
			macro: macro.length,
			more: records,
			body: (name) =>
				new ByteWriter().bytes(Uint8Array.from([...fills, ...lines])).u16(shadow ? 2 : 0).bytes(new Uint8Array(18)).bytes(name.done()).bytes(macro).done(),
		};
	}

	#control(shape: DrawingShape, type: number): Pick<Item, 'type' | 'body' | 'macro'> {
		const parts = objectParts(shape.obj!.data) ?? refuse('object-not-convertible');
		const part = (ft: number, size: number): Uint8Array => {
			const out = new Uint8Array(size);
			out.set((parts.find((item) => item.ft === ft)?.data ?? new Uint8Array()).subarray(0, size));
			return out;
		};
		const macro = this.#macro(shape);
		const text = textRecordsOf(shape.node, this.context.drawing);
		const three = (style: number[]): ByteWriter => new ByteWriter().bytes(Uint8Array.from(style)).u16(0);
		const flat = [SYSTEM_BACK, SYSTEM_TEXT, 0, 0, SYSTEM_BACK, NO_LINE, 0, 0];
		const box = [SYSTEM_BACK, SYSTEM_BACK, 1, 1, 0, 0, 1, 1];
		const automatic = [9, 9, 1, 0, 8, NO_LINE, 1, 0];
		/** The name and macro of a control, then its linked cell. */
		const labels = (out: ByteWriter, name: ByteWriter, ...formulas: Uint8Array[]): ByteWriter => {
			out.bytes(name.done()).u16(macro.length).bytes(macro);
			for (const formula of formulas) out.u16(formula.length).bytes(formula);
			return out;
		};
		const caption = (out: ByteWriter): ByteWriter => {
			const [head, ...rest] = text;
			const value = head ? parseTxoText({ opcode: head.op, offset: 0, data: head.data, continues: rest.map(({ data }) => data) }) : '';
			const bytes = this.context.links.text.encode(value, 0xffff);
			out.u16(bytes.length).bytes(bytes);
			return bytes.length % 2 ? out.u8(0) : out;
		};
		/** Alignment and rotation of a caption. */
		const settings = (out: ByteWriter): ByteWriter => {
			const view = text[0] && viewOf(text[0].data);
			return out
				.bytes(new Uint8Array(10))
				.u16(view ? view.getUint16(0, true) & 0x027e : 0x0212)
				.u16(view ? view.getUint16(2, true) & 3 : 0)
				.u32(0);
		};
		switch (type) {
			case TYPE.button:
			case TYPE.label:
			case TYPE.dialog: {
				const button = text[0] ? viewOf(text[0].data).getUint16(4, true) : 0;
				return { type, macro: macro.length, body: (name) => this.#text(three(type === TYPE.button ? [0x43, 0x43, 1, 0, 8, NO_LINE, 1, 0] : flat), text, name.bytes(macro).done(), button) };
			}
			case TYPE.checkBox:
			case TYPE.option: {
				const link = this.#formula(shape, FT.checkLink);
				return {
					type,
					body: (name) => {
						const out = settings(three(flat)).u16(0).bytes(part(FT.checkBox, 12));
						if (type === TYPE.option) out.bytes(part(FT.radioButton, 6)).bytes(new Uint8Array(6));
						caption(labels(out, name, link)).bytes(part(FT.checkData, 8));
						return (type === TYPE.option ? out.bytes(part(FT.radioData, 4)) : out).done();
					},
				};
			}
			case TYPE.editBox:
				return { type, body: (name) => caption(labels(settings(three(box)).bytes(new Uint8Array(8)), name)).bytes(part(FT.edit, 8)).done() };
			case TYPE.groupBox:
				return { type, body: (name) => caption(labels(settings(three(flat)).bytes(new Uint8Array(20)), name)).bytes(part(FT.groupBox, 6)).done() };
			case TYPE.spinner:
			case TYPE.scrollBar: {
				const link = this.#formula(shape, FT.scrollLink);
				return { type, body: (name) => labels(three(automatic).bytes(part(FT.scroll, 20)), name, link).done() };
			}
			case TYPE.list:
			case TYPE.dropDown:
				return this.#list(shape, type, parts.find((item) => item.ft === FT.list)?.data ?? new Uint8Array(), (out, name, input) =>
					labels(three(type === TYPE.list ? box : automatic).bytes(part(FT.scroll, 20)).bytes(out), name, this.#formula(shape, FT.scrollLink), input),
				);
			default:
				return refuse('object-not-convertible');
		}
	}

	/** `LbsData`: the range of the lines, their number and what is selected. */
	#list(shape: DrawingShape, type: number, data: Uint8Array, start: (extra: Uint8Array, name: ByteWriter, input: Uint8Array) => ByteWriter): Pick<Item, 'type' | 'body'> {
		const view = viewOf(data);
		const size = data.length >= 2 ? view.getUint16(0, true) : 0;
		const at = 2 + size;
		if (data.length < at + 8) return refuse('object-not-convertible');
		const [lines, selected, style] = [0, 2, 4].map((offset) => view.getUint16(at + offset, true)) as [number, number, number];
		const input = size > 6 ? this.#converted(data.subarray(2)) : new Uint8Array();
		// Lines that were typed instead of read from cells.
		if (style & 0x02 && lines) {
			this.#lose('lines of lists without a range');
			return { type, body: (name) => this.#listTail(type, start(this.#listHead(type, 0, style), name, input), 0, 0, 0, style & ~0x30, data.subarray(at + 8)) };
		}
		const several = type === TYPE.list ? style & 0x30 : 0;
		const chosen = several ? data.subarray(data.length - lines) : new Uint8Array();
		if (several && data.length < at + 8 + lines) return refuse('object-not-convertible');
		void shape;
		return {
			type,
			body: (name) => {
				const out = this.#listTail(type, start(this.#listHead(type, selected, style), name, input), lines, selected, 0, style, data.subarray(at + 8));
				return several ? new ByteWriter().bytes(out).bytes(chosen).done() : out;
			},
		};
	}
	/** A combo box repeats what its list has. */
	#listHead(type: number, selected: number, style: number): Uint8Array {
		const out = new Uint8Array(type === TYPE.list ? 24 : 46);
		if (type === TYPE.dropDown) {
			viewOf(out).setUint16(6, selected, true);
			viewOf(out).setUint16(8, style, true);
		}
		return out;
	}
	#listTail(type: number, out: ByteWriter, lines: number, selected: number, edit: number, style: number, drop: Uint8Array): Uint8Array {
		out.u16(lines).u16(selected).u16(type === TYPE.list ? style & 0x38 : style).u16(edit);
		if (type === TYPE.dropDown) {
			const view = viewOf(drop);
			out.u16(drop.length >= 2 ? view.getUint16(0, true) : 0).u16(drop.length >= 4 ? view.getUint16(2, true) : 8).u32(0);
		}
		return out.done();
	}
}

function pictureBody(image: Uint8Array, flags: number, formula: Uint8Array, name: ByteWriter): Uint8Array {
	const out = new ByteWriter().bytes(Uint8Array.of(9, 9, 0, 0, 8, NO_LINE, 1, 0)).u16(0);
	out.u16(image[0]!).u32(0).u16(formula.length).u16(0).u16(flags).u32(0);
	return out.bytes(name.done()).bytes(formula).done();
}

const SIZES = ['small', 'medium', 'large'];

/** Arrowheads of a line: at its end, or at both ends. */
function arrows(line: XlsShapeLine | undefined): number {
	const [start, end] = [line?.start, line?.end].map((item) => (item && item.type !== 'none' ? item : undefined));
	const shown = end ?? start;
	if (!shown) return 0x0110;
	const style = (start && end ? 3 : 1) + (shown.type === 'open' ? 0 : 1);
	const at = (value: string): number => Math.max(0, SIZES.indexOf(value));
	return style | (at(shown.width) << 4) | (at(shown.length) << 8);
}

/** Points of an outline in one piece, with curves as short lines. */
function polygon({ width, height, steps }: XlsShapePath): Uint8Array | undefined {
	const points: [number, number][] = [];
	const push = (x: number, y: number): void => void points.push([x / width, y / height]);
	let last: [number, number] = [0, 0];
	for (const [at, step] of steps.entries() as IterableIterator<[number, XlsPathStep]>) {
		if ('move' in step) {
			if (at) return undefined;
			last = [step.move[0], step.move[1]];
			push(...last);
		} else if ('line' in step) {
			last = [step.line[0], step.line[1]];
			push(...last);
		} else if ('curve' in step) {
			const [x1, y1, x2, y2, x, y] = step.curve;
			for (let i = 1; i <= CURVE_PARTS; i++) {
				const t = i / CURVE_PARTS;
				const mix = (a: number, b: number, c: number, d: number): number =>
					(1 - t) ** 3 * a + 3 * (1 - t) ** 2 * t * b + 3 * (1 - t) * t ** 2 * c + t ** 3 * d;
				push(mix(last[0], x1, x2, x), mix(last[1], y1, y2, y));
			}
			last = [x, y];
		} else if (points.length) points.push(points[0]!);
		if (points.length > MAX_POINTS) return undefined;
	}
	if (points.length < 2) return undefined;
	const out = new ByteWriter();
	for (const point of points) for (const value of point) out.u16(Math.max(0, Math.min(SQUARE, Math.round(value * SQUARE))));
	return out.done();
}


