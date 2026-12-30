/**
 * Form controls of BIFF8 in the form of Excel 5.0/95, and what all converted objects
 * have in common: their text, macros and references.
 *
 * @module legacy-excel-biff5-write-controls
 */
import { biff5Formula, type Biff5Links } from './legacy-excel-biff5-formulas.js';
import type { Biff5Losses } from './legacy-excel-biff5-losses.js';
import type { XlsAnchor } from './legacy-excel-anchor.js';
import type { ShapeGrid } from './legacy-excel-chart-grid.js';
import type { DrawingShape, XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { FT, objectParts } from './legacy-excel-object-record.js';
import { textRecordsOf, type XlsShape } from './legacy-excel-shape-read.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { parseTxoText } from './legacy-excel-workbook-sheet-extras.js';

export const TYPE = {
	group: 0, line: 1, rectangle: 2, oval: 3, arc: 4, chart: 5, text: 6, button: 7, picture: 8, polygon: 9,
	checkBox: 11, option: 12, editBox: 13, label: 14, dialog: 15, spinner: 16, scrollBar: 17, list: 18, groupBox: 19, dropDown: 20,
} as const;
export const NO_LINE = 0xff;
export const SYSTEM_TEXT = 0x40;
export const SYSTEM_BACK = 0x41;

/** Text with its alignment, rotation, `TxORuns` data and, in a dialog, the kind of button. */
export interface ShapeText {
	value: string;
	flags: number;
	rotation: number;
	runs?: Uint8Array;
	button?: number;
	/** The cell whose text it shows, as `#text` writes it. */
	link?: Uint8Array;
}
export const NO_TEXT: ShapeText = { value: '', flags: 0x0212, rotation: 0 };

export interface Item {
	name: string;
	type: number;
	flags: number;
	anchor: XlsAnchor;
	/** What follows the common part. `name` writes the name at its place. */
	body(name: ByteWriter): Uint8Array;
	/** Size of the formula of a macro, which is part of the common fields. */
	macro?: number;
	more?: XlsRec[];
}

export type Content = Omit<Item, 'name' | 'flags' | 'anchor'>;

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

/** Lines of a list with several selected ones, so that its object fits in one record. */
const MAX_LINES = 1000;
/** Longest data of one record. */
export const BIFF5_RECORD = 2080;
/** Fields that all objects have. */
const COMMON_SIZE = 34;
const MAX_RUNS = 100;
const CONTINUE = 0x003c;
const TEXT_LINKS = 'links of texts to cells';

export class Biff5ControlWriter {
	constructor(protected readonly context: ObjectContext) {}

	protected lose(part: string): void {
		this.context.losses.add(part, 1, this.context.tab);
	}

	/** A formula of a control with its size; an empty one when it has no form here. */
	#formula(shape: DrawingShape, ft: number): Uint8Array {
		const part = objectParts(shape.obj!.data)?.find((item) => item.ft === ft);
		return part && part.data.length > 6 ? this.converted(part.data) : new Uint8Array();
	}

	protected converted(formula: Uint8Array, part = 'references of controls'): Uint8Array {
		const size = viewOf(formula).getUint16(0, true) & 0x7fff;
		const tokens = biff5Formula(formula.subarray(6), size, this.context.links);
		if (!tokens || tokens.cut || tokens.bytes.length !== tokens.size) {
			this.lose(part);
			return new Uint8Array();
		}
		const out = new ByteWriter().u16(tokens.size).u32(0).bytes(tokens.bytes);
		return (out.length % 2 ? out.u8(0) : out).done();
	}

	protected macro(shape: DrawingShape): Uint8Array {
		const part = objectParts(shape.obj!.data)?.find((item) => item.ft === FT.macro);
		if (!part || part.data.length <= 6) return new Uint8Array();
		if (this.context.macros) return this.converted(part.data);
		this.lose('macros assigned to objects');
		return new Uint8Array();
	}

	/** The text of a shape from its `TXO`. */
	protected txo(shape: DrawingShape): ShapeText | undefined {
		const [head, ...rest] = textRecordsOf(shape.node, this.context.drawing);
		if (!head) return undefined;
		const view = viewOf(head.data);
		const value = parseTxoText({ opcode: head.op, offset: 0, data: head.data, continues: rest.map(({ data }) => data) }).replace(/\r\n?/g, '\n');
		const runs = view.getUint16(12, true) ? rest.at(-1)?.data : undefined;
		const size = head.data.length > 24 ? view.getUint16(16, true) : 0;
		const link = size > 6 ? this.converted(head.data.subarray(18, 18 + size), TEXT_LINKS) : undefined;
		return {
			value,
			...(link?.length ? { link } : {}),
			flags: view.getUint16(0, true) & 0x027e,
			rotation: view.getUint16(2, true) & 3,
			button: view.getUint16(4, true),
			...(runs ? { runs } : {}),
		};
	}

	/** A text box, button or label: the start of its data, then its text after the name. */
	protected textObject(type: number, macro: Uint8Array, start: ByteWriter, text: ShapeText | undefined): Content {
		const more: XlsRec[] = [];
		return { type, macro: macro.length, more, body: (name) => this.#text(start, text, name.bytes(macro).done(), more) };
	}

	/** Text that does not fit continues in records of its own, which go to `more`. */
	#text(out: ByteWriter, text: ShapeText | undefined, name: Uint8Array, more: XlsRec[]): Uint8Array {
		const { value, flags, rotation, runs, button } = text ?? NO_TEXT;
		const encoder = this.context.links.text;
		const bytes = encoder.encode(value, 0xffff);
		const formats = new ByteWriter();
		if (bytes.length && runs) {
			const fields = viewOf(runs);
			const last = Math.floor(runs.length / 8) - 1;
			if (last > MAX_RUNS) this.lose('fonts in long texts');
			for (let i = 0; i <= last; i++) {
				if (i >= MAX_RUNS && i < last) continue;
				const at = i * 8;
				const start = Math.min(fields.getUint16(at, true), value.length);
				formats.u16(encoder.measure(value.slice(0, start))).u16(fields.getUint16(at + 2, true)).u32(0);
			}
		}
		out.u16(bytes.length).u16(0).u16(formats.length).u32(0);
		// The rest of the record: alignment, buttons, name, text, cell and fonts.
		const used = COMMON_SIZE + out.length + 16 + name.length + bytes.length + (bytes.length % 2) + formats.length;
		// Excel opens no text with a cell that goes on in another record.
		const fits = !text?.link || used + text.link.length <= BIFF5_RECORD;
		if (!fits) this.lose(TEXT_LINKS);
		const link = (fits && text?.link) || new Uint8Array();
		out.u16(flags).u16(rotation).u16(0).u16(link.length).u16(0).u16(button ?? 0).u32(0).bytes(name);
		const room = (BIFF5_RECORD - COMMON_SIZE - out.length - formats.length - link.length) & ~1;
		out.bytes(bytes.subarray(0, room));
		if (out.length % 2) out.u8(0);
		for (let at = room; at < bytes.length; at += BIFF5_RECORD) more.push(rec(CONTINUE, bytes.slice(at, at + BIFF5_RECORD)));
		return out.bytes(link).bytes(formats.done()).done();
	}

	protected control(shape: DrawingShape, type: number): Content {
		const parts = objectParts(shape.obj!.data) ?? refuse('object-not-convertible');
		const part = (ft: number, size: number): Uint8Array => {
			const out = new Uint8Array(size);
			out.set((parts.find((item) => item.ft === ft)?.data ?? new Uint8Array()).subarray(0, size));
			return out;
		};
		const macro = this.macro(shape);
		const text = this.txo(shape);
		const three = (style: number[]): ByteWriter => new ByteWriter().bytes(Uint8Array.from(style)).u16(0);
		// Fills and lines as Excel writes them.
		const framed = [SYSTEM_TEXT, 0, 1, 1];
		const flat = [SYSTEM_BACK, SYSTEM_TEXT, 0, 0];
		const mark = [...flat, SYSTEM_BACK, NO_LINE, 0, 0];
		const box = [SYSTEM_BACK, SYSTEM_BACK, 1, 1, ...framed];
		const bar = [9, 9, 1, 0, 8, 0, 1, 0];
		/** The name and macro of a control, then its linked cell. */
		const labels = (out: ByteWriter, name: ByteWriter, ...formulas: Uint8Array[]): ByteWriter => {
			out.bytes(name.done()).u16(macro.length).bytes(macro);
			for (const formula of formulas) out.u16(formula.length).bytes(formula);
			return out;
		};
		const caption = (out: ByteWriter): ByteWriter => {
			const bytes = this.context.links.text.encode(text?.value ?? '', 0xffff);
			out.u16(bytes.length).bytes(bytes);
			return bytes.length % 2 ? out.u8(0) : out;
		};
		/** Alignment and rotation of a caption. */
		const settings = (out: ByteWriter): ByteWriter =>
			out.bytes(new Uint8Array(10)).u16((text ?? NO_TEXT).flags).u16((text ?? NO_TEXT).rotation).u32(0);
		switch (type) {
			case TYPE.button:
			case TYPE.label:
			case TYPE.dialog:
				return this.textObject(type, macro, three(type === TYPE.button ? [0x43, 0x43, 1, 0, 8, 0, 1, 0] : [...flat, ...framed]), text);
			case TYPE.checkBox:
			case TYPE.option: {
				const link = this.#formula(shape, FT.checkLink);
				return {
					type,
					body: (name) => {
						const out = settings(three(mark)).u16(0).bytes(part(FT.checkBox, 12));
						if (type === TYPE.option) out.bytes(part(FT.radioButton, 6)).bytes(new Uint8Array(6));
						caption(labels(out, name, link)).bytes(part(FT.checkData, 8));
						return (type === TYPE.option ? out.bytes(part(FT.radioData, 4)) : out).done();
					},
				};
			}
			case TYPE.editBox:
				return { type, body: (name) => caption(labels(settings(three(box)).bytes(new Uint8Array(8)), name)).bytes(part(FT.edit, 8)).done() };
			case TYPE.groupBox:
				return { type, body: (name) => caption(labels(settings(three(box)).bytes(new Uint8Array(20)), name)).bytes(part(FT.groupBox, 6)).done() };
			case TYPE.spinner:
			case TYPE.scrollBar: {
				const link = this.#formula(shape, FT.scrollLink);
				return { type, body: (name) => labels(three(bar).bytes(part(FT.scroll, 20)), name, link).done() };
			}
			case TYPE.list:
			case TYPE.dropDown:
				return this.#list(type, parts.find((item) => item.ft === FT.list)?.data ?? new Uint8Array(), (out, name, input) =>
					labels(three(type === TYPE.list ? box : [...flat, ...framed]).bytes(part(FT.scroll, 20)).bytes(out), name, this.#formula(shape, FT.scrollLink), input),
				);
			default:
				return refuse('object-not-convertible');
		}
	}

	/** `LbsData`: the range of the lines, their number and what is selected. */
	#list(type: number, data: Uint8Array, start: (extra: Uint8Array, name: ByteWriter, input: Uint8Array) => ByteWriter): Content {
		const view = viewOf(data);
		const size = data.length >= 2 ? view.getUint16(0, true) : 0;
		const at = 2 + size;
		if (data.length < at + 8) return refuse('object-not-convertible');
		const [lines, selected, style] = [0, 2, 4].map((offset) => view.getUint16(at + offset, true)) as [number, number, number];
		const input = size > 6 ? this.converted(data.subarray(2)) : new Uint8Array();
		// Lines that were typed instead of read from cells.
		if (style & 0x02 && lines) {
			this.lose('lines of lists without a range');
			return { type, body: (name) => this.#listTail(type, start(this.#listHead(type, 0, style), name, input), 0, 0, 0, style & ~0x30, data.subarray(at + 8)) };
		}
		const several = type === TYPE.list ? style & 0x30 : 0;
		const chosen = several ? data.subarray(data.length - lines) : new Uint8Array();
		if (several && (data.length < at + 8 + lines || lines > MAX_LINES)) return refuse('object-not-convertible');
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
