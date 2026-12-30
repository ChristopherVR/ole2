/**
 * Drawing objects and form controls of Excel 5.0/95 as BIFF8 shapes. BIFF5 describes
 * each object in one `OBJ` record; BIFF8 has an Office Art shape beside it.
 *
 * @module legacy-excel-biff5-objects
 */
import { readAnchor, type XlsAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import type { ShapeGrid } from './legacy-excel-chart-grid.js';
import { art, XlsDrawing, XlsDrawingGroup, type ArtNode } from './legacy-excel-drawing.js';
import { setLabels } from './legacy-excel-object-edit.js';
import { classFormula } from './legacy-excel-ole-read.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { atom, container } from './ppt/edit/record-node.js';
import { OA } from './ppt/record-types.js';
import { encodePngParts } from './utils/png-encoder.js';

const TYPE = {
	group: 0,
	line: 1,
	rectangle: 2,
	oval: 3,
	arc: 4,
	chart: 5,
	text: 6,
	button: 7,
	picture: 8,
	polygon: 9,
	editBox: 13,
	dialog: 15,
	checkBox: 11,
	option: 12,
	label: 14,
	spinner: 16,
	scrollBar: 17,
	list: 18,
	groupBox: 19,
	dropDown: 20,
} as const;
const CONTROLS: ReadonlySet<number> = new Set([7, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]);
/** Shape types of Office Art. */
const SHAPES: Readonly<Record<number, number>> = {
	[TYPE.line]: 20,
	[TYPE.rectangle]: 1,
	[TYPE.oval]: 3,
	[TYPE.arc]: 19,
	[TYPE.chart]: 201,
	[TYPE.text]: 202,
	[TYPE.picture]: 75,
	[TYPE.polygon]: 0,
};
const HOST_CONTROL = 201;
const GRBIT = { size: 0x02, move: 0x04, locked: 0x10, grouped: 0x80, hidden: 0x100, print: 0x400 } as const;
/** `MSOLINEDASHING` for the line styles 0 to 4. */
const DASHES = [0, 7, 6, 9, 10];
/** Dots in the background colour of the fill patterns 2 to 18, a byte for each of eight rows. */
const PATTERNS = [
	'55aa55aa55aa55aa', '8822882288228822', '77dd77dd77dd77dd', '0000ffff0000ffff',
	'3333333333333333', '3399cc663399cc66', 'cc993366cc993366', '6699996666999966',
	'0099006600990066', '00ffffff00ffffff', '7777777777777777', '77bbddee77bbddee',
	'eeddbb77eeddbb77', '0077777700777777', '55bb55ee55bb55ee', '77ffddff77ffddff',
	'7ffff7ff7ffff7ff',
];
/** Line widths in EMU, as Excel converts them: hairline, thin, medium and thick. */
const WIDTHS = [1, 9525, 17145, 24765];
const NO_LINE = 0xff;
/** Token for the data of an object, and what comes before the name of its class. */
const EMBEDDED = 0x02;
const CLASS_NAME = 3;
const CHILD_ANCHOR = 0xf00f;
const TXO = 0x01b6;
const ERROR_TOKEN = 0x1c;
const MAX_RECORD = 8224;
const CONTINUE = 0x003c;

/** Tokens converted to BIFF8, or undefined. */
export type TokenConverter = (tokens: Uint8Array, size: number) => Uint8Array | undefined;

interface Text {
	value: string;
	runs: { start: number; font: number }[];
	flags: number;
	rotation: number;
	/** Default, help, cancel and dismiss button of a dialog. */
	button: number;
	/** `ObjFmla` of the cell whose text it shows. */
	link?: Uint8Array;
}

export interface Biff5Object {
	type: number;
	id: number;
	flags: number;
	anchor: XlsAnchor;
	/** The same corners in a chart, in fractions of its size. */
	inChart: XlsAnchor;
	name: string;
	/** Back colour, pattern colour, pattern, automatic. */
	fill?: Uint8Array;
	/** Colour, style, width, automatic. */
	line?: Uint8Array;
	frame: number;
	text?: Text;
	/** Arrows and start corner of a line. */
	arrow?: number;
	corner?: number;
	points?: number;
	/** Whether the last point of a polygon is joined to the first. */
	closed?: boolean;
	/** The object after the last one of a group. */
	next?: number;
	/** `OBJ` parts after the common one. */
	parts?: ByteWriter;
	/** Set when the assigned macro could not be converted. */
	macroLost?: boolean;
	/** Set when the cell of the text could not be converted. */
	linkLost?: boolean;
	/** What a picture shows besides itself: an embedded or linked file, or cells. */
	source?: { flags: number; formula: Uint8Array; storage?: number };
}

const NAMED_LAST = new Set<number>([TYPE.group, TYPE.line, TYPE.rectangle, TYPE.oval, TYPE.arc, TYPE.polygon]);

class Reader {
	at = 0;
	readonly #view: DataView;
	constructor(readonly data: Uint8Array) {
		this.#view = viewOf(data);
	}
	take(size: number): Uint8Array {
		if (this.at + size > this.data.length) refuse('malformed-records');
		this.at += size;
		return this.data.subarray(this.at - size, this.at);
	}
	u8(): number {
		return this.take(1)[0]!;
	}
	u16(): number {
		this.take(2);
		return this.#view.getUint16(this.at - 2, true);
	}
	get left(): number {
		return this.data.length - this.at;
	}
	/** Bytes of a field that is padded to an even length. */
	even(size: number): Uint8Array {
		const out = this.take(size);
		if (size % 2 && this.left) this.at++;
		return out;
	}
}

/** Read one `OBJ` record. `formula` converts the references of controls; `more` has the rest of a long text. */
export function readBiff5Object(
	data: Uint8Array,
	text: (bytes: Uint8Array) => string,
	formula: TokenConverter,
	more: readonly Uint8Array[] = [],
): Biff5Object {
	const r = new Reader(data);
	r.take(4);
	const [type, id, flags] = [r.u16(), r.u16(), r.u16()];
	const cells = r.take(16);
	const macro = r.u16();
	r.take(2);
	const nameSize = r.u16();
	r.take(2);
	const anchor =
		readAnchor(new ByteWriter().u16(0).bytes(cells).done()) ?? refuse('malformed-records');
	anchor.placement = flags & GRBIT.size ? 'moveAndSize' : flags & GRBIT.move ? 'move' : 'free';
	const out: Biff5Object = { type, id, flags, anchor, inChart: chartAnchor(cells, anchor), name: '', frame: 0 };
	const control = (part: number, body: Uint8Array): void => {
		out.parts ??= new ByteWriter();
		out.parts.u16(part).u16(body.length).bytes(body);
	};
	/** `ObjFmla` of a given size, empty when it cannot be converted. */
	const reference = (size: number): Uint8Array => {
		const field = new Reader(r.even(size));
		const count = field.u16();
		field.take(4);
		const tokens = formula(field.take(count), count);
		if (!tokens) return new Uint8Array();
		const body = new ByteWriter().u16(tokens.length).u32(0).bytes(tokens);
		return (tokens.length % 2 ? body.u8(0) : body).done();
	};
	const assign = (size: number): void => {
		const body = reference(size);
		if (body.length) control(0x04, body);
		else out.macroLost = true;
	};
	const name = (): void => {
		if (nameSize) {
			// Where only the name follows, Excel shows the shape without a name that has a wrong size.
			const drawn = NAMED_LAST.has(type);
			if (drawn && 1 + nameSize > r.left) return;
			const bytes = r.even(1 + nameSize);
			if (bytes[0] === nameSize) out.name = text(bytes.subarray(1));
			else if (!drawn) refuse('malformed-records');
		}
		if (macro && !CONTROLS.has(type)) assign(macro);
	};
	const frame = (): void => {
		out.fill = r.take(4);
		out.line = r.take(4);
		out.frame = r.u16();
	};
	/** Alignment and rotation of a text, and the size of its characters, runs and linked cell. */
	const textHead = (): { count: number; runs: number; flags: number; rotation: number; link: number } => {
		const count = r.u16();
		r.take(2);
		const runs = r.u16();
		r.take(4);
		const head = { count, runs, flags: r.u16(), rotation: 0, link: 0 };
		// Excel writes no alignment for a shape without text: top left, locked.
		if (!(head.flags & 0x0e) || !(head.flags & 0x70)) head.flags = 0x0212;
		const turn = r.u16();
		head.rotation = turn <= 3 ? turn : 0;
		r.take(2);
		head.link = r.u16();
		return head;
	};
	/** The linked cell and the fonts of a text end the first record, however long the text is. */
	const longText = (count: number, runs: number): Uint8Array => {
		const room = r.left - runs;
		if (count <= room || room < 0) return r.even(count);
		const out = new ByteWriter().bytes(r.take(room));
		for (const part of more) out.bytes(part);
		return out.length < count ? refuse('malformed-records') : out.done().slice(0, count);
	};
	/** A reference to cells after its size, which is 0 without one. */
	const link = (): Uint8Array => {
		const size = r.u16();
		return size ? reference(size) : new Uint8Array();
	};
	/** The name of a control and its macro. */
	const controlName = (): void => {
		name();
		const size = r.u16();
		if (size) assign(size);
	};
	const caption = (head: { flags: number; rotation: number }): void => {
		const count = r.u16();
		const value = text(r.even(count));
		out.text = { value, runs: [], flags: head.flags, rotation: head.rotation, button: 0 };
	};
	switch (type) {
		case TYPE.group:
			r.take(4);
			out.next = r.u16();
			r.take(16);
			name();
			break;
		case TYPE.line:
			out.line = r.take(4);
			out.arrow = r.u16();
			out.corner = r.u8();
			r.take(1);
			name();
			break;
		case TYPE.rectangle:
		case TYPE.oval:
			frame();
			name();
			break;
		case TYPE.arc:
			out.fill = r.take(4);
			out.line = r.take(4);
			out.corner = r.u8();
			r.take(1);
			name();
			break;
		case TYPE.chart:
			frame();
			r.take(18);
			name();
			break;
		case TYPE.polygon:
			frame();
			out.closed = (r.take(2)[1]! & 1) !== 0;
			r.take(10);
			out.points = r.u16();
			r.take(8);
			name();
			break;
		case TYPE.picture: {
			frame();
			r.take(6);
			const size = r.u16();
			r.take(2);
			const flags = r.u16() & 0x0f;
			r.take(4);
			name();
			if (size) out.source = { flags, ...pictureSource(r, size, reference) };
			break;
		}
		case TYPE.text:
		case TYPE.button:
		case TYPE.label:
		case TYPE.dialog: {
			frame();
			const head = textHead();
			r.take(2);
			const button = r.u16();
			r.take(4);
			name();
			if (macro && CONTROLS.has(type)) assign(macro);
			// Where a text does not fit beside its cell, Excel writes an error for the cell and leaves the last font out.
			if (head.link && head.count + head.runs + head.link > r.left) head.runs -= 8;
			const bytes = longText(head.count, head.runs + head.link);
			// The text is worth more than the error.
			const cell = head.link ? reference(head.link) : undefined;
			const kept = cell && cell.length > 6 && cell[6] !== ERROR_TOKEN;
			if (cell && !kept) out.linkLost = true;
			const value = text(bytes);
			const runs: Text['runs'] = [];
			for (let i = 0; i + 8 <= head.runs; i += 8) {
				// Runs count bytes, which are not characters in double-byte code pages.
				const start = text(bytes.subarray(0, r.u16())).length;
				const font = r.u16();
				r.take(4);
				if (start < value.length) runs.push({ start, font });
			}
			out.text = { value, runs, flags: head.flags, rotation: head.rotation, button, ...(kept ? { link: cell } : {}) };
			break;
		}
		case TYPE.checkBox:
		case TYPE.option: {
			frame();
			const head = textHead();
			r.take(2);
			control(0x0a, r.take(12));
			if (type === TYPE.option) {
				control(0x0b, r.take(6));
				r.take(6);
			}
			controlName();
			const reference = link();
			if (reference.length) control(0x14, reference);
			caption(head);
			control(0x12, r.take(8));
			if (type === TYPE.option) control(0x11, r.take(4));
			break;
		}
		case TYPE.editBox: {
			frame();
			const head = textHead();
			r.take(8);
			controlName();
			caption({ ...head, flags: 0x0212 });
			control(0x10, r.take(8));
			break;
		}
		case TYPE.groupBox: {
			frame();
			const head = textHead();
			r.take(20);
			controlName();
			caption(head);
			control(0x0f, r.take(6));
			break;
		}
		case TYPE.spinner:
		case TYPE.scrollBar: {
			frame();
			control(0x0c, r.take(20));
			controlName();
			const reference = link();
			if (reference.length) control(0x0e, reference);
			break;
		}
		case TYPE.list:
		case TYPE.dropDown: {
			frame();
			control(0x0c, r.take(20));
			// A combo box repeats the data of its list first.
			r.take(type === TYPE.list ? 24 : 46);
			controlName();
			const [reference, input] = [link(), link()];
			const rest = new Reader(r.data.subarray(r.at));
			// Lines, selection, style and for a combo box the lines it drops; what is absent makes an empty list.
			const [lines, selected, style, , , shown] = Array.from({ length: 6 }, () => (rest.left >= 2 ? rest.u16() : 0)) as [number, number, number, number, number, number];
			if (reference.length) control(0x0e, reference);
			// A list with several selected lines has a byte for each line; its size is not optional.
			const several = type === TYPE.list ? style & 0x30 : 0;
			const chosen = several ? rest.data.slice(8, 8 + lines) : undefined;
			if (chosen && chosen.length < lines) refuse('malformed-records');
			out.parts!
				.u16(0x13)
				.u16(0x1fee - input.length)
				.u16(input.length)
				.bytes(input)
				.u16(lines)
				.u16(selected)
				.u16((style & 0x08) | several)
				.u16(0);
			if (chosen) out.parts!.bytes(chosen.map((value) => (value ? 1 : 0)));
			// A combo box has no text of its own.
			if (type === TYPE.dropDown) out.parts!.u16(0).u16(shown || 8).u16(0).u16(0).u16(0);
			break;
		}
		default:
			refuse('object-not-convertible');
	}
	return out;
}

/** Corners in a chart are 16.16 numbers that count 4,000 parts of its width and height. */
function chartAnchor(cells: Uint8Array, { placement }: XlsAnchor): XlsAnchor {
	const view = viewOf(cells);
	const part = (at: number): number => view.getInt32(at, true) / 65536 / 4000;
	const point = (at: number) => ({ row: 0, col: 0, x: part(at), y: part(at + 4) });
	return { from: point(0), to: point(8), placement: placement === 'free' ? 'free' : 'move' };
}

/** `FtPictFmla` of an embedded file, with its storage, or of a link or cells. */
function pictureSource(
	r: Reader,
	size: number,
	reference: (size: number) => Uint8Array,
): { formula: Uint8Array; storage?: number } {
	const own = new Reader(r.data.subarray(r.at, r.at + size));
	const count = own.u16();
	own.take(4);
	if (!count || own.take(1)[0] !== EMBEDDED) {
		const formula = reference(size);
		return formula.length ? { formula } : refuse('object-not-convertible');
	}
	own.take(count - 1);
	if (own.u8() !== CLASS_NAME) refuse('object-not-convertible');
	const length = own.u8();
	own.take(1);
	const progId = String.fromCharCode(...own.take(length));
	r.take(size);
	return { formula: classFormula(progId).subarray(2), storage: r.u16() + r.u16() * 0x10000 };
}

/** What belongs to an object besides its `OBJ` record. */
export interface Biff5ObjectData {
	object: Biff5Object;
	/** `IMDATA` and `COORDLIST` payloads. */
	image?: Uint8Array;
	points?: Uint8Array;
	/** Records of the chart, from `BOF` to `EOF`, and the objects in it. */
	chart?: { records: XlsRec[]; objects: Biff5ObjectData[] };
}

/** A picture file from `IMDATA`: a bitmap or a Windows metafile. */
function pictureFile(data: Uint8Array | undefined): Uint8Array {
	if (!data || data.length < 8) return refuse('object-not-convertible');
	const view = viewOf(data);
	const format = view.getUint16(0, true);
	const body = data.subarray(8, 8 + view.getUint32(4, true));
	if (format === 2 && body.length > 26) {
		// The size in hundredths of a millimetre becomes a placeable header.
		const source = viewOf(body);
		const header = new ByteWriter().u32(0x9ac6cdd7).u16(0).u16(0).u16(0);
		header.u16(source.getUint16(2, true)).u16(source.getUint16(4, true)).u16(2540).u32(0);
		const bytes = header.done();
		let sum = 0;
		for (let at = 0; at < 20; at += 2) sum ^= viewOf(bytes).getUint16(at, true);
		return new ByteWriter().bytes(bytes).u16(sum).bytes(body.subarray(8)).done();
	}
	if (format !== 9 || body.length < 12 || viewOf(body).getUint32(0, true) !== 12) return refuse('object-not-convertible');
	const source = viewOf(body);
	const bits = source.getUint16(10, true);
	const colors = bits <= 8 ? 2 ** bits : 0;
	if (![1, 4, 8, 24].includes(bits) || body.length < 12 + colors * 3) refuse('object-not-convertible');
	const pixels = body.subarray(12 + colors * 3);
	const start = 14 + 40 + colors * 4;
	const out = new ByteWriter().u8(0x42).u8(0x4d).u32(start + pixels.length).u32(0).u32(start);
	out.u32(40).u32(source.getUint16(4, true)).u32(source.getUint16(6, true)).u16(1).u16(bits);
	out.u32(0).u32(pixels.length).u32(0).u32(0).u32(colors).u32(0);
	for (let i = 0; i < colors; i++) out.bytes(body.subarray(12 + i * 3, 15 + i * 3)).u8(0);
	return out.bytes(pixels).done();
}

/** A palette image of 8 by 8 dots; Office shows other kinds of bitmaps as textures. */
function patternFile(rows: string): Uint8Array {
	const header = Uint8Array.of(0, 0, 0, 8, 0, 0, 0, 8, 1, 3, 0, 0, 0);
	const dots = (rows.match(/../g) ?? []).flatMap((row) => [0, 0xff ^ parseInt(row, 16)]);
	return encodePngParts(header, Uint8Array.of(0, 0, 0, 255, 255, 255), Uint8Array.from(dots));
}

/** `pVertices` and `pSegmentInfo` of a freeform; its points use a square of 0x4000 units. */
function freeform(list: Uint8Array, join: boolean): { data: [number, Uint8Array][] } {
	const last = list.length - (list.length % 4) - 4;
	const open = join && last > 0 && list.subarray(0, 4).some((value, i) => value !== list[last + i]);
	const points = open ? new ByteWriter().bytes(list.subarray(0, last + 4)).bytes(list.subarray(0, 4)).done() : list;
	const count = points.length >> 2;
	const view = viewOf(points);
	const array = (size: number, element: number): ByteWriter => new ByteWriter().u16(size).u16(size).u16(element);
	const vertices = array(count, 0xfff0);
	for (let i = 0; i < count * 2; i++) vertices.u16(view.getUint16(i * 2, true));
	const at = (i: number): number => view.getUint32(i * 4, true);
	const closed = at(0) === at(count - 1);
	const segments = array(closed ? 4 : 3, 2).u16(0x4000).u16(count - 1);
	if (closed) segments.u16(0x6001);
	segments.u16(0x8000);
	return { data: [[0x0145, vertices.done()], [0x0146, segments.done()]] };
}

/** Puts converted objects on a sheet or in a chart. Collects the names of what could not be converted. */
export class Biff5Drawing {
	readonly lost = new Set<string>();
	readonly #group: XlsDrawingGroup;
	readonly #drawing: XlsDrawing;

	constructor(
		editor: XlsWorkbookEditor,
		records: XlsRec[],
		private readonly grid: ShapeGrid,
		/** The records of a chart on the sheet; without it the objects are in a chart themselves. */
		private readonly chart?: (chart: NonNullable<Biff5ObjectData['chart']>, object: Biff5Object, group: XlsDrawingGroup) => XlsRec[],
		/** The drawings of a workbook that are open together share their pictures and numbers. */
		group = new XlsDrawingGroup(editor.stream.globals),
	) {
		this.#group = group;
		this.#drawing = new XlsDrawing(records);
	}

	#corners(object: Biff5Object): XlsAnchor {
		return this.chart ? object.anchor : object.inChart;
	}
	#bounds(object: Biff5Object): XlsBounds {
		return this.grid.bounds(this.#corners(object));
	}

	add(items: readonly Biff5ObjectData[]): void {
		const list = [...items];
		while (list.length) {
			const [item, ...members] = this.#take(list) as [Biff5ObjectData, ...Biff5ObjectData[]];
			try {
				if (item.object.type === TYPE.group) this.#addGroup(item, members);
				else {
					const shape = this.#group.reserve(this.#drawing);
					const { node, host } = this.#shape(item, shape, undefined);
					this.#drawing.add(node, shape, []);
					this.#drawing.count(0, shape);
					for (const [at, records] of host) this.#drawing.hosts.set(at, records);
				}
			} catch (error) {
				if (!(error instanceof XlsRefusal)) throw error;
				this.lost.add(item.chart ? 'charts' : item.object.source ? 'embedded objects' : CONTROLS.has(item.object.type) ? 'controls' : 'drawings');
			}
		}
		if (!this.#drawing.root) return;
		this.#drawing.write();
		this.#group.write();
	}

	/** The next object with the members of its group. */
	#take(list: Biff5ObjectData[]): Biff5ObjectData[] {
		const first = list[0]!.object;
		if (first.type !== TYPE.group) return list.splice(0, 1);
		const end = list.findIndex(({ object }, i) => i > 0 && (object.id === first.next || !(object.flags & GRBIT.grouped)));
		return list.splice(0, end < 0 ? list.length : end);
	}

	#addGroup(item: Biff5ObjectData, members: readonly Biff5ObjectData[]): void {
		const hosts = new Map<ArtNode, XlsRec[]>();
		let count = 0;
		let last = 0;
		const build = (group: Biff5ObjectData, inner: Biff5ObjectData[], child: XlsBounds | undefined): ArtNode => {
			const shape = this.#group.reserve(this.#drawing);
			count++;
			last = shape;
			const bounds = this.#bounds(group.object);
			if (group.object.macroLost) this.lost.add('macros assigned to objects');
			const lead = this.#lead(group.object, shape, child && bounds, bounds);
			hosts.set(lead.children!.at(-1)!, [
				objectRecord(group.object, new ByteWriter().u16(6).u16(2).u16(0).bytes(group.object.parts?.done() ?? new Uint8Array())),
			]);
			const children = [lead];
			while (inner.length) {
				const [next, ...more] = this.#take(inner) as [Biff5ObjectData, ...Biff5ObjectData[]];
				if (next.object.type === TYPE.group) {
					children.push(build(next, more, bounds));
					continue;
				}
				const id = this.#group.reserve(this.#drawing);
				count++;
				last = id;
				const made = this.#shape(next, id, this.#bounds(next.object));
				for (const [at, records] of made.host) hosts.set(at, records);
				children.push(made.node);
			}
			return container(OA.SpgrContainer, children);
		};
		if (!this.chart) this.#fitGroups([item, ...members]);
		const node = build(item, [...members], undefined);
		this.#drawing.add(node, last, []);
		this.#drawing.count(count - 1, last);
		for (const [at, records] of hosts) this.#drawing.hosts.set(at, records);
	}

	/** Excel 16 writes groups in charts some points off. They are where their members are. */
	#fitGroups(items: readonly Biff5ObjectData[]): void {
		items.forEach(({ object }, at) => {
			if (object.type !== TYPE.group) return;
			const [, ...inner] = this.#take(items.slice(at));
			const own = inner.filter(({ object: { type } }) => type !== TYPE.group).map((member) => member.object.inChart);
			if (!own.length) return;
			const edge = (pick: (...values: number[]) => number, side: 'from' | 'to', axis: 'x' | 'y'): number => pick(...own.map((anchor) => anchor[side][axis]));
			object.inChart = {
				...object.inChart,
				from: { row: 0, col: 0, x: edge(Math.min, 'from', 'x'), y: edge(Math.min, 'from', 'y') },
				to: { row: 0, col: 0, x: edge(Math.max, 'to', 'x'), y: edge(Math.max, 'to', 'y') },
			};
		});
	}

	/** The first shape of a group, which stands for the group itself. */
	#lead(object: Biff5Object, shape: number, child: XlsBounds | undefined, bounds: XlsBounds): ArtNode {
		const node = container(OA.SpContainer, [
			atom(OA.FSPGR, corners(bounds), 0, 1),
			atom(OA.FSP, new ByteWriter().u32(shape).u32(child ? 0x203 : 0x201).done(), 0, 2),
			atom(OA.FOPT, new ByteWriter().u16(0x03bf).u32(object.flags & GRBIT.hidden ? 0x00020002 : 0x00020000).done(), 1, 3),
			this.#anchor(object, child),
			atom(OA.ClientData, new Uint8Array()),
		]);
		if (object.name) art(() => setLabels(node, { name: object.name }));
		return node;
	}

	#anchor(object: Biff5Object, child: XlsBounds | undefined): ArtNode {
		return child ? atom(CHILD_ANCHOR, corners(child)) : atom(OA.ClientAnchor, this.grid.write(this.#corners(object)));
	}

	#shape(item: Biff5ObjectData, shape: number, child: XlsBounds | undefined): { node: ArtNode; host: Map<ArtNode, XlsRec[]> } {
		const { object } = item;
		const { type, corner = 0, text } = object;
		// Office draws the face and border of a button by itself, and a group box has no background.
		const fill = type === TYPE.groupBox ? Uint8Array.of(0x41, 0x41, 0, 0) : type === TYPE.button ? Uint8Array.of(0x41, 0x41, 1, 0) : object.fill;
		const line = type === TYPE.button ? Uint8Array.of(0x40, NO_LINE, 1, 0) : object.line;
		const control = CONTROLS.has(type);
		if (item.chart && !this.chart) refuse('object-not-convertible');
		const kind = control ? HOST_CONTROL : (SHAPES[type] ?? refuse('object-not-convertible'));
		if (object.macroLost) this.lost.add('macros assigned to objects');
		if (object.linkLost) this.lost.add('links of texts to cells');
		const properties = new Map<number, number | Uint8Array>();
		properties.set(0x007f, type === TYPE.picture ? 0x00800080 : 0x01000100);
		if (text) properties.set(0x0080, shape).set(0x0085, 1).set(0x008b, 2);
		properties.set(0x00bf, 0x00080008);
		if (type === TYPE.picture) properties.set(0x4104, this.#group.addPicture(encodePicture(pictureFile(item.image))));
		if (type === TYPE.polygon) {
			if (!item.points || item.points.length < 8) refuse('object-not-convertible');
			properties.set(0x0142, 0x4000).set(0x0143, 0x4000).set(0x0144, 4);
			for (const [id, data] of freeform(item.points!, object.closed === true).data) properties.set(id | 0x8000, data);
		}
		if (fill && type !== TYPE.chart) {
			properties.set(0x0181, 0x08000000 | fill[1]!).set(0x0183, 0x08000000 | fill[0]!);
			properties.set(0x01bf, fill[2] ? 0x00100010 : 0x00100000);
			const pattern = PATTERNS[fill[2]! - 2];
			if (pattern) properties.set(0x0180, 1).set(0x4186, this.#group.addPicture(encodePicture(patternFile(pattern))));
		} else if (type === TYPE.chart) properties.set(0x0181, 0x0800004e).set(0x01bf, 0x00100010).set(0x01c0, 0x0800004d);
		if (line && type !== TYPE.chart) {
			const automatic = line[3]! & 1;
			const shown = automatic || line[1] !== NO_LINE;
			properties.set(0x01c0, 0x08000000 | (automatic ? 0x40 : line[0]!));
			if (!automatic) {
				properties.set(0x01cb, WIDTHS[line[2]!] ?? 9525);
				if (line[1]! > 0 && line[1]! < 5) properties.set(0x01ce, DASHES[line[1]!]!);
			}
			if (object.arrow !== undefined) {
				const style = object.arrow & 0x0f;
				const head = style === 2 || style === 4 ? 1 : 5;
				if (style >= 3) properties.set(0x01d0, head);
				if (style >= 1) properties.set(0x01d1, head);
				const [width, length] = [(object.arrow >>> 4) & 3, (object.arrow >>> 8) & 3];
				if (style) for (const at of [0x01d2, 0x01d4]) properties.set(at, width).set(at + 1, length);
			}
			properties.set(0x01ff, shown ? 0x00080008 : 0x00080000);
		} else properties.set(0x01ff, 0x00080008);
		if (object.frame & 0x02 && !control) properties.set(0x023f, 0x00020002);
		properties.set(0x03bf, object.flags & GRBIT.hidden ? 0x00020002 : 0x00020000);
		const table = new ByteWriter();
		const tail = new ByteWriter();
		const sorted = [...properties].sort(([a], [b]) => (a & 0x3fff) - (b & 0x3fff));
		for (const [id, value] of sorted) {
			table.u16(id).u32(typeof value === 'number' ? value : value.length);
			if (typeof value !== 'number') tail.bytes(value);
		}
		// A line starts in one of the four corners; an arc fills one of four quarters.
		const flips = type === TYPE.line || type === TYPE.arc ? FLIPS[corner & 3]! : 0;
		const data = atom(OA.ClientData, new Uint8Array());
		const node = container(OA.SpContainer, [
			atom(OA.FSP, new ByteWriter().u32(shape).u32(0x0a00 | flips | (child ? 2 : 0) | (object.source?.flags ? 0x10 : 0)).done(), type === TYPE.oval ? 3 : object.frame & 0x01 && kind === 1 ? 2 : kind, 2),
			atom(OA.FOPT, table.bytes(tail.done()).done(), sorted.length, 3),
			this.#anchor(object, child),
			data,
		]);
		if (object.name) art(() => setLabels(node, { name: object.name }));
		const host = new Map<ArtNode, XlsRec[]>();
		let parts = object.parts ?? new ByteWriter();
		const macro = parts.done();
		if (type === TYPE.picture) parts = pictureParts(item, macro);
		host.set(data, [objectRecord(object, parts), ...(item.chart ? this.chart!(item.chart, object, this.#group) : [])]);
		if (text) {
			const box = atom(OA.ClientTextbox, new Uint8Array());
			node.children!.push(box);
			host.set(box, textRecords(text));
		}
		return { node, host };
	}
}

/** Format, kind, macro and source of a picture. */
function pictureParts({ object: { source }, image }: Biff5ObjectData, macro: Uint8Array): ByteWriter {
	const metafile = source?.flags && image && image[0] === 2;
	const out = new ByteWriter().u16(7).u16(2).u16(metafile ? 2 : 0xffff).u16(8).u16(2).u16(source?.flags ?? 0).bytes(macro);
	if (!source) return out;
	const { formula, storage } = source;
	out.u16(9).u16(formula.length + 2 + (storage === undefined ? 0 : 4)).u16(formula.length).bytes(formula);
	return storage === undefined ? out : out.u32(storage);
}

/** Mirroring for lines and arcs that start top left, top right, bottom right and bottom left. */
const FLIPS = [0, 0x40, 0xc0, 0x80];

function corners({ left, top, width, height }: XlsBounds): Uint8Array {
	const out = new ByteWriter();
	for (const value of [left, top, left + width, top + height]) out.u32(Math.round(value * 100));
	return out.done();
}

function objectRecord({ type, id, flags, fill, line }: Biff5Object, parts: ByteWriter): XlsRec {
	const own =
		(flags & GRBIT.locked ? 0x01 : 0) |
		(flags & GRBIT.print ? 0x10 : 0) |
		(fill && fill[3]! & 1 ? 0x2000 : 0) |
		(line && line[3]! & 1 ? 0x4000 : 0);
	// Freeforms and the kinds that BIFF8 added share one type.
	const kind = type === TYPE.polygon ? 0x1e : type;
	const out = new ByteWriter().u16(0x15).u16(0x12).u16(kind).u16(id).u16(own).bytes(new Uint8Array(12)).bytes(parts.done());
	// A list part is the last one; all others are followed by an end mark.
	if (type !== TYPE.list && type !== TYPE.dropDown) out.u32(0);
	return rec(0x005d, out.done());
}

function textRecords({ value, runs, flags, rotation, button, link }: Text): XlsRec[] {
	const wide = needsWide(value);
	const list = value ? [...(runs[0]?.start === 0 ? [] : [{ start: 0, font: 0 }]), ...runs, { start: value.length, font: 0 }] : [];
	const head = new ByteWriter().u16(flags).u16(rotation).u16(button).u32(0).u16(value.length).u16(list.length * 8).u16(0).u16(link?.length ?? 0).bytes(link ?? new Uint8Array());
	if (!value) return [rec(TXO, head.done())];
	const formatting = new ByteWriter();
	for (const { start, font } of list) formatting.u16(start).u16(font).u32(0);
	if (formatting.length > MAX_RECORD) refuse('object-not-convertible');
	const room = Math.floor((MAX_RECORD - 1) / (wide ? 2 : 1));
	const parts: XlsRec[] = [];
	for (let at = 0; at < value.length; at += room) parts.push(rec(CONTINUE, new ByteWriter().u8(wide ? 1 : 0).chars(value.slice(at, at + room), wide).done()));
	return [rec(TXO, head.done()), ...parts, rec(CONTINUE, formatting.done())];
}
