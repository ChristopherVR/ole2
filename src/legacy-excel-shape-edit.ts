/**
 * Creates, formats, moves, groups and removes the shapes of a worksheet.
 *
 * @module legacy-excel-shape-edit
 */
import { writeAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import { textRecords, textRuns } from './legacy-excel-comment-edit.js';
import {
	art,
	objectId,
	objectType,
	shapeId,
	type ArtNode,
	type DrawingShape,
} from './legacy-excel-drawing.js';
import { compileFormula } from './legacy-excel-formula-compile.js';
import { DrawingEdit, freeName, objectRecord, parseImage, setLabels, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { ptgTokens } from './legacy-excel-ptg-rewrite.js';
import {
	around,
	frameOf,
	groupSpaceData,
	isSideways,
	membersOf,
	onSheet,
	placeShape,
	pointsOf,
	rounded,
	swapped,
	turnShape,
	type ShapeFrame,
} from './legacy-excel-shape-frame.js';
import {
	kindOf,
	TEXT_PROPS,
	textRecordsOf,
	wordArtType,
	type XlsConnection,
	type XlsLineDash,
	type XlsLineEnd,
	type XlsPatternName,
} from './legacy-excel-shape-read.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsColorInput, XlsFontPatch } from './legacy-excel-style-editor.js';
import type { XlsRichTextRun, XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { parseTxoFormat, XLS_TEXT_ALIGNMENTS } from './legacy-excel-workbook-sheet-extras.js';
import { FILL_KIND_PROPS, patternImage, writeGradient } from './ppt/edit/fill-effects.js';
import { atom, childOf, container, walk } from './ppt/edit/record-node.js';
import { writeLine } from './ppt/edit/shape-format.js';
import { adjustmentProps, connectionSites } from './ppt/edit/shape-insert.js';
import { presetType } from './ppt/edit/shape-presets.js';
import { getProp, PROP, setProps, setTextProp } from './ppt/edit/shape-props.js';
import {
	FSP,
	placementOf,
	readAnchor as readRect,
	setShapeFlags,
	shapeFlags,
	storeRotation,
	turnedExtent,
	writeAnchor as writeChildAnchor,
	type Rect,
} from './ppt/edit/shape-tree.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';

/** A new fill. At most one of `color`, `gradient`, `pattern` and `picture` decides its kind; a pattern can have a `color` too. */
export interface XlsShapeFillInput {
	visible?: boolean;
	/** `RRGGBB` as `rgb`, or an entry of the workbook's palette as `index`. */
	color?: XlsColorInput;
	/** Background colour of a pattern. */
	backColor?: XlsColorInput;
	/** 0 (transparent) to 1 (opaque). */
	opacity?: number;
	gradient?: {
		shape?: 'linear' | 'rectangular';
		/** Clockwise degrees; 0 runs from left to right. */
		angle?: number;
		center?: { x: number; y: number };
		stops: readonly { position: number; rgb: string }[];
	};
	pattern?: XlsPatternName;
	/** Image file, stretched over the shape unless `tile` is set. */
	picture?: { data: Uint8Array; tile?: boolean };
}
export interface XlsShapeLineInput {
	visible?: boolean;
	color?: XlsColorInput;
	/** In points. */
	width?: number;
	dash?: XlsLineDash;
	opacity?: number;
	/** Arrowheads; `null` removes one. */
	start?: Partial<XlsLineEnd> | null;
	end?: Partial<XlsLineEnd> | null;
}
export interface XlsShapeFormatInput {
	fill?: XlsShapeFillInput;
	line?: XlsShapeLineInput;
	/** Clockwise, in degrees. */
	rotation?: number;
	flipH?: boolean;
	flipV?: boolean;
	/** Values of the preset's yellow handles; null keeps the preset's own. */
	adjustments?: readonly (number | null)[];
	/** Changes the outline to another preset. */
	type?: string;
	hidden?: boolean;
}
export interface XlsShapeTextInput {
	/** Text with one font: `font`, or the font the shape's text starts with. */
	text?: string;
	font?: XlsFontPatch;
	/** Text with several fonts, instead of `text`. */
	richText?: readonly XlsRichTextRun[];
	horizontal?: 'left' | 'center' | 'right' | 'justify' | 'distributed';
	vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
	direction?: 'horizontal' | 'stacked' | 'up' | 'down';
	autoSize?: boolean;
	/** Cell to show, such as `Data!$A$1`; `null` keeps the text and drops the cell. */
	formula?: string | null;
}
export interface XlsWordArtInput {
	text?: string;
	font?: string;
	/** In points. */
	size?: number;
	bold?: boolean;
	italic?: boolean;
}
/** An end of a line: a point relative to a cell, or a connection site of a shape. */
export type XlsConnectorEnd = { row: number; col: number; offsetX?: number; offsetY?: number } | XlsConnection;
export type XlsConnectorKind = 'line' | 'straight' | 'elbow' | 'curved';

export type XlsShapeInput = XlsObjectInput &
	XlsShapeFormatInput & {
		/** Text in the shape. */
		text?: string | XlsShapeTextInput;
	};

const TEXT_BOX = 202;
const LINE = 20;
const OBJECT_TYPES: Readonly<Record<number, number>> = { 0: 0, 1: 2, 3: 3, [LINE]: 1, [TEXT_BOX]: 6 };
const OFFICE_ART = 0x1e;
const FILL_ON = 0x10;
const CONNECTORS: Readonly<Record<XlsConnectorKind, { type: number; style?: number }>> = {
	line: { type: LINE },
	straight: { type: 32, style: 0 },
	elbow: { type: 34, style: 1 },
	curved: { type: 38, style: 2 },
};
const DIRECTIONS = ['horizontal', 'stacked', 'up', 'down'];

/** Run a shared OfficeArt writer over a caller's values, reporting its refusals as an invalid format. */
export function checkedFormat<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof PptEditRefusal) refuse('invalid-shape-format');
		throw error;
	}
}

/** `OfficeArtCOLORREF` of an RGB value or palette entry. */
export function colorValue(color: XlsColorInput): number {
	if (typeof color !== 'object' || color === null) refuse('invalid-shape-format');
	const { rgb, index } = color;
	if (typeof rgb === 'string' && /^[0-9a-f]{6}$/i.test(rgb)) {
		const value = parseInt(rgb, 16);
		return ((value & 0xff) << 16) | (value & 0xff00) | (value >>> 16);
	}
	if (rgb !== undefined || index === undefined || !Number.isInteger(index) || index < 8 || index > 65)
		refuse('shape-colour-not-supported');
	return 0x08000000 | index;
}

const known = (change: object, keys: readonly string[]): void => {
	if (typeof change !== 'object' || change === null) refuse('invalid-shape-format');
	if (Object.keys(change).some((key) => !keys.includes(key))) refuse('invalid-shape-format');
};
const isFlag = (value: unknown): void => {
	if (value !== undefined && typeof value !== 'boolean') refuse('invalid-shape-format');
};
const flagged = (node: ArtNode, id: number, bit: number, on: boolean): number =>
	(((getProp(node, id) ?? 0) & ~bit) | (bit << 16) | (on ? bit : 0)) >>> 0;

export function setFill(edit: DrawingEdit, node: ArtNode, input: XlsShapeFillInput): void {
	known(input, ['visible', 'color', 'backColor', 'opacity', 'gradient', 'pattern', 'picture']);
	const { visible, color, backColor, opacity, gradient, pattern, picture } = input;
	isFlag(visible);
	if ([gradient, pattern, picture].filter((kind) => kind !== undefined).length > 1) refuse('invalid-shape-format');
	if (color !== undefined && (gradient || picture)) refuse('invalid-shape-format');
	const wasPattern = (getProp(node, PROP.fillType) ?? 0) === 1;
	const patterned = pattern !== undefined || (wasPattern && backColor !== undefined && !gradient && !picture);
	if (backColor !== undefined && !patterned) refuse('invalid-shape-format');
	const solid = color !== undefined && !patterned;
	if (solid || gradient || pattern !== undefined || picture) {
		edit.drop(getProp(node, PROP.fillPicture));
		setProps(node, new Map(FILL_KIND_PROPS.map((id) => [id, undefined])));
	}
	const props = new Map<number, number | undefined>();
	if (gradient !== undefined)
		checkedFormat(() => {
			const { stops, ...rest } = gradient;
			if (!Array.isArray(stops)) refuse('invalid-shape-format');
			writeGradient(node, { ...rest, stops: stops.map((stop) => ({ position: stop.position, color: { rgb: stop.rgb } })) });
		});
	const image = pattern === undefined ? picture?.data : (patternImage(pattern) ?? refuse('invalid-shape-format'));
	if (image) {
		props.set(PROP.fillPicture, edit.group.addPicture(parseImage(image)));
		props.set(PROP.fillType, pattern !== undefined ? 1 : picture!.tile === true ? 2 : 3);
	}
	if (solid) props.set(PROP.fillType, 0);
	if (color !== undefined) props.set(PROP.fillColor, colorValue(color));
	if (backColor !== undefined) props.set(PROP.fillBackColor, colorValue(backColor));
	if (opacity !== undefined) {
		if (typeof opacity !== 'number' || !(opacity >= 0 && opacity <= 1)) refuse('invalid-shape-format');
		props.set(PROP.fillOpacity, Math.round(opacity * 65536));
	}
	const on = visible ?? (color ?? gradient ?? pattern ?? picture ? true : undefined);
	if (on !== undefined) props.set(PROP.fillFlags, flagged(node, PROP.fillFlags, FILL_ON, on));
	setProps(node, props);
}

export function setLine(node: ArtNode, input: XlsShapeLineInput): void {
	known(input, ['visible', 'color', 'width', 'dash', 'opacity', 'start', 'end']);
	const { color, width, ...rest } = input;
	const value = color === undefined ? undefined : colorValue(color);
	checkedFormat(() =>
		writeLine(node, {
			...rest,
			...(width === undefined ? {} : { widthPoints: width }),
			// A placeholder that turns the line on; its value follows.
			...(value === undefined ? {} : { color: { rgb: '000000' } }),
		}),
	);
	if (value !== undefined) setProps(node, new Map([[PROP.lineColor, value]]));
}

/** Preset number of an outline that can be drawn from its frame. */
function outline(type: string): number {
	const value = typeof type === 'string' ? (type === 'textBox' ? TEXT_BOX : (presetType(type) ?? wordArtType(type))) : undefined;
	return value ?? refuse('unknown-shape-type');
}

export function formatNode(edit: DrawingEdit, shape: DrawingShape, input: XlsShapeFormatInput): void {
	const { node } = shape;
	const { fill, line, rotation, flipH, flipV, adjustments, type, hidden } = input;
	isFlag(hidden);
	const kind = kindOf(node);
	if (kind === 'group' && (fill || line || adjustments || type !== undefined)) refuse('shape-is-a-group');
	dropMirrors(shape);
	if (type !== undefined) {
		const next = outline(type);
		const from = kindOf(node);
		const changes = from === 'wordArt' ? next >= 136 && next <= 175 : next < 136 || (next > 175 && next !== TEXT_BOX);
		if (!['shape', 'textBox', 'wordArt'].includes(from) || !changes) refuse('shape-type-change-not-supported');
		childOf(node, OA.FSP)!.instance = next;
		setProps(node, new Map(adjustmentProps(Array.from({ length: 10 }, () => undefined))));
		const common = shape.obj!.data.slice();
		viewOf(common).setUint16(4, OBJECT_TYPES[next] ?? OFFICE_ART, true);
		shape.obj!.data = common;
	}
	if (adjustments !== undefined) {
		if (!Array.isArray(adjustments)) refuse('invalid-shape-format');
		checkedFormat(() => setProps(node, new Map(adjustmentProps(adjustments.map((value) => value ?? undefined)))));
	}
	if (hidden !== undefined) setProps(node, new Map([[PROP.shapeFlags, flagged(node, PROP.shapeFlags, 2, hidden)]]));
	if (fill !== undefined) setFill(edit, node, fill);
	if (line !== undefined) setLine(node, line);
	turnShape(shape, { rotation, flipH, flipV }, edit.grid);
}

/**
 * Excel 2007 and later keep a copy of a shape in the format of `.xlsx` beside
 * the records and prefer it. A changed shape loses that copy, or the change
 * would not show.
 */
function dropMirrors({ node, groups }: DrawingShape): void {
	art(() => {
		for (const owner of [node, ...groups.map((group) => group.node)])
			if (getProp(owner, PROP.metroBlob) !== undefined) setProps(owner, new Map([[PROP.metroBlob, undefined]]));
	});
}

export function formatShape(editor: XlsWorkbookEditor, tab: number, id: number, input: XlsShapeFormatInput): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id);
	formatNode(edit, shape, input);
	reroute(edit, shape);
	edit.finish();
}

/** Tokens for a cell, range or name in an object record. Cells of the sheet itself are stored without their sheet. */
export function objectTokens(editor: XlsWorkbookEditor, tab: number, text: string, area: boolean): Uint8Array {
	if (typeof text !== 'string') refuse('invalid-object-reference');
	const { references } = editor;
	const own = references.sheetNames()[tab]!;
	const plain = text.trim().replace(/^=/, '');
	const local = /^\$?[a-z]{1,2}\$?\d+(:\$?[a-z]{1,2}\$?\d+)?$/i.test(plain);
	const full = local ? `'${own.replace(/'/g, "''")}'!${plain}` : plain;
	const { rgce, extra } = compileFormula(full, references, { kind: 'name' });
	const tokens = ptgTokens(rgce);
	const [token] = tokens;
	if (tokens.length !== 1 || extra.length || !token) refuse('invalid-object-reference');
	const view = viewOf(rgce);
	if (token.base === 0x23) return new ByteWriter().u8(0x23).u32(view.getUint32(1, true)).done();
	const range = token.base === 0x3b;
	if ((token.base !== 0x3a && !range) || (range && !area)) refuse('invalid-object-reference');
	const ixti = view.getUint16(1, true);
	const xti = references.xtis()[ixti];
	if (!references.selfXtis().has(ixti) || !xti || xti.first !== xti.last) refuse('invalid-object-reference');
	const inside = xti.first === tab;
	const out = new ByteWriter();
	if (inside) out.u8(range ? 0x25 : 0x24);
	else out.u8(range ? 0x3b : 0x3a).u16(ixti);
	out.u16(view.getUint16(3, true));
	if (range) out.u16(view.getUint16(5, true));
	// Always absolute: an object has no cell to be relative to.
	for (const at of range ? [7, 9] : [5]) out.u16(view.getUint16(at, true) & 0xff);
	return out.done();
}
/** `ObjFmla` around tokens; no tokens make an empty one. */
export function objectFormula(rgce: Uint8Array | undefined): Uint8Array {
	if (!rgce) return new ByteWriter().u16(0).done();
	const size = 6 + rgce.length;
	const out = new ByteWriter().u16(size + (size & 1)).u16(rgce.length).u32(0).bytes(rgce);
	if (size & 1) out.u8(0);
	return out.done();
}

const TEXT_KEYS = ['text', 'font', 'richText', 'horizontal', 'vertical', 'direction', 'autoSize', 'formula'];

/** Set text, fonts and alignment of the text box a shape has or gets. */
export function setNodeText(edit: DrawingEdit, node: ArtNode, input: XlsShapeTextInput, base = 0): void {
	known(input, TEXT_KEYS);
	const { drawing, editor, tab } = edit;
	const { text, font, richText, horizontal, vertical, direction, autoSize, formula } = input;
	if (text !== undefined && richText !== undefined) refuse('invalid-shape-text');
	isFlag(autoSize);
	if (richText !== undefined && !Array.isArray(richText)) refuse('invalid-shape-text');
	const old = textRecordsOf(node, drawing);
	const head = new Uint8Array(old[0]?.data ?? new ByteWriter().u16(0x0212).bytes(new Uint8Array(16)).done());
	const view = viewOf(head);
	const put = (names: readonly (string | undefined)[], name: string | undefined, shift: number): void => {
		if (name === undefined) return;
		const at = names.indexOf(name);
		if (at < 0) refuse('invalid-shape-text');
		view.setUint16(0, (view.getUint16(0, true) & ~(7 << shift)) | ((at + 1) << shift), true);
	};
	put(XLS_TEXT_ALIGNMENTS.horizontal, horizontal, 1);
	put(XLS_TEXT_ALIGNMENTS.vertical, vertical, 4);
	if (direction !== undefined) {
		if (!DIRECTIONS.includes(direction)) refuse('invalid-shape-text');
		view.setUint16(2, DIRECTIONS.indexOf(direction), true);
	}
	const linked =
		formula === undefined
			? head.subarray(16)
			: objectFormula(formula === null ? undefined : objectTokens(editor, tab, formula, false));
	const data = new ByteWriter().bytes(head.subarray(0, 16)).bytes(linked).done();
	const record = old[0] && {
		opcode: old[0].op,
		offset: 0,
		data: old[0].data,
		continues: old.slice(1).map((item) => item.data),
	};
	let next: XlsRec[] = [rec(0x01b6, data), ...old.slice(1)];
	if (text !== undefined || richText !== undefined || font !== undefined || !record) {
		const parts = richText ?? [{ text: text ?? '' }];
		let length = 0;
		for (const part of parts) {
			if (typeof part?.text !== 'string' || part.text.includes('\u0000')) refuse('invalid-shape-text');
			length += part.text.length;
		}
		if (length > 32767) refuse('invalid-shape-text');
		const first = record && parseTxoFormat(record).richText?.[0]?.font;
		// Back from the position in `fonts` to the stored index, which skips 4.
		let start = first === undefined ? base : first >= 4 ? first + 1 : first;
		if (font) start = editor.styles.font(start, font).index;
		const lines = parts.map((part) => ({ ...part, text: part.text.replace(/\r\n?/g, '\n') }));
		if (font && text === undefined && richText === undefined && record) {
			// A font alone changes all of the text.
			next = textRecords(data, currentText(old), [{ start: 0, font: start }]);
		} else {
			const { text: joined, runs } = textRuns(editor, start, lines);
			next = textRecords(data, joined, runs);
		}
	}
	let box = childOf(node, OA.ClientTextbox);
	if (!box) {
		box = atom(OA.ClientTextbox, new Uint8Array());
		node.children!.push(box);
	}
	drawing.hosts.set(box, next);
	const props = new Map<number, number | undefined>();
	if (getProp(node, PROP.textId) === undefined) props.set(PROP.textId, shapeId(node));
	if (autoSize !== undefined) props.set(PROP.textFlags, flagged(node, PROP.textFlags, 2, autoSize));
	setProps(node, props);
}
function currentText(records: readonly XlsRec[]): string {
	const [head, ...rest] = records;
	let left = viewOf(head!.data).getUint16(10, true);
	let out = '';
	for (const { data } of rest) {
		if (left <= 0) break;
		const wide = (data[0]! & 1) !== 0;
		const view = viewOf(data);
		const count = Math.min(left, wide ? (data.length - 1) >> 1 : data.length - 1);
		for (let i = 0; i < count; i++) out += String.fromCharCode(wide ? view.getUint16(1 + i * 2, true) : data[1 + i]!);
		left -= count;
	}
	return out;
}

export function setShapeText(editor: XlsWorkbookEditor, tab: number, id: number, input: XlsShapeTextInput): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id);
	if (!['shape', 'freeform', 'textBox'].includes(kindOf(shape.node))) refuse('shape-has-no-text');
	dropMirrors(shape);
	art(() => setNodeText(edit, shape.node, input));
	edit.finish();
}

function writeWordArt(node: ArtNode, { text, font, size, bold, italic }: XlsWordArtInput): void {
	for (const [id, value, limit] of [
		[TEXT_PROPS.text, text, 32767],
		[TEXT_PROPS.font, font, 31],
	] as const) {
		if (value === undefined) continue;
		if (typeof value !== 'string' || !value || value.length > limit || value.includes('\u0000')) refuse('invalid-shape-text');
		setTextProp(node, id, value.replace(/\r\n?|\n/g, '\r\n'));
	}
	if (size !== undefined) {
		if (typeof size !== 'number' || !(size >= 1 && size <= 4000)) refuse('invalid-shape-text');
		setProps(node, new Map([[TEXT_PROPS.size, Math.round(size * 65536)]]));
	}
	isFlag(bold);
	isFlag(italic);
	let flags = getProp(node, TEXT_PROPS.flags) ?? 0;
	// The text is shown, stretched over the shape.
	flags |= 0x44004400;
	if (bold !== undefined) flags = (flags & ~0x20) | 0x200000 | (bold ? 0x20 : 0);
	if (italic !== undefined) flags = (flags & ~0x10) | 0x100000 | (italic ? 0x10 : 0);
	setProps(node, new Map([[TEXT_PROPS.flags, flags >>> 0]]));
}
export function setWordArt(editor: XlsWorkbookEditor, tab: number, id: number, input: XlsWordArtInput): void {
	known(input, ['text', 'font', 'size', 'bold', 'italic']);
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id);
	if (kindOf(shape.node) !== 'wordArt') refuse('shape-is-not-word-art');
	dropMirrors(shape);
	art(() => writeWordArt(shape.node, input));
	edit.finish();
}

/** Append a shape with its `OBJ` at the top level; returns it. */
export function addShape(
	edit: DrawingEdit,
	spec: {
		type: number;
		flags?: number;
		bounds?: XlsBounds;
		input: XlsObjectInput;
		natural?: { width: number; height: number };
		label: string;
		props: ReadonlyArray<readonly [number, number | undefined]>;
		obj: (id: number) => XlsRec;
	},
): DrawingShape {
	const { drawing, group, grid } = edit;
	const { name, description, ...place } = spec.input;
	const anchor = spec.bounds
		? grid.locate(spec.bounds, place.placement ?? 'move')
		: grid.place(place, undefined, spec.natural ?? { width: 96, height: 72 });
	const own = group.reserve(drawing);
	const id = drawing.newObjectId();
	const node = container(OA.SpContainer, [
		atom(OA.FSP, new ByteWriter().u32(own).u32((spec.flags ?? 0) | FSP.hasAnchor | FSP.hasType).done(), spec.type, 2),
		atom(OA.ClientAnchor, writeAnchor(anchor)),
		atom(OA.ClientData, new Uint8Array()),
	]);
	art(() => {
		setProps(node, new Map(spec.props));
		setLabels(node, { name: name ?? freeName(drawing, spec.label, id), description });
	});
	drawing.add(node, own, [spec.obj(id)]);
	return drawing.find(id)!;
}

const splitInput = ({ fill, line, rotation, flipH, flipV, adjustments, hidden, text, ...rest }: XlsShapeInput) => {
	const { type: _type, ...place } = rest;
	return { format: { fill, line, rotation, flipH, flipV, adjustments, hidden }, text, place };
};
const textInput = (text: string | XlsShapeTextInput): XlsShapeTextInput => (typeof text === 'string' ? { text } : text);

/** Shapes start white with a thin black outline, in the colours of the window. */
const PLAIN: ReadonlyArray<readonly [number, number]> = [
	[PROP.fillColor, 0x08000041],
	[PROP.fillFlags, 0x00100010],
	[PROP.lineColor, 0x08000040],
	[PROP.lineWidth, 9525],
	[PROP.lineFlags, 0x00080008],
];

export function insertShape(editor: XlsWorkbookEditor, tab: number, type: string, input: XlsShapeInput): number {
	const edit = new DrawingEdit(editor, tab);
	const preset = outline(type);
	if (wordArtType(type) !== undefined) refuse('unknown-shape-type');
	const { format, text, place } = splitInput(input);
	const isBox = preset === TEXT_BOX;
	const shape = addShape(edit, {
		type: preset,
		input: place,
		label: isBox ? 'TextBox' : 'Shape',
		props: PLAIN,
		obj: (id) => objectRecord(OBJECT_TYPES[preset] ?? OFFICE_ART, id, new ByteWriter()),
	});
	formatNode(edit, shape, format);
	if (text !== undefined || isBox) {
		const usual: XlsShapeTextInput = isBox ? {} : { horizontal: 'center', vertical: 'center' };
		art(() => setNodeText(edit, shape.node, { ...usual, ...textInput(text ?? '') }));
	}
	edit.finish();
	return objectId(shape.obj!);
}

export function insertWordArt(
	editor: XlsWorkbookEditor,
	tab: number,
	text: string,
	input: XlsShapeInput & Omit<XlsWordArtInput, 'text'>,
): number {
	const edit = new DrawingEdit(editor, tab);
	const { font = 'Arial Black', size = 36, bold, italic, ...rest } = input;
	if (rest.text !== undefined) refuse('invalid-shape-text');
	const type = rest.type ?? 'textPlain';
	const preset = wordArtType(type) ?? refuse('unknown-shape-type');
	const { format, place } = splitInput(rest);
	if (typeof text !== 'string') refuse('invalid-shape-text');
	const lines = text.split(/\r\n?|\n/);
	const longest = Math.max(1, ...lines.map((item) => item.length));
	const shape = addShape(edit, {
		type: preset,
		input: place,
		natural: { width: longest * size * 0.7, height: lines.length * size * 1.4 },
		label: 'WordArt',
		props: [...PLAIN, [PROP.fillColor, 0x08000040]],
		obj: (id) => objectRecord(OFFICE_ART, id, new ByteWriter()),
	});
	formatNode(edit, shape, format);
	art(() => writeWordArt(shape.node, { text, font, size, bold, italic }));
	edit.finish();
	return objectId(shape.obj!);
}

interface Point {
	x: number;
	y: number;
}
/** Position of a connection site on the sheet, in points. */
function siteOf(edit: DrawingEdit, { shapeId: id, site }: XlsConnection): Point {
	const shape = edit.drawing.find(id) ?? refuse('object-not-found');
	const type = childOf(shape.node, OA.FSP)!.instance;
	const known = shapeFlags(shape.node) & FSP.group ? undefined : connectionSites(type === 201 ? 1 : type);
	if (!known) refuse('connection-sites-unknown');
	const at = Number.isInteger(site) ? known[site] : undefined;
	if (!at) refuse('connection-site-not-found');
	const { left, top, width, height, rotation, flipH, flipV } = frameOf(shape, edit.grid) ?? refuse('object-in-group');
	const dx = (at[0] - 0.5) * width * (flipH ? -1 : 1);
	const dy = (at[1] - 0.5) * height * (flipV ? -1 : 1);
	const angle = (rotation * Math.PI) / 180;
	return {
		x: left + width / 2 + dx * Math.cos(angle) - dy * Math.sin(angle),
		y: top + height / 2 + dx * Math.sin(angle) + dy * Math.cos(angle),
	};
}
function pointOf(edit: DrawingEdit, end: XlsConnectorEnd): Point {
	if (typeof end !== 'object' || end === null) refuse('invalid-placement');
	if ('shapeId' in end) return siteOf(edit, end);
	const { row, col, offsetX, offsetY } = end;
	const anchor = edit.grid.place({ row, col, offsetX, offsetY, width: 1, height: 1 }, undefined, { width: 1, height: 1 });
	const { left, top } = edit.grid.bounds(anchor);
	return { x: left, y: top };
}
const between = (a: Point, b: Point): XlsBounds => ({
	left: Math.min(a.x, b.x),
	top: Math.min(a.y, b.y),
	width: Math.abs(b.x - a.x),
	height: Math.abs(b.y - a.y),
});
const flipsOf = (a: Point, b: Point): number => (b.x < a.x ? FSP.flipH : 0) | (b.y < a.y ? FSP.flipV : 0);
const spidOf = (edit: DrawingEdit, end: XlsConnectorEnd): { shape: number; site: number } | undefined =>
	'shapeId' in end ? { shape: shapeId(edit.drawing.find(end.shapeId)!.node), site: end.site } : undefined;

export function insertConnector(
	editor: XlsWorkbookEditor,
	tab: number,
	kind: XlsConnectorKind,
	from: XlsConnectorEnd,
	to: XlsConnectorEnd,
	input: { name?: string; description?: string; line?: XlsShapeLineInput; adjustments?: readonly (number | null)[] },
): number {
	const edit = new DrawingEdit(editor, tab);
	const { type, style } = Object.hasOwn(CONNECTORS, kind) ? CONNECTORS[kind] : refuse('unknown-shape-type');
	const [a, b] = [pointOf(edit, from), pointOf(edit, to)];
	if (kind === 'line' && ('shapeId' in from || 'shapeId' in to)) refuse('line-cannot-be-attached');
	const { name, description, line, adjustments } = input;
	const shape = addShape(edit, {
		type,
		flags: (kind === 'line' ? 0 : FSP.connector) | flipsOf(a, b),
		bounds: between(a, b),
		input: { name, description },
		label: kind === 'line' ? 'Line' : 'Connector',
		props: [
			[PROP.fillFlags, 0x00100000],
			[PROP.lineColor, 0x08000040],
			[PROP.lineWidth, 9525],
			// Arrowheads are allowed.
			[PROP.lineFlags, 0x00180018],
			...(style === undefined ? [] : ([[PROP.connectorStyle, style]] as const)),
		],
		obj: (id) => objectRecord(OBJECT_TYPES[type] ?? OFFICE_ART, id, new ByteWriter()),
	});
	formatNode(edit, shape, { line, adjustments });
	if (kind !== 'line') edit.drawing.connect(shapeId(shape.node), [spidOf(edit, from), spidOf(edit, to)]);
	edit.finish();
	return objectId(shape.obj!);
}

/** Current positions of the two ends of a line that is not turned. */
function endsOf({ left, top, width, height, flipH, flipV }: ShapeFrame): [Point, Point] {
	const start = { x: flipH ? left + width : left, y: flipV ? top + height : top };
	return [start, { x: flipH ? left : left + width, y: flipV ? top : top + height }];
}

/** Move an end of a line or connector, or attach it to another shape. */
export function connectShape(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	ends: { from?: XlsConnectorEnd; to?: XlsConnectorEnd },
): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id);
	const kind = kindOf(shape.node);
	if (kind !== 'connector' && kind !== 'line') refuse('shape-is-not-a-connector');
	const list = [ends.from, ends.to];
	if (kind === 'line' && list.some((end) => end && 'shapeId' in end)) refuse('line-cannot-be-attached');
	const frame = frameOf(shape, edit.grid);
	if (!frame || frame.rotation || shape.grouped) refuse('connector-is-turned');
	dropMirrors(shape);
	const own = shapeId(shape.node);
	const current = endsOf(frame);
	const [a, b] = list.map((end, i) => (end ? pointOf(edit, end) : current[i]!)) as [Point, Point];
	stretch(edit, shape, a, b);
	if (kind === 'connector') {
		const old = edit.drawing.connections().find((item) => item.connector === own)?.ends;
		edit.drawing.connect(
			own,
			list.map((end, i) => (end ? spidOf(edit, end) : old?.[i]?.shape ? old[i] : undefined)),
		);
	}
	edit.finish();
}
function stretch(edit: DrawingEdit, { node }: DrawingShape, a: Point, b: Point): void {
	setShapeFlags(node, (shapeFlags(node) & ~(FSP.flipH | FSP.flipV)) | flipsOf(a, b));
	const anchor = childOf(node, OA.ClientAnchor) ?? refuse('drawing-layout-not-supported');
	const placement = (['moveAndSize', 'free', 'move', 'free'] as const)[viewOf(anchor.data!).getUint16(0, true) & 3]!;
	anchor.data = writeAnchor(edit.grid.locate(between(a, b), placement));
}
/** Connectors keep hold of shapes that moved, unless they are turned or in a group. */
function reroute(edit: DrawingEdit, moved: DrawingShape): void {
	const ids = new Set([...walk(moved.owner)].flatMap(({ node }) => (node.type === OA.SpContainer ? [shapeId(node)] : [])));
	const shapes = edit.drawing.shapes();
	const bySpid = new Map(shapes.map((shape) => [shapeId(shape.node), shape]));
	for (const { connector, ends } of edit.drawing.connections()) {
		if (!ends.some((end) => ids.has(end.shape))) continue;
		const shape = bySpid.get(connector);
		const frame = shape && !shape.grouped ? frameOf(shape, edit.grid) : undefined;
		if (!shape || !frame || frame.rotation) continue;
		const current = endsOf(frame);
		const next = ends.map((end, i) => {
			const target = bySpid.get(end.shape);
			if (!ids.has(end.shape) || !target?.obj) return current[i]!;
			const sites = connectionSites(childOf(target.node, OA.FSP)!.instance);
			return sites?.[end.site] ? siteOf(edit, { shapeId: objectId(target.obj), site: end.site }) : current[i]!;
		});
		stretch(edit, shape, next[0]!, next[1]!);
	}
}

/** Move, resize or relabel a shape, a member of a group too. */
export function moveObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	input: XlsObjectInput,
	check: (shape: DrawingShape) => boolean,
): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id, check);
	const { name, description, ...place } = input;
	art(() => setLabels(shape.node, { name, description }));
	placeShape(shape, place, edit.grid);
	reroute(edit, shape);
	edit.finish();
}

export function removeObject(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	check: (shape: DrawingShape) => boolean,
): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id, check);
	const inside = edit.drawing.shapes().filter((item) => item.groups.some((group) => group.owner === shape.owner));
	if (inside.some((item) => objectType(item.obj) === 0x08 && !isPlainPicture(item))) refuse('group-has-embedded-object');
	edit.remove(shape);
	edit.finish();
}
const isPlainPicture = ({ obj }: DrawingShape): boolean => {
	const { data } = obj!;
	const view = viewOf(data);
	for (let at = 0; at + 4 <= data.length && view.getUint16(at, true); at += 4 + view.getUint16(at + 2, true))
		if (view.getUint16(at, true) === 0x09) return false;
	return true;
};

/** Put a shape in front of or behind the others of its sheet or group. */
export function orderShape(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	to: 'front' | 'back' | 'forward' | 'backward',
	check: (shape: DrawingShape) => boolean,
): void {
	const edit = new DrawingEdit(editor, tab);
	const { owner, parent } = edit.find(id, check);
	const list = parent.children!;
	const at = list.indexOf(owner);
	const last = list.length - 1;
	const next = { front: last, back: 1, forward: Math.min(last, at + 1), backward: Math.max(1, at - 1) }[to];
	if (next === undefined) refuse('invalid-placement');
	list.splice(at, 1);
	list.splice(next, 0, owner);
	edit.finish();
}

const NOT_GROUPED = [0x19];

/** Give a shape an anchor of the other kind, for a move in or out of a group. */
function reanchor(node: ArtNode, data: { child: Rect } | { cells: Uint8Array }): void {
	const list = node.children!.filter(({ type }) => type !== OA.ClientAnchor && type !== OA.ChildAnchor);
	const isChild = 'child' in data;
	const flags = shapeFlags(node);
	const at = list.findIndex(({ type }) => type === OA.ClientData || type === OA.ClientTextbox);
	node.children = list;
	if (isChild) {
		setShapeFlags(node, flags | FSP.child);
		writeChildAnchor(node, data.child, true);
	} else {
		setShapeFlags(node, (flags & ~FSP.child) | FSP.hasAnchor);
		list.splice(at < 0 ? list.length : at, 0, atom(OA.ClientAnchor, data.cells));
	}
}

export function groupShapes(editor: XlsWorkbookEditor, tab: number, ids: readonly number[], name: string | undefined): number {
	const edit = new DrawingEdit(editor, tab);
	const { drawing, grid } = edit;
	if (!Array.isArray(ids) || ids.length < 2 || new Set(ids).size !== ids.length) refuse('group-needs-shapes');
	const shapes = ids.map((id) => drawing.find(id) ?? refuse('object-not-found'));
	const { parent, groups } = shapes[0]!;
	if (shapes.some((shape) => shape.parent !== parent)) refuse('shapes-in-different-groups');
	if (shapes.some((shape) => NOT_GROUPED.includes(objectType(shape.obj)!))) refuse('object-cannot-be-grouped');
	const located = shapes.map((shape) => {
		const node = onSheet(shape.node, grid);
		const rect = art(() => readRect(node)) ?? refuse('drawing-layout-not-supported');
		const place = art(() => placementOf({ shape: node, unit: shape.owner, parent, groups: [] }));
		return { rect, extent: turnedExtent(place ?? refuse('drawing-layout-not-supported')) };
	});
	const bounds = around(located.map((item) => item.extent));
	const spid = edit.group.reserve(drawing);
	const id = drawing.newObjectId();
	const leader = container(OA.SpContainer, [
		atom(OA.FSPGR, groupSpaceData(bounds), 0, 1),
		atom(OA.FSP, new ByteWriter().u32(spid).u32(FSP.group | FSP.hasAnchor).done(), 0, 2),
		atom(OA.ClientData, new Uint8Array()),
	]);
	art(() => {
		setProps(leader, new Map([[PROP.protection, 0x00040004]]));
		setLabels(leader, { name: name ?? freeName(drawing, 'Group', id) });
	});
	if (groups.length) reanchor(leader, { child: bounds });
	else reanchor(leader, { cells: writeAnchor(grid.locate(pointsOf(bounds), 'move')) });
	const list = parent.children!;
	const units = shapes.map((shape) => shape.owner).sort((a, b) => list.indexOf(a) - list.indexOf(b));
	const top = list.indexOf(units.at(-1)!) - (units.length - 1);
	shapes.forEach((shape, i) => {
		dropMirrors(shape);
		art(() => reanchor(shape.node, { child: located[i]!.rect }));
	});
	parent.children = list.filter((node) => !units.includes(node));
	parent.children.splice(top, 0, container(OA.SpgrContainer, [leader, ...units]));
	drawing.hosts.set(childOf(leader, OA.ClientData)!, [
		objectRecord(0, id, new ByteWriter().u16(6).u16(2).u16(0)),
	]);
	drawing.count(1, spid);
	edit.finish();
	return id;
}

/** Replace a group by its members, which keep their place on the sheet; returns their ids. */
export function ungroupShape(editor: XlsWorkbookEditor, tab: number, id: number): number[] {
	const edit = new DrawingEdit(editor, tab);
	const { drawing, grid } = edit;
	const group = edit.find(id);
	if (kindOf(group.node) !== 'group') refuse('shape-is-not-a-group');
	dropMirrors(group);
	const { owner, parent } = group;
	const members = membersOf(owner);
	const ids = drawing.shapes().flatMap((item) => (item.groups[0]?.owner === owner && item.obj ? [objectId(item.obj)] : []));
	const leader = onSheet(group.node, grid);
	const nested = group.groups.length > 0;
	for (const { shape, unit } of members) {
		const place =
			art(() => placementOf({ shape, unit, parent: owner, groups: [leader] })) ?? refuse('drawing-layout-not-supported');
		let flags = shapeFlags(shape) & ~(FSP.flipH | FSP.flipV);
		if (place.flipH) flags |= FSP.flipH;
		if (place.flipV) flags |= FSP.flipV;
		setShapeFlags(shape, flags);
		art(() => storeRotation(shape, place.rotation));
		const rect = rounded(isSideways(shape) ? swapped(place.frame) : place.frame);
		reanchor(shape, nested ? { child: rect } : { cells: writeAnchor(grid.locate(pointsOf(rect), 'move')) });
	}
	parent.children!.splice(parent.children!.indexOf(owner), 1, ...owner.children!.slice(1));
	drawing.release(new Set([shapeId(group.node)]));
	drawing.count(-1);
	edit.group.forget(1);
	edit.finish();
	return ids;
}
