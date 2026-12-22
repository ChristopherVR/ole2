/**
 * Reads the shapes of a worksheet's drawing: autoshapes, lines, connectors, text
 * boxes, WordArt and groups, with their geometry, format and text.
 *
 * @module legacy-excel-shape-read
 */
import { readAnchor, type XlsAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import type { ChartContext } from './legacy-excel-chart-format-read.js';
import {
	objectId,
	objectType,
	shapeId,
	type ArtNode,
	type DrawingShape,
	type XlsDrawing,
	type XlsDrawingGroup,
} from './legacy-excel-drawing.js';
import { isShapeHidden, readStoredPicture, shapeDescription, shapeName } from './legacy-excel-object-read.js';
import { objectFormulas, type ObjectFormulaRole } from './legacy-excel-object-record.js';
import { isOutline, readShapePath, type XlsShapePath } from './legacy-excel-shape-path.js';
import { viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { decodeFormulaBounded } from './legacy-excel-workbook-ptg.js';
import { parseTxoFormat, parseTxoText, shapeColor } from './legacy-excel-workbook-sheet-extras.js';
import type { XlsColor, XlsTextRun } from './legacy-excel-workbook-types.js';
import { patternOf, type PptGradientShape, type PptPatternName } from './ppt/edit/fill-effects.js';
import { childOf } from './ppt/edit/record-node.js';
import {
	readFill,
	readLine,
	type PptLineDash,
	type PptLineEnd,
} from './ppt/edit/shape-format.js';
import { readAdjustments } from './ppt/edit/shape-insert.js';
import { presetName } from './ppt/edit/shape-presets.js';
import { getComplexProp, getProp, getProps, getTextProp, PROP, setComplexProp, setProps } from './ppt/edit/shape-props.js';
import { FSP, rotationOf, shapeFlags } from './ppt/edit/shape-tree.js';
import { OA } from './ppt/record-types.js';

export type XlsShapeKind = 'shape' | 'freeform' | 'line' | 'connector' | 'textBox' | 'wordArt' | 'group';
export type XlsPatternName = PptPatternName;
export type XlsLineDash = PptLineDash;
export type XlsLineEnd = PptLineEnd;

export interface XlsGradientStop {
	/** 0 (start) to 1 (end). */
	position: number;
	/** `RRGGBB` */
	rgb: string;
}
export interface XlsShapeGradient {
	shape: PptGradientShape;
	/** Direction of a linear gradient in clockwise degrees; 0 runs from left to right. */
	angle?: number;
	/** Where a rectangular gradient starts, as fractions of the shape. */
	center?: { x: number; y: number };
	stops: XlsGradientStop[];
}
export interface XlsShapeFill {
	visible: boolean;
	type: 'solid' | 'pattern' | 'texture' | 'picture' | 'gradient' | 'background';
	/** Missing when the file uses a colour rule this model does not resolve. */
	color?: XlsColor;
	/** 0 (transparent) to 1 (opaque). */
	opacity: number;
	/** Background colour of a pattern. */
	backColor?: XlsColor;
	gradient?: XlsShapeGradient;
	/** Missing for a pattern that is not one of the presets. */
	pattern?: XlsPatternName;
}
export interface XlsShapeLine {
	visible: boolean;
	color?: XlsColor;
	/** In points. */
	width: number;
	dash: XlsLineDash;
	opacity: number;
	start?: XlsLineEnd;
	end?: XlsLineEnd;
}

/** Text in a shape. */
export interface XlsShapeText {
	text: string;
	/** Fonts of the text; `font` is an index into `workbook.fonts`. */
	richText?: XlsTextRun[];
	horizontal?: 'left' | 'center' | 'right' | 'justify' | 'distributed';
	vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
	/** `stacked` puts the letters below each other, `up` and `down` turn the lines. */
	direction: 'horizontal' | 'stacked' | 'up' | 'down';
	/** The shape takes the size of its text when the text is edited in Excel. */
	autoSize: boolean;
	/** Cell the text comes from, such as `Data!$A$1`. */
	formula?: string;
}
/** Text drawn as a picture. */
export interface XlsWordArtText {
	text: string;
	font?: string;
	/** In points. */
	size: number;
	bold: boolean;
	italic: boolean;
}
/** A connection site of another shape on the sheet. */
export interface XlsConnection {
	shapeId: number;
	site: number;
}

/** A shape on a worksheet. */
export interface XlsShape {
	/** Object id, unique on its sheet. */
	id: number;
	kind: XlsShapeKind;
	/** Preset the outline comes from, such as `rectangle`, `star5` or `textWave1`. */
	type?: string;
	name?: string;
	/** Alternative text. */
	description?: string;
	hidden: boolean;
	/** Missing for a member of a group and in a chart. */
	anchor?: XlsAnchor;
	/** Place of a shape in a chart, in fractions of the chart area; missing for a member of a group. */
	position?: XlsBounds;
	/** Id of the group the shape is in. */
	groupId?: number;
	/** Object ids of the members of a group, including its pictures and charts. */
	members?: number[];
	/** Clockwise, in degrees. */
	rotation: number;
	flipH: boolean;
	flipV: boolean;
	/** Values of the preset's yellow handles; most use a square of 21600 units. */
	adjustments?: (number | null)[];
	/** Outline of a freeform; arcs are given as curves. */
	path?: XlsShapePath;
	fill?: XlsShapeFill;
	line?: XlsShapeLine;
	text?: XlsShapeText;
	wordArt?: XlsWordArtText;
	/** What the ends of a connector are attached to. */
	from?: XlsConnection;
	to?: XlsConnection;
	/** Macro that runs when the shape is clicked. */
	macro?: string;
}

const WORD_ART = [
	'textPlain textStop textTriangle textTriangleInverted textChevron textChevronInverted textRingInside textRingOutside',
	'textArchUpCurve textArchDownCurve textCircleCurve textButtonCurve textArchUpPour textArchDownPour textCirclePour textButtonPour',
	'textCurveUp textCurveDown textCascadeUp textCascadeDown textWave1 textWave2 textWave3 textWave4 textInflate textDeflate',
	'textInflateBottom textDeflateBottom textInflateTop textDeflateTop textDeflateInflate textDeflateInflateDeflate',
	'textFadeRight textFadeLeft textFadeUp textFadeDown textSlantUp textSlantDown textCanUp textCanDown',
].flatMap((row) => row.split(' '));
const FIRST_WORD_ART = 136;
export const wordArtType = (name: string): number | undefined => {
	const index = WORD_ART.indexOf(name);
	return index < 0 ? undefined : index + FIRST_WORD_ART;
};
export const WORD_ART_NAMES: readonly string[] = WORD_ART;

export const TEXT_PROPS = { text: 192, size: 195, font: 197, flags: 255 } as const;
const BLACK = 0x40;
const WHITE = 0x41;
const COLORS = [385, 387, 448, 450];
const GRADIENT_STOPS = 407;
const DIRECTIONS = ['horizontal', 'stacked', 'up', 'down'] as const;
const CONTROL_TYPES = [0x07, 0x0b, 0x0c, 0x0d, 0x0e, 0x0f, 0x10, 0x11, 0x12, 0x13, 0x14];

/** Whether an object is a shape of this model, rather than a picture, chart, comment or control. */
export function isShape({ obj }: DrawingShape): boolean {
	const type = objectType(obj);
	return type !== undefined && ![0x05, 0x08, 0x19, ...CONTROL_TYPES].includes(type);
}

export const kindOf = (node: ArtNode): XlsShapeKind => {
	const flags = shapeFlags(node);
	const type = childOf(node, OA.FSP)!.instance;
	if (flags & FSP.group) return 'group';
	if (type === 202) return 'textBox';
	if ((type >= 24 && type <= 31) || (type >= 136 && type <= 175)) return 'wordArt';
	if (type === 20) return 'line';
	if (type >= 32 && type <= 40) return 'connector';
	return type === 0 || isOutline(node) ? 'freeform' : 'shape';
};

/** The shape with palette colours replaced by their values, for the shared format readers. */
export function resolved(node: ArtNode, palette: readonly string[]): ArtNode {
	const copy = { ...node, children: (node.children ?? []).map((child) => ({ ...child })) };
	const literal = (value: number): number => {
		if (value >>> 24 !== 0x08) return value;
		const index = value & 0xffff;
		const rgb = index === BLACK ? '000000' : index === WHITE ? 'FFFFFF' : (shapeColor(value, palette).rgb ?? '000000');
		const number = parseInt(rgb, 16);
		return ((number & 0xff) << 16) | (number & 0xff00) | (number >>> 16);
	};
	const changes = new Map<number, number>();
	for (const id of COLORS) {
		const value = getProp(copy, id);
		if (value !== undefined && value >>> 24 === 0x08) changes.set(id, literal(value));
	}
	if (changes.size) setProps(copy, changes);
	const stops = getComplexProp(copy, GRADIENT_STOPS);
	if (stops && stops.length >= 6) {
		const data = stops.slice();
		const view = viewOf(data);
		for (let at = 6; at + 8 <= data.length; at += 8) view.setUint32(at, literal(view.getUint32(at, true)), true);
		setComplexProp(copy, GRADIENT_STOPS, data);
	}
	return copy;
}
/** A colour with the palette entry it was stated as. */
function colorOf(chain: readonly ArtNode[], id: number, rgb: string | undefined): XlsColor | undefined {
	const value = chain.map((owner) => getProp(owner, id)).find((item) => item !== undefined);
	if (!rgb) return undefined;
	return value !== undefined && value >>> 24 === 0x08 ? { index: value & 0xffff, rgb } : { rgb };
}

export interface ShapeContext extends ChartContext {
	group: XlsDrawingGroup;
}

export const gradientOf = (gradient: NonNullable<ReturnType<typeof readFill>['gradient']>): XlsShapeGradient => ({
	shape: gradient.shape,
	...(gradient.angle === undefined ? {} : { angle: gradient.angle }),
	...(gradient.center ? { center: { ...gradient.center } } : {}),
	stops: gradient.stops.map((stop) => ({ position: stop.position, rgb: stop.color.rgb ?? '000000' })),
});

function readFormat(node: ArtNode, { palette, group }: ShapeContext): Pick<XlsShape, 'fill' | 'line'> {
	const plain = [node, group.root];
	const chain = plain.map((owner) => resolved(owner, palette));
	const fill = readFill(chain);
	const line = readLine(chain);
	const color = colorOf(plain, 385, fill.color?.rgb);
	const backColor = fill.type === 'pattern' ? colorOf(plain, 387, fill.backColor?.rgb) : undefined;
	const lineColor = colorOf(plain, 448, line.color?.rgb);
	const image = fill.type === 'pattern' ? group.entries()[(fill.pictureIndex ?? 0) - 1] : undefined;
	const file = image && readStoredPicture(image);
	const pattern = file && patternOf(file);
	const { gradient } = fill;
	return {
		fill: {
			visible: fill.visible,
			type: fill.type,
			...(color ? { color } : {}),
			opacity: fill.opacity,
			...(backColor ? { backColor } : {}),
			...(gradient
				? { gradient: gradientOf(gradient) }
				: {}),
			...(pattern ? { pattern } : {}),
		},
		line: {
			visible: line.visible,
			...(lineColor ? { color: lineColor } : {}),
			width: line.widthPoints,
			dash: line.dash,
			opacity: line.opacity,
			...(line.start ? { start: { ...line.start } } : {}),
			...(line.end ? { end: { ...line.end } } : {}),
		},
	};
}

/** Text of a formula inside an object record. */
export function objectFormulaText(record: XlsRec, role: ObjectFormulaRole, { formulas, budget }: ChartContext): string | undefined {
	const found = objectFormulas(record)?.find((item) => item.role === role);
	if (!found || budget.work <= 0) return undefined;
	const rgce = record.data.subarray(found.start, found.start + found.length);
	const limits = { maxChars: 8192, work: Math.min(budget.work, 4096) };
	const result = decodeFormulaBounded(rgce, new Uint8Array(), formulas, { row: 0, col: 0 }, limits);
	budget.work = Math.max(0, budget.work - result.work);
	return result.text;
}

/** The `TXO` of a shape with its continuations. */
export function textRecordsOf(node: ArtNode, drawing: XlsDrawing): XlsRec[] {
	const box = childOf(node, OA.ClientTextbox);
	const records = (box && drawing.hosts.get(box)) ?? [];
	return records[0]?.op === 0x01b6 && records[0].data.length >= 14 ? records : [];
}

export function readShapeText(node: ArtNode, drawing: XlsDrawing, context: ChartContext): XlsShapeText | undefined {
	const records = textRecordsOf(node, drawing);
	const [head, ...rest] = records;
	if (!head) return undefined;
	const record = { opcode: head.op, offset: 0, data: head.data, continues: rest.map((item) => item.data) };
	const formula = objectFormulaText(head, 'text', context);
	const flags = getProps(node, PROP.textFlags).find((value) => value & 0x20000);
	return {
		text: parseTxoText(record),
		...parseTxoFormat(record),
		direction: DIRECTIONS[viewOf(head.data).getUint16(2, true)] ?? 'horizontal',
		autoSize: flags !== undefined && (flags & 2) !== 0,
		...(formula === undefined ? {} : { formula }),
	};
}

function readWordArt(node: ArtNode): XlsWordArtText {
	const flags = getProp(node, TEXT_PROPS.flags) ?? 0;
	const font = getTextProp(node, TEXT_PROPS.font);
	const on = (bit: number): boolean => (flags & (bit << 16)) !== 0 && (flags & bit) !== 0;
	return {
		text: (getTextProp(node, TEXT_PROPS.text) ?? '').replace(/\r\n?/g, '\n'),
		...(font ? { font } : {}),
		size: (getProp(node, TEXT_PROPS.size) ?? 36 * 65536) / 65536,
		bold: on(0x20),
		italic: on(0x10),
	};
}

/** Labels and place every kind of drawing object has. */
export function describeObject(shape: DrawingShape): Pick<XlsShape, 'id' | 'name' | 'description' | 'hidden' | 'anchor' | 'groupId'> {
	const { node, obj, groups } = shape;
	const name = shapeName(node);
	const description = shapeDescription(node);
	const anchor = groups.length ? undefined : readAnchor(childOf(node, OA.ClientAnchor)?.data);
	return {
		id: objectId(obj!),
		...(name ? { name } : {}),
		...(description ? { description } : {}),
		hidden: isShapeHidden(node),
		...(anchor ? { anchor } : {}),
	};
}

/** The shapes of a drawing with the lookups their relations need. */
export class ShapeIndex {
	readonly shapes: readonly DrawingShape[];
	readonly #byShape = new Map<number, number>();
	readonly #byOwner = new Map<ArtNode, number>();
	readonly #members = new Map<ArtNode, number[]>();
	readonly #connections = new Map<number, ReturnType<XlsDrawing['connections']>[number]>();
	constructor(readonly drawing: XlsDrawing) {
		this.shapes = drawing.shapes();
		for (const { node, owner, obj, groups } of this.shapes) {
			if (!obj) continue;
			const id = objectId(obj);
			this.#byShape.set(shapeId(node), id);
			this.#byOwner.set(owner, id);
			const parent = groups[0]?.owner;
			if (parent) {
				const list = this.#members.get(parent);
				if (list) list.push(id);
				else this.#members.set(parent, [id]);
			}
		}
		for (const item of drawing.connections()) this.#connections.set(item.connector, item);
	}
	groupOf = ({ groups }: DrawingShape): number | undefined => groups[0] && this.#byOwner.get(groups[0].owner);
	membersOf = ({ owner }: DrawingShape): number[] => this.#members.get(owner) ?? [];
	/** Object ids and sites the ends of a connector are attached to. */
	endsOf({ node }: DrawingShape): (XlsConnection | undefined)[] {
		return (this.#connections.get(shapeId(node))?.ends ?? []).map(({ shape, site }) => {
			const id = shape ? this.#byShape.get(shape) : undefined;
			return id === undefined ? undefined : { shapeId: id, site };
		});
	}
}

export function describeShape(shape: DrawingShape, index: ShapeIndex, context: ShapeContext): XlsShape {
	const { node, obj } = shape;
	const { drawing } = index;
	const kind = kindOf(node);
	const flags = shapeFlags(node);
	const type = childOf(node, OA.FSP)!.instance;
	const preset = (kind === 'freeform' ? 'freeform' : presetName(type)) ?? WORD_ART[type - FIRST_WORD_ART];
	const macro = objectFormulaText(obj!, 'macro', context);
	const out: XlsShape = {
		...describeObject(shape),
		kind,
		...(preset && kind !== 'group' ? { type: preset } : {}),
		rotation: Math.round(rotationOf(node) * 1000) / 1000,
		flipH: (flags & FSP.flipH) !== 0,
		flipV: (flags & FSP.flipV) !== 0,
		...(macro === undefined ? {} : { macro }),
	};
	const parent = index.groupOf(shape);
	if (parent !== undefined) out.groupId = parent;
	if (kind === 'group') {
		out.members = index.membersOf(shape);
		return out;
	}
	const adjustments = readAdjustments(node);
	if (adjustments.length) out.adjustments = adjustments.map((value) => value ?? null);
	const path = kind === 'freeform' ? readShapePath(node) : undefined;
	if (path) out.path = path;
	Object.assign(out, readFormat(node, context));
	const text = readShapeText(node, drawing, context);
	if (text) out.text = text;
	if (kind === 'wordArt') out.wordArt = readWordArt(node);
	if (kind === 'connector') {
		const [from, to] = index.endsOf(shape);
		if (from) out.from = from;
		if (to) out.to = to;
	}
	return out;
}
