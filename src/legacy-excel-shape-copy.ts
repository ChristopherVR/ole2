/**
 * Copies of shapes in the format of `.xlsx` files. Excel 2007 and later store one
 * beside the records of a shape and take from it what the records cannot hold:
 * glows, bevels, reflections, theme colours, effects of text.
 *
 * Excel 16 takes the place of the shape, its name and what a connector holds on to
 * from the records. Everything else, the text too, comes from the copy while its
 * checksum fits the records. An empty checksum fits all of them. So a changed shape
 * needs the change in its copy as well, or loses the copy.
 *
 * @module legacy-excel-shape-copy
 */
import type { ArtNode, DrawingShape } from './legacy-excel-drawing.js';
import type { XlsCellPoint } from './legacy-excel-anchor.js';
import type { DrawingEdit } from './legacy-excel-object-edit.js';
import type { XlsShapeFillInput, XlsShapeLineInput } from './legacy-excel-shape-edit.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { presetOutline } from './legacy-excel-shape-guides.js';
import type { XlsShapePath } from './legacy-excel-shape-path.js';
import { kindOf, textRecordsOf } from './legacy-excel-shape-read.js';
import { viewOf, XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsColorInput } from './legacy-excel-style-editor.js';
import type { XlsFont } from './legacy-excel-workbook-types.js';
import { parseTxoFormat, parseTxoText } from './legacy-excel-workbook-sheet-extras.js';
import { readFill, readLine, type PptFillChange } from './ppt/edit/shape-format.js';
import { readAdjustments } from './ppt/edit/shape-insert.js';
import { getComplexProp, getProp, PROP, setProps } from './ppt/edit/shape-props.js';
import { FSP, fspOf, rotationOf, shapeFlags } from './ppt/edit/shape-tree.js';
import { childOf } from './ppt/edit/record-node.js';
import { OA } from './ppt/record-types.js';
import type { PptColor } from './ppt/edit/text-format.js';
import { PptEditRefusal, refuse } from './ppt/edit/text-body.js';
import { colorXml, drawing, SHAPE_ORDER } from './ppt/ooxml/drawing-xml.js';
import { copyOf, guarded, isStandIn, type ShapeCopy } from './ppt/ooxml/shape-copy.js';
import { attribute, child, element, escapeXml, isElement, placeChild, removeChildren, setAttribute, type XmlElement } from './ppt/ooxml/xml.js';

/** `verLastXLSaved` of Excel 2007. Older versions keep a copy when they change its shape. */
const EXCEL_2007 = 4;
const HIDDEN = 2;
const AUTO_SIZE = 2;
const EMU = 12700;
const PLACEMENTS = { moveAndSize: undefined, move: 'oneCell', free: 'absolute' } as const;
const WRAPPERS = ['xdr:anchor', 'xdr:object'];
const SPREADSHEET = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

const has = (node: ArtNode): boolean => getProp(node, PROP.metroBlob) !== undefined;
const drop = (node: ArtNode): void => {
	if (has(node)) setProps(node, new Map([[PROP.metroBlob, undefined]]));
};
const mirrored = (node: ArtNode): { flipH: boolean; flipV: boolean } => ({
	flipH: (shapeFlags(node) & FSP.flipH) !== 0,
	flipV: (shapeFlags(node) & FSP.flipV) !== 0,
});
const hidden = (node: ArtNode): boolean => ((getProp(node, PROP.shapeFlags) ?? 0) & HIDDEN) !== 0;
const turnOf = (angle: number): number => ((angle % 360) + 360) % 360;

/** Whether a program that leaves copies alone changed the shape after Excel wrote it. */
function outdated(node: ArtNode, copy: ShapeCopy): boolean {
	const { rotation, flipH, flipV } = copy.orientation;
	const now = mirrored(node);
	const apart = Math.abs(turnOf(rotation) - turnOf(rotationOf(node)));
	if (Math.min(apart, 360 - apart) > 0.01 || flipH !== now.flipH || flipV !== now.flipV) return true;
	if (['1', 'true'].includes(attribute(copy.identity, 'hidden') ?? '') !== hidden(node)) return true;
	const { properties, line } = copy;
	const width = line && attribute(line, 'w');
	if (width && Math.abs(Number(width) / EMU - readLine([node]).widthPoints) > 0.05) return true;
	const plain = child(child(properties, 'a:solidFill'), 'a:srgbClr');
	const { type, color } = readFill([node]);
	return !!plain && !plain.children.length && type === 'solid' && !!color?.rgb && attribute(plain, 'val')?.toUpperCase() !== color.rgb;
}

/** Changes to the copy of one shape. */
export class CopyChange {
	constructor(
		readonly copy: ShapeCopy,
		private readonly edit: DrawingEdit,
		private readonly shape: DrawingShape,
	) {}
	#color(color: XlsColorInput): PptColor {
		return { rgb: color.rgb ?? (color.index === undefined ? undefined : this.edit.editor.styles.paletteColor(color.index)) ?? refuse('No such colour') };
	}
	fill(input: XlsShapeFillInput): void {
		const { color, backColor, opacity, gradient, picture, ...rest } = input;
		const patterned = input.pattern !== undefined || backColor !== undefined;
		const whole = color ?? gradient ?? picture;
		const change: PptFillChange = {
			...rest,
			...(color && !patterned ? { type: 'solid' } : {}),
			...(color ? { color: this.#color(color) } : {}),
			...(backColor ? { backColor: this.#color(backColor) } : {}),
			...(gradient ? { gradient: { ...gradient, stops: gradient.stops.map(({ position, rgb }) => ({ position, color: { rgb } })) } } : {}),
			...(picture ? { picture } : {}),
			// The records keep the opacity of the fill before.
			...(whole ? { opacity: readFill([this.shape.node]).opacity } : opacity === undefined ? {} : { opacity }),
		};
		this.copy.setFill(change);
	}
	line(input: XlsShapeLineInput): void {
		const { color, width, opacity, ...rest } = input;
		this.copy.setLine({
			...rest,
			...(width === undefined ? {} : { widthPoints: width }),
			...(color ? { color: this.#color(color), opacity: readLine([this.shape.node]).opacity } : opacity === undefined ? {} : { opacity }),
		});
	}
	orientation(): void {
		const { flipH, flipV } = mirrored(this.shape.node);
		this.copy.setOrientation(rotationOf(this.shape.node), flipH, flipV);
	}
	visibility(): void {
		setAttribute(this.copy.identity, 'hidden', hidden(this.shape.node) ? 1 : undefined);
	}
	/** The preset outline with its handles; `type` says that it is another one than before. */
	outline(type: boolean): void {
		const { node } = this.shape;
		const frame = frameOf(this.shape, this.edit.grid) ?? refuse('The shape has no size');
		const next = presetOutline(fspOf(node).instance, readAdjustments(node), frame) ?? refuse('No such outline in the copy');
		const { properties } = this.copy;
		if (!type && attribute(child(properties, 'a:prstGeom') ?? refuse('The copy has an outline of its own'), 'prst') !== next.name) refuse('The copy has another outline');
		this.#geometry(drawing('a:prstGeom', { prst: next.name }, [element('a:avLst', {}, next.guides.map(({ name, value }) => element('a:gd', { name, fmla: `val ${value}` })))]));
	}
	#geometry(outline: XmlElement): void {
		removeChildren(this.copy.properties, ['a:custGeom', 'a:prstGeom']);
		placeChild(this.copy.properties, outline, SHAPE_ORDER);
	}
	path({ width, height, steps }: XlsShapePath): void {
		const unit = (value: number): number => Math.round(value * EMU);
		const points = (values: readonly number[]): XmlElement[] => Array.from({ length: values.length / 2 }, (_, i) => element('a:pt', { x: unit(values[i * 2]!), y: unit(values[i * 2 + 1]!) }));
		const drawn = steps.map((step) =>
			'close' in step ? element('a:close') : 'move' in step ? element('a:moveTo', {}, points(step.move)) : 'line' in step ? element('a:lnTo', {}, points(step.line)) : element('a:cubicBezTo', {}, points(step.curve)));
		this.#geometry(drawing('a:custGeom', {}, [
			...['a:avLst', 'a:gdLst', 'a:ahLst', 'a:cxnLst'].map((name) => element(name)),
			element('a:rect', { l: 0, t: 0, r: 'r', b: 'b' }),
			element('a:pathLst', {}, [element('a:path', { w: unit(width), h: unit(height) }, drawn)]),
		]));
	}
	/** Text, fonts and alignment as the records have them now. */
	text(): void {
		writeText(this.copy, this.edit, this.shape.node);
	}
	/** Say what holds the shape: the sheet, or a group on it. */
	holder(grouped: boolean): void {
		const { document, root } = this.copy;
		if (!WRAPPERS.includes(document.root.name)) refuse('The copy belongs to a chart');
		document.root = grouped
			? element('xdr:object', { 'xmlns:xdr': SPREADSHEET }, [root])
			: element('xdr:anchor', { 'xmlns:xdr': SPREADSHEET }, [element('xdr:twoCellAnchor', {}, [root, element('xdr:clientData')])]);
	}
	/**
	 * Repeat the place of the shape and what happens to it when cells change. Excel
	 * drops a copy that says something else about the latter than the records, and
	 * scales a shape by what is left between their places.
	 */
	place(checks: XmlElement): void {
		const { document } = this.copy;
		if (!WRAPPERS.includes(document.root.name)) return;
		removeChildren(checks, ['a:xlAnchor']);
		const wrapper = child(document.root, 'xdr:twoCellAnchor');
		if (!wrapper) return;
		const { grid } = this.edit;
		const data = childOf(this.shape.node, OA.ClientAnchor)?.data;
		const anchor = grid.read(data) ?? refuse('The shape has no place');
		const frame = frameOf(this.shape, grid) ?? refuse('The shape has no place');
		const emu = (points: number): number => Math.round(points * EMU);
		// Records count in fractions of the cell under a corner.
		const inCell = (point: XlsCellPoint): { row: number; col: number; right: number; down: number } => {
			const { width, height } = grid.bounds({ from: { ...point, x: 0, y: 0 }, to: point, placement: 'move' });
			return { row: point.row, col: point.col, right: emu(width), down: emu(height) };
		};
		const [from, to] = [inCell(anchor.from), inCell(anchor.to)];
		const inSheet = (name: string, { row, col, right, down }: typeof from): XmlElement =>
			element(name, {}, ([['xdr:col', col], ['xdr:colOff', right], ['xdr:row', row], ['xdr:rowOff', down]] as const).map(([key, value]) => element(key, {}, [String(value)])));
		removeChildren(wrapper, ['xdr:from', 'xdr:to']);
		wrapper.children.unshift(inSheet('xdr:from', from), inSheet('xdr:to', to));
		setAttribute(wrapper, 'editAs', PLACEMENTS[anchor.placement]);
		const transform = child(this.copy.properties, 'a:xfrm');
		if (transform) {
			removeChildren(transform, ['a:off', 'a:ext']);
			transform.children.unshift(element('a:off', { x: emu(frame.left), y: emu(frame.top) }), element('a:ext', { cx: emu(frame.width), cy: emu(frame.height) }));
			transform.empty = false;
		}
		const inRecords = (name: string, { row, col, right, down }: typeof from): XmlElement => element(name, { row, col, rowOffset: down, colOffset: right });
		const flags = viewOf(data!).getUint16(0, true);
		checks.children.push(element('a:xlAnchor', { fMove: flags & 1 || undefined, fResize: flags & 2 ? 1 : undefined }, [inRecords('a:from', from), inRecords('a:to', to)]));
		checks.empty = false;
	}
}

/** What an edit does with the copy of its shape once the records are changed. `now` is the shape when it moved to another place in the drawing. */
export type CopyEdit = (change: (copy: CopyChange) => void, now?: DrawingShape) => void;

/**
 * Take the copy of a shape before its records change. The result repeats a change in
 * it, or drops it when it cannot hold the change. Copies of groups around the shape
 * go, and so does one that does not fit the shape. A move leaves both as they are.
 */
export function holdCopy(edit: DrawingEdit, shape: DrawingShape, moves = false): CopyEdit {
	const { node, groups } = shape;
	const around = groups.some((group) => has(group.node));
	if (!moves) for (const group of groups) drop(group.node);
	const copy = around ? undefined : attempt(() => usable(edit, node));
	if (!copy) {
		if (!moves) drop(node);
		return () => {};
	}
	return (change, now = shape) => {
		const kept = attempt(() => {
			const next = new CopyChange(copy, edit, now);
			change(next);
			// Text comes from the copy once its checksum is empty.
			if (copy.kind === 'shape' && lines(copy.text ?? '') !== lines(readRecords(edit, node)?.text ?? '')) next.text();
			guarded(() => copy.store(node, true, (checks) => next.place(checks)));
			return true;
		});
		if (!kept) drop(node);
	};
}
/** Drop the copies of a shape and of the groups around it. */
export function dropCopies({ node, groups }: DrawingShape): void {
	drop(node);
	for (const group of groups) drop(group.node);
}
const usable = (edit: DrawingEdit, node: ArtNode): ShapeCopy | undefined => copyInUse(edit.editor.stream.globals, node);
/** The copy that Excel 2007 and later take the looks of a shape from; `globals` are the records of the workbook. */
export function copyInUse(globals: readonly { data: Uint8Array }[], node: ArtNode): ShapeCopy | undefined {
	if (!getComplexProp(node, PROP.metroBlob)) return undefined;
	const start = globals[0]?.data;
	if (!start || start.length < 14 || (start[13]! & 0x0f) < EXCEL_2007) return undefined;
	// The fill and line of old WordArt are those of its letters.
	if (kindOf(node) === 'wordArt') return undefined;
	const copy = copyOf(node);
	if (!copy || !['shape', 'connector', 'picture'].includes(copy.kind) || isStandIn(node, copy) || outdated(node, copy)) return undefined;
	return copy;
}
/** A result, or undefined where the copy cannot hold it. */
function attempt<T>(run: () => T): T | undefined {
	try {
		return run();
	} catch (error) {
		if (error instanceof PptEditRefusal || error instanceof XlsRefusal) return undefined;
		throw error;
	}
}

const prefixOf = ({ root }: ShapeCopy): string => root.name.slice(0, root.name.indexOf(':') + 1);
const lines = (text: string): string => text.replace(/[\r\v]/g, '\n');

interface RecordText {
	text: string;
	runs: { start: number; font: XlsFont | undefined }[];
	horizontal: string;
	vertical: string;
	direction: number;
}
function readRecords(edit: DrawingEdit, node: ArtNode): RecordText | undefined {
	const [head, ...rest] = textRecordsOf(node, edit.drawing);
	if (!head || head.data.length < 18) return undefined;
	const view = viewOf(head.data);
	const record = { opcode: head.op, offset: 0, data: head.data, continues: rest.map(({ data }) => data) };
	const { horizontal = 'left', vertical = 'top', richText = [] } = parseTxoFormat(record);
	return { text: lines(parseTxoText(record)), runs: richText.map(({ start, font }) => ({ start, font: edit.editor.styles.readFont(font) })), horizontal, vertical, direction: view.getUint16(2, true) };
}

const ACROSS: Readonly<Record<string, string>> = { left: 'l', center: 'ctr', right: 'r', justify: 'just', distributed: 'dist' };
const DOWN: Readonly<Record<string, string>> = { top: 't', center: 'ctr', bottom: 'b' };
/** Values of `vert` by the direction of the records: across, stacked, up and down. */
const TURNED = [undefined, 'wordArtVert', 'vert270', 'vert'];

/** Alignment of text for the box and for its paragraphs. In turned text they change places, as Excel 16 converts them. */
function alignment({ horizontal, vertical, direction }: Pick<RecordText, 'horizontal' | 'vertical' | 'direction'>): { anchor: string; along: string } {
	if (!direction) return { anchor: DOWN[vertical] ?? 'ctr', along: ACROSS[horizontal] ?? 'l' };
	const up = direction === 2;
	const even = vertical === 'justify' || vertical === 'distributed';
	// Text down the box starts its lines at the right; stacked lines do so only when they fill the box.
	const right = !up && (direction === 3 || even);
	const anchor = horizontal === 'left' ? (right ? 'b' : 't') : horizontal === 'right' ? (right ? 't' : 'b') : 'ctr';
	return { anchor, along: vertical === 'top' ? (up ? 'r' : 'l') : vertical === 'bottom' ? (up ? 'l' : 'r') : (ACROSS[vertical] ?? 'ctr') };
}

function characterXml(name: string, font: XlsFont | undefined): XmlElement {
	if (!font) return element(name, { lang: 'en-US' });
	const underline = font.underline === 'none' ? 'none' : font.underline.startsWith('double') ? 'dbl' : 'sng';
	const baseline = { none: 0, superscript: 30000, subscript: -25000 }[font.script];
	return element(
		name,
		{ lang: 'en-US', sz: Math.round(font.size * 100), b: font.bold ? 1 : 0, i: font.italic ? 1 : 0, u: underline, strike: font.strike ? 'sngStrike' : 'noStrike', baseline },
		[element('a:solidFill', {}, [colorXml({ rgb: font.color.rgb ?? '000000' })]), element('a:latin', { typeface: font.name }), element('a:cs', { typeface: font.name })],
	);
}

function writeText(copy: ShapeCopy, edit: DrawingEdit, node: ArtNode): void {
	const source = readRecords(edit, node);
	if (!source || copy.kind !== 'shape') return;
	const { text, runs, direction } = source;
	if (/[\0-\x08\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) refuse('The copy cannot hold control characters');
	const prefix = prefixOf(copy);
	const { anchor, along } = alignment(source);
	let body = child(copy.root, `${prefix}txBody`);
	if (!body) {
		body = element(`${prefix}txBody`, {}, [drawing('a:bodyPr'), drawing('a:lstStyle')]);
		copy.root.children.push(body);
	}
	const box = child(body, 'a:bodyPr') ?? refuse('The copy has no text box');
	setAttribute(box, 'anchor', anchor);
	setAttribute(box, 'vert', TURNED[direction]);
	const fits = ((getProp(node, PROP.textFlags) ?? 0) & AUTO_SIZE) !== 0;
	if (fits !== (child(box, 'a:spAutoFit') !== undefined)) {
		removeChildren(box, ['a:spAutoFit', 'a:noAutofit', 'a:normAutofit']);
		if (fits) {
			placeChild(box, drawing('a:spAutoFit'), ['a:prstTxWarp', 'a:spAutoFit', 'a:scene3d', 'a:sp3d', 'a:flatTx', 'a:extLst']);
			box.empty = false;
		}
		setAttribute(box, 'wrap', fits ? 'none' : 'square');
	}
	let at = 0;
	const fontAt = (position: number): XlsFont | undefined => runs.filter(({ start }) => start <= position).at(-1)?.font ?? runs[0]?.font;
	const paragraphs = text.split('\n').map((line) => {
		const [start, end] = [at, at + line.length];
		at = end + 1;
		const cuts = [start, ...runs.map((run) => run.start).filter((cut) => cut > start && cut < end), end];
		const parts = cuts.slice(0, -1).flatMap((from, i) => {
			const part = text.slice(from, cuts[i + 1]);
			return part ? [element('a:r', {}, [characterXml('a:rPr', fontAt(from)), element('a:t', {}, [escapeXml(part)])])] : [];
		});
		return drawing('a:p', {}, [element('a:pPr', { algn: along, rtl: 0 }), ...(parts.length ? parts : [characterXml('a:endParaRPr', fontAt(start))])]);
	});
	body.children = [...body.children.filter((item) => !isElement(item) || item.name !== 'a:p'), ...paragraphs];
}
