/**
 * Border, outline, pattern and transparency of comment boxes.
 *
 * @module legacy-excel-comment-look
 */
import { art, XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { readStoredPicture } from './legacy-excel-object-read.js';
import { DrawingEdit, release } from './legacy-excel-object-edit.js';
import { setFill, type XlsShapeFillInput } from './legacy-excel-shape-edit.js';
import { gradientOf, resolved } from './legacy-excel-shape-read.js';
import { refuse, XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsColorInput } from './legacy-excel-style-editor.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsColor, XlsComment, XlsCommentLine } from './legacy-excel-workbook-types.js';
import { FILL_KIND_PROPS, patternImage, patternOf } from './ppt/edit/fill-effects.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { atom, childOf } from './ppt/edit/record-node.js';
import { readFill, readLine, writeLine } from './ppt/edit/shape-format.js';
import { presetName, presetType } from './ppt/edit/shape-presets.js';
import { getProp, PROP, setProps } from './ppt/edit/shape-props.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';

const TEXT_BOX = 202;
const PATTERN_FILL = 1;
/** Palette entry of the text of tooltips, which borders have by default. */
const TOOLTIP_TEXT = 81;

export interface XlsCommentLook {
	/** 0 (transparent) to 1 (opaque) for the background. */
	opacity?: number;
	/** Dots or lines in the `fill` colour over `backColor`; `null` goes back to one colour. */
	pattern?: NonNullable<XlsComment['pattern']> | null;
	backColor?: XlsColorInput;
	/** Colours that run into each other instead of `fill`; `null` goes back to one colour. */
	gradient?: NonNullable<XlsShapeFillInput['gradient']> | null;
	/** Image file behind the text, stretched unless `tile` is set; `null` goes back to one colour. */
	picture?: NonNullable<XlsShapeFillInput['picture']> | null;
	/** Border, with its width in points. */
	line?: Partial<Omit<XlsCommentLine, 'color'>> & { color?: XlsColorInput };
	/** Outline, such as `rectangle`, `roundedRectangle`, `ellipse` or `cloudCallout`. */
	shape?: string;
}

const LOOK = ['opacity', 'pattern', 'backColor', 'gradient', 'picture', 'line', 'shape'] as const;
export const hasLook = (box: XlsCommentLook): boolean => LOOK.some((key) => box[key] !== undefined);

/** Whether a box shows a texture, a picture or a gradient, which one colour or a pattern must replace. */
export function hasRichFill(editor: XlsWorkbookEditor, tab: number, id: number): boolean {
	try {
		const node = new XlsDrawing(editor.sheet(tab).records).find(id)?.node;
		return (node && (getProp(node, PROP.fillType) ?? 0) > PATTERN_FILL) === true;
	} catch (error) {
		if (error instanceof XlsRefusal) return false;
		throw error;
	}
}

/** Fill a box with a gradient or picture, or take one away. */
function setRichFill(editor: XlsWorkbookEditor, tab: number, id: number, { gradient, picture }: XlsCommentLook): void {
	const edit = new DrawingEdit(editor, tab);
	const node = edit.drawing.find(id)?.node ?? refuse('comment-object-not-found');
	try {
		if (gradient) setFill(edit, node, { gradient });
		else if (picture) setFill(edit, node, { picture });
		else {
			edit.drop(getProp(node, PROP.fillPicture));
			setProps(node, new Map([...FILL_KIND_PROPS.map((prop) => [prop, undefined] as const), [PROP.fillType, 0]]));
		}
	} catch (error) {
		if (error instanceof XlsRefusal && error.reason === 'invalid-shape-format') refuse('invalid-comment');
		throw error;
	}
	edit.finish();
}

/** Give the box of a comment, found by its object id, another look. */
export function setCommentLook(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	look: XlsCommentLook & { fill?: XlsColorInput },
	colorRef: (color: XlsColorInput) => number,
): void {
	const { opacity, pattern, backColor, gradient, picture, line, shape, fill } = look;
	if (gradient || picture) {
		if ((gradient && picture) || fill || pattern || backColor) refuse('invalid-comment');
		setRichFill(editor, tab, id, look);
	} else if ((gradient === null || picture === null || fill || pattern) && hasRichFill(editor, tab, id)) setRichFill(editor, tab, id, {});
	const drawing = new XlsDrawing(editor.sheet(tab).records);
	const node = drawing.find(id)?.node ?? refuse('comment-object-not-found');
	if (shape !== undefined) {
		const type = typeof shape !== 'string' ? undefined : shape === 'textBox' ? TEXT_BOX : presetType(shape);
		const own = childOf(node, OA.FSP);
		if (type === undefined || !own) refuse('invalid-comment');
		own!.instance = type!;
	}
	const props = new Map<number, number | undefined>();
	if (opacity !== undefined) {
		if (typeof opacity !== 'number' || !(opacity >= 0 && opacity <= 1)) refuse('invalid-comment');
		props.set(PROP.fillOpacity, Math.round(opacity * 65536));
	}
	if (backColor !== undefined) props.set(PROP.fillBackColor, colorRef(backColor));
	const used = pattern === undefined ? undefined : getProp(node, PROP.fillPicture);
	if (pattern === null && !gradient && !picture) props.set(PROP.fillType, 0).set(PROP.fillPicture, undefined);
	else if (pattern) {
		const group = new XlsDrawingGroup(editor.stream.globals);
		const image = patternImage(pattern) ?? refuse('invalid-comment');
		props.set(PROP.fillPicture, group.addPicture(encodePicture(image))).set(PROP.fillType, PATTERN_FILL);
		group.write();
	}
	art(() => {
		setProps(node, props);
		if (!line) return;
		if (typeof line !== 'object' || Object.keys(line).some((key) => !['visible', 'color', 'width', 'dash', 'opacity'].includes(key)))
			refuse('invalid-comment');
		const { color, width, ...rest } = line;
		const value = color && colorRef(color);
		try {
			writeLine(node, {
				...rest,
				...(width === undefined ? {} : { widthPoints: width }),
				// Turns the line on; the value follows, as it can be a palette entry.
				...(value === undefined ? {} : { color: { rgb: '000000' } }),
			});
		} catch (error) {
			if (error instanceof PptEditRefusal) refuse('invalid-comment');
			throw error;
		}
		if (value !== undefined) setProps(node, new Map([[PROP.lineColor, value]]));
	});
	drawing.write();
	if (!used || gradient || picture) return;
	const group = new XlsDrawingGroup(editor.stream.globals);
	release(editor, group, used);
	group.write();
}

/** Stored pictures that the box of a comment shows. */
export function lookPictures(editor: XlsWorkbookEditor, tab: number, id: number): number[] {
	try {
		const node = new XlsDrawing(editor.sheet(tab).records).find(id)?.node;
		return node ? [PROP.fillPicture, PROP.linePicture].flatMap((prop) => getProp(node, prop) || []) : [];
	} catch (error) {
		if (error instanceof XlsRefusal) return [];
		throw error;
	}
}
/** Drop the pictures of a removed box that nothing else shows. */
export function releaseLook(editor: XlsWorkbookEditor, pictures: readonly number[]): void {
	if (!pictures.length) return;
	const group = new XlsDrawingGroup(editor.stream.globals);
	for (const index of pictures) release(editor, group, index);
	group.write();
}

/** Images of patterned boxes by their anchors, to be named once the picture store is read. */
const patterns = new WeakMap<object, number>();
export function notePattern(anchor: XlsComment['anchor'], props: ReadonlyMap<number, number>): void {
	const image = props.get(PROP.fillPicture | 0x4000) ?? props.get(PROP.fillPicture);
	if (anchor && image && props.get(PROP.fillType) === PATTERN_FILL) patterns.set(anchor, image);
}

/** Kind of the background and its gradient, from the content of an `OfficeArtFOPT`. */
export function readCommentFill(data: Uint8Array, count: number, palette: readonly string[]): Pick<XlsComment, 'fillType' | 'gradient'> {
	try {
		const node = resolved({ type: OA.SpContainer, instance: 0, version: 15, children: [atom(OA.FOPT, data, count, 3)] }, palette);
		const { type, gradient } = readFill([node]);
		return { ...(type === 'solid' ? {} : { fillType: type }), ...(gradient ? { gradient: gradientOf(gradient) } : {}) };
	} catch (error) {
		// Damaged properties leave the fill out.
		if (error instanceof RangeError || error instanceof PptEditRefusal) return {};
		throw error;
	}
}

/** Look of a box from its shape type and simple properties. */
export function readCommentLook(
	type: number,
	props: ReadonlyMap<number, number>,
	color: (value: number) => XlsColor,
): Partial<Pick<XlsComment, 'opacity' | 'backColor' | 'line' | 'shape'>> {
	const table: number[] = [];
	for (const [id, value] of props)
		table.push(id & 0xff, (id >>> 8) & 0x3f, value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff, value >>> 24);
	const node = { type: OA.SpContainer, children: [atom(OA.FOPT, Uint8Array.from(table), props.size, 3)] };
	const line = readLine([node as Parameters<typeof readLine>[0][number]]);
	const lineColor = props.get(PROP.lineColor);
	const shape = presetName(type);
	const opacity = props.get(PROP.fillOpacity);
	const back = props.get(PROP.fillBackColor);
	const patterned = props.get(PROP.fillType) === PATTERN_FILL;
	const border = {
		visible: line.visible,
		...(lineColor === undefined ? {} : { color: color(lineColor) }),
		width: line.widthPoints,
		dash: line.dash,
		opacity: line.opacity,
	};
	const plain =
		border.visible &&
		(!border.color || border.color.index === TOOLTIP_TEXT) &&
		border.width === 0.75 &&
		border.dash === 'solid' &&
		border.opacity === 1;
	return {
		...(shape && type !== TEXT_BOX ? { shape } : {}),
		...(opacity === undefined || opacity === 65536 ? {} : { opacity: Math.round((opacity / 65536) * 1000) / 1000 }),
		...(patterned && back !== undefined ? { backColor: color(back) } : {}),
		...(plain ? {} : { line: border }),
	};
}

/** Name the patterns of comment boxes from the workbook's pictures. */
export function nameCommentPatterns(comments: readonly XlsComment[], pictures: () => XlsDrawingGroup): void {
	const used = comments.filter(({ anchor }) => anchor && patterns.has(anchor));
	if (!used.length) return;
	let entries: ReturnType<XlsDrawingGroup['entries']>;
	try {
		entries = pictures().entries();
	} catch {
		return;
	}
	for (const comment of used) {
		const file = readStoredPicture(entries[patterns.get(comment.anchor!)! - 1]);
		const pattern = file && patternOf(file);
		if (pattern) comment.pattern = pattern;
	}
}
