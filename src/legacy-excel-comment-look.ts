/**
 * Border, outline, pattern and transparency of comment boxes.
 *
 * @module legacy-excel-comment-look
 */
import { art, XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { readStoredPicture } from './legacy-excel-object-read.js';
import { release } from './legacy-excel-object-edit.js';
import { refuse, XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsColorInput } from './legacy-excel-style-editor.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsColor, XlsComment, XlsCommentLine } from './legacy-excel-workbook-types.js';
import { patternImage, patternOf } from './ppt/edit/fill-effects.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { atom, childOf } from './ppt/edit/record-node.js';
import { readLine, writeLine } from './ppt/edit/shape-format.js';
import { presetName, presetType } from './ppt/edit/shape-presets.js';
import { getProp, PROP, setProps } from './ppt/edit/shape-props.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';

const TEXT_BOX = 202;
const PATTERN_FILL = 1;

export interface XlsCommentLook {
	/** 0 (transparent) to 1 (opaque) for the background. */
	opacity?: number;
	/** Dots or lines in the `fill` colour over `backColor`; `null` goes back to one colour. */
	pattern?: NonNullable<XlsComment['pattern']> | null;
	backColor?: XlsColorInput;
	/** Border, with its width in points. */
	line?: Partial<Omit<XlsCommentLine, 'color'>> & { color?: XlsColorInput };
	/** Outline, such as `rectangle`, `roundedRectangle`, `ellipse` or `cloudCallout`. */
	shape?: string;
}

const LOOK = ['opacity', 'pattern', 'backColor', 'line', 'shape'] as const;
export const hasLook = (box: XlsCommentLook): boolean => LOOK.some((key) => box[key] !== undefined);

/** Give the box of a comment, found by its object id, another look. */
export function setCommentLook(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	{ opacity, pattern, backColor, line, shape }: XlsCommentLook,
	colorRef: (color: XlsColorInput) => number,
): void {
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
	if (pattern === null) props.set(PROP.fillType, 0).set(PROP.fillPicture, undefined);
	else if (pattern !== undefined) {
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
	if (!used) return;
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

/** Images of patterned boxes, to be named once the picture store is read. */
const patterns = new WeakMap<object, number>();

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
	const image = props.get(PROP.fillPicture | 0x4000) ?? props.get(PROP.fillPicture);
	const patterned = props.get(PROP.fillType) === PATTERN_FILL;
	const out = {
		...(shape && type !== TEXT_BOX ? { shape } : {}),
		...(opacity === undefined || opacity === 65536 ? {} : { opacity: Math.round((opacity / 65536) * 1000) / 1000 }),
		...(patterned && back !== undefined ? { backColor: color(back) } : {}),
		line: {
			visible: line.visible,
			...(lineColor === undefined ? {} : { color: color(lineColor) }),
			width: line.widthPoints,
			dash: line.dash,
			opacity: line.opacity,
		},
	};
	if (patterned && image) patterns.set(out.line, image);
	return out;
}

/** Name the patterns of comment boxes from the workbook's pictures. */
export function nameCommentPatterns(comments: readonly XlsComment[], pictures: () => XlsDrawingGroup): void {
	const used = comments.filter(({ line }) => line && patterns.has(line));
	if (!used.length) return;
	let entries: ReturnType<XlsDrawingGroup['entries']>;
	try {
		entries = pictures().entries();
	} catch {
		return;
	}
	for (const comment of used) {
		const file = readStoredPicture(entries[patterns.get(comment.line!)! - 1]);
		const pattern = file && patternOf(file);
		if (pattern) comment.pattern = pattern;
	}
}
