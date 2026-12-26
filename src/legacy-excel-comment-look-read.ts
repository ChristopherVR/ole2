/**
 * Reads border, outline, pattern and transparency of comment boxes.
 *
 * @module legacy-excel-comment-look-read
 */
import type { XlsDrawingGroup } from './legacy-excel-drawing.js';
import { readStoredPicture } from './legacy-excel-object-read.js';
import { gradientOf, resolved } from './legacy-excel-shape-read.js';
import type { XlsColor, XlsComment } from './legacy-excel-workbook-types.js';
import { patternOf } from './ppt/edit/fill-effects.js';
import { atom } from './ppt/edit/record-node.js';
import { readFill, readLine } from './ppt/edit/shape-format.js';
import { presetName } from './ppt/edit/shape-presets.js';
import { PROP } from './ppt/edit/shape-props.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';

const TEXT_BOX = 202;
const PATTERN_FILL = 1;
/** Palette entry of the text of tooltips, which borders have by default. */
const TOOLTIP_TEXT = 81;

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
