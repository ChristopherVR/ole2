/**
 * Fill and line formatting of a shape ([MS-ODRAW] 2.3.7 and 2.3.8), resolved
 * through its master shape and the presentation defaults.
 *
 * @module ppt/edit/shape-format
 */

import { OA, RT } from '../record-types.js';
import { forgetPicture } from './pictures.js';
import { childOf, type PptNode } from './record-node.js';
import { getProp, getProps, PROP, setProps } from './shape-props.js';
import { refuse } from './text-body.js';
import type { PptColor } from './text-format.js';
import {
	FILL_KIND_PROPS,
	patternName,
	readGradient,
	writeGradient,
	writePattern,
	writePictureFill,
	type PptGradient,
	type PptGradientChange,
	type PptPatternName,
} from './fill-effects.js';
import type { EditSession } from './session.js';
import { colorRef, inheritedProp, shapeColor } from './shape-colors.js';

export type PptFillType =
	| 'solid'
	| 'pattern'
	| 'texture'
	| 'picture'
	| 'gradient'
	| 'background';
export interface PptFillFormat {
	readonly visible: boolean;
	readonly type: PptFillType;
	/** Foreground colour; undefined when the file uses a colour rule this model does not resolve. */
	readonly color?: PptColor;
	/** 0 (transparent) to 1 (opaque). */
	readonly opacity: number;
	/** Background colour of a pattern. */
	readonly backColor?: PptColor;
	readonly gradient?: PptGradient;
	/** Preset name; undefined for a pattern that is not one of PowerPoint's. */
	readonly pattern?: PptPatternName;
	/** Store position of the picture, texture or pattern image; see `document.pictures`. */
	readonly pictureIndex?: number;
}
/**
 * At most one of `gradient`, `pattern` and `picture` replaces the kind of fill.
 * `color` alone, or `type: 'solid'`, makes the fill solid; with `pattern` it is
 * the foreground.
 */
export interface PptFillChange {
	readonly visible?: boolean;
	readonly type?: 'solid';
	readonly color?: PptColor;
	readonly backColor?: PptColor;
	readonly opacity?: number;
	readonly gradient?: PptGradientChange;
	readonly pattern?: PptPatternName;
	/** Image file bytes, stretched over the shape unless `tile` is set. */
	readonly picture?: { readonly data: Uint8Array; readonly tile?: boolean };
}
export type PptArrowhead = 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'open';
export type PptArrowSize = 'small' | 'medium' | 'large';
export interface PptLineEnd {
	readonly type: PptArrowhead;
	readonly width: PptArrowSize;
	readonly length: PptArrowSize;
}
export type PptLineDash =
	| 'solid'
	| 'systemDash'
	| 'systemDot'
	| 'systemDashDot'
	| 'systemDashDotDot'
	| 'dot'
	| 'dash'
	| 'longDash'
	| 'dashDot'
	| 'longDashDot'
	| 'longDashDotDot';
export interface PptLineFormat {
	readonly visible: boolean;
	readonly color?: PptColor;
	readonly widthPoints: number;
	readonly dash: PptLineDash;
	readonly opacity: number;
	/** Arrowheads, present when the line has one. */
	readonly start?: PptLineEnd;
	readonly end?: PptLineEnd;
}
export type PptLineEndChange = Partial<PptLineEnd>;
export type PptLineChange = {
	readonly [K in Exclude<keyof PptLineFormat, 'start' | 'end'>]?: PptLineFormat[K];
} & {
	/** Change one end; `null` removes its arrowhead. */
	readonly start?: PptLineEndChange | null;
	readonly end?: PptLineEndChange | null;
};

const EMU_PER_POINT = 12700;
const FILL_ON = 0x10;
const LINE_ON = 0x08;
const DASHES: readonly PptLineDash[] = [
	'solid',
	'systemDash',
	'systemDot',
	'systemDashDot',
	'systemDashDotDot',
	'dot',
	'dash',
	'longDash',
	'dashDot',
	'longDashDot',
	'longDashDotDot',
];

const ARROWS: readonly PptArrowhead[] = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'open'];
const ARROW_SIZES: readonly PptArrowSize[] = ['small', 'medium', 'large'];
const LINE_ENDS = {
	start: [PROP.startArrow, PROP.startArrowWidth, PROP.startArrowLength],
	end: [PROP.endArrow, PROP.endArrowWidth, PROP.endArrowLength],
} as const;

/** Property tables to consult in order: the shape, its master shape, the defaults. */
export function propertyChain(
	shape: PptNode,
	document: PptNode,
	masterShape: PptNode | undefined,
): PptNode[] {
	const group = childOf(document, RT.DrawingGroup);
	const defaults = group && childOf(group, OA.DggContainer);
	return [shape, ...(masterShape ? [masterShape] : []), ...(defaults ? [defaults] : [])];
}
/** A boolean only counts where its matching "use" bit is set. */
function flagOf(chain: readonly PptNode[], id: number, bit: number, fallback: boolean): boolean {
	for (const owner of chain)
		for (const value of getProps(owner, id)) if (value & (bit << 16)) return (value & bit) !== 0;
	return fallback;
}
const opacityOf = (value: number | undefined): number =>
	value === undefined ? 1 : Math.min(1, Math.round((value / 65536) * 10000) / 10000);

export function readFill(
	chain: readonly PptNode[],
	scheme?: readonly string[],
	store?: { document: PptNode; pictures: Uint8Array | undefined },
): PptFillFormat {
	const type = inheritedProp(chain, PROP.fillType) ?? 0;
	const color = shapeColor(inheritedProp(chain, PROP.fillColor), 'FFFFFF', scheme);
	const back = type === 1 ? shapeColor(inheritedProp(chain, PROP.fillBackColor), 'FFFFFF', scheme) : undefined;
	const kinds: readonly PptFillType[] = ['solid', 'pattern', 'texture', 'picture'];
	const picture = type >= 1 && type <= 3 ? inheritedProp(chain, PROP.fillPicture) : undefined;
	const pattern = type === 1 && picture && store ? patternName(store.document, store.pictures, picture) : undefined;
	const gradient = type >= 4 && type <= 8 ? readGradient(chain, type, scheme) : undefined;
	return Object.freeze({
		visible: flagOf(chain, PROP.fillFlags, FILL_ON, true),
		type: type === 9 ? 'background' : (kinds[type] ?? 'gradient'),
		...(color ? { color: Object.freeze(color) } : {}),
		opacity: opacityOf(inheritedProp(chain, PROP.fillOpacity)),
		...(back ? { backColor: Object.freeze(back) } : {}),
		...(gradient ? { gradient: Object.freeze(gradient) } : {}),
		...(pattern ? { pattern } : {}),
		...(picture ? { pictureIndex: picture } : {}),
	});
}
function readLineEnd(chain: readonly PptNode[], [type, width, length]: readonly [number, number, number]): PptLineEnd | undefined {
	const kind = ARROWS[inheritedProp(chain, type) ?? 0];
	if (!kind || kind === 'none') return undefined;
	const size = (id: number): PptArrowSize => ARROW_SIZES[inheritedProp(chain, id) ?? 1] ?? 'medium';
	return Object.freeze({ type: kind, width: size(width), length: size(length) });
}
export function readLine(chain: readonly PptNode[], scheme?: readonly string[]): PptLineFormat {
	const color = shapeColor(inheritedProp(chain, PROP.lineColor), '000000', scheme);
	const width = inheritedProp(chain, PROP.lineWidth) ?? 9525;
	const start = readLineEnd(chain, LINE_ENDS.start);
	const end = readLineEnd(chain, LINE_ENDS.end);
	return Object.freeze({
		visible: flagOf(chain, PROP.lineFlags, LINE_ON, true),
		...(color ? { color: Object.freeze(color) } : {}),
		widthPoints: Math.round((width / EMU_PER_POINT) * 1000) / 1000,
		dash: DASHES[inheritedProp(chain, PROP.lineDash) ?? 0] ?? 'solid',
		opacity: opacityOf(inheritedProp(chain, PROP.lineOpacity)),
		...(start ? { start } : {}),
		...(end ? { end } : {}),
	});
}

function fixedOpacity(value: number): number {
	if (typeof value !== 'number' || !(value >= 0 && value <= 1)) refuse('Opacity must be 0 to 1');
	return Math.round(value * 65536);
}
function visibility(value: unknown): boolean {
	if (typeof value !== 'boolean') refuse('Visibility must be true or false');
	return value;
}
const withFlag = (shape: PptNode, id: number, bit: number, on: boolean): number =>
	(((getProp(shape, id) ?? 0) & ~bit) | (bit << 16) | (on ? bit : 0)) >>> 0;
function known(change: object, keys: readonly string[], what: string): void {
	if (typeof change !== 'object' || change === null) refuse(`${what} change must be an object`);
	for (const key of Object.keys(change)) if (!keys.includes(key)) refuse(`Unknown ${what} property ${key}`);
}

export function writeFill(session: EditSession, shape: PptNode, requested: PptFillChange): void {
	known(requested, ['visible', 'type', 'color', 'backColor', 'opacity', 'gradient', 'pattern', 'picture'], 'fill');
	const { visible, type, color, backColor, opacity, gradient, pattern, picture } = requested;
	if (type !== undefined && type !== 'solid') refuse('Use gradient, pattern or picture to create another kind of fill');
	const kinds = [type, gradient, pattern, picture].filter((kind) => kind !== undefined).length;
	if (kinds > 1) refuse('A fill change can set only one kind of fill');
	const patterned = pattern !== undefined || (kinds === 0 && backColor !== undefined);
	if (patterned && pattern === undefined && getProp(shape, PROP.fillType) !== 1)
		refuse('Only a pattern has a background colour');
	if (color !== undefined && (gradient || picture)) refuse('Colour belongs to a solid or pattern fill');
	if (backColor !== undefined && !patterned) refuse('Only a pattern has a background colour');
	const solid = type !== undefined || (color !== undefined && !patterned);
	if (kinds || solid) {
		const old = getProp(shape, PROP.fillPicture);
		setProps(shape, new Map(FILL_KIND_PROPS.map((id) => [id, undefined])));
		if (old) forgetPicture(session.editDocument(), old);
	}
	if (gradient !== undefined) {
		if (gradient.shape === 'circle' && !session.updateMirrors) refuse("A round gradient exists only in an OOXML copy, which needs ooxmlMirror: 'update'");
		writeGradient(shape, gradient);
		session.gradients.set(shape, gradient.shape ?? 'linear');
	}
	if (pattern !== undefined) writePattern(session, shape, pattern);
	if (picture !== undefined) writePictureFill(session, shape, picture.data, picture.tile === true);
	const props = new Map<number, number | undefined>();
	if (solid) props.set(PROP.fillType, 0);
	if (color !== undefined) props.set(PROP.fillColor, colorRef(color));
	if (backColor !== undefined) props.set(PROP.fillBackColor, colorRef(backColor));
	if (opacity !== undefined) props.set(PROP.fillOpacity, fixedOpacity(opacity));
	const on = visible === undefined ? (color ?? gradient ?? pattern ?? picture) === undefined ? undefined : true : visibility(visible);
	if (on !== undefined) props.set(PROP.fillFlags, withFlag(shape, PROP.fillFlags, FILL_ON, on));
	setProps(shape, props);
	// PowerPoint fades both colours of a pattern.
	if ((opacity !== undefined || pattern !== undefined) && getProp(shape, PROP.fillType) === 1) setProps(shape, new Map([[PROP.fillBackOpacity, getProp(shape, PROP.fillOpacity)]]));
}
function writeLineEnd(
	props: Map<number, number | undefined>,
	ids: readonly [number, number, number],
	change: PptLineEndChange | null,
): void {
	const next = change ?? { type: 'none' };
	known(next, ['type', 'width', 'length'], 'line end');
	([next.type, next.width, next.length] as const).forEach((value, i) => {
		if (value === undefined) return;
		const index = (i ? (ARROW_SIZES as readonly string[]) : ARROWS).indexOf(value);
		if (index < 0) refuse('Unknown arrowhead or arrowhead size');
		props.set(ids[i]!, index);
	});
}
export function writeLine(shape: PptNode, requested: PptLineChange): void {
	known(requested, ['visible', 'color', 'widthPoints', 'dash', 'opacity', 'start', 'end'], 'line');
	const { visible, color, widthPoints, dash, opacity, start, end } = requested;
	const props = new Map<number, number | undefined>();
	if (start !== undefined) writeLineEnd(props, LINE_ENDS.start, start);
	if (end !== undefined) writeLineEnd(props, LINE_ENDS.end, end);
	if (color !== undefined) props.set(PROP.lineColor, colorRef(color));
	if (opacity !== undefined) props.set(PROP.lineOpacity, fixedOpacity(opacity));
	if (widthPoints !== undefined) {
		if (typeof widthPoints !== 'number' || !(widthPoints >= 0 && widthPoints <= 1584))
			refuse('Line width must be 0 to 1584 points');
		props.set(PROP.lineWidth, Math.round(widthPoints * EMU_PER_POINT));
	}
	if (dash !== undefined) {
		const index = DASHES.indexOf(dash);
		if (index < 0) refuse('Unknown line dash');
		props.set(PROP.lineDash, index);
	}
	const on = visible === undefined ? (color === undefined ? undefined : true) : visibility(visible);
	if (on !== undefined) props.set(PROP.lineFlags, withFlag(shape, PROP.lineFlags, LINE_ON, on));
	setProps(shape, props);
}
