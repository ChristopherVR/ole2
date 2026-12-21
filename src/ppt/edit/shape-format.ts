/**
 * Fill and line formatting of a shape ([MS-ODRAW] 2.3.7 and 2.3.8), resolved
 * through its master shape and the presentation defaults.
 *
 * @module ppt/edit/shape-format
 */

import { OA, RT } from '../record-types.js';
import { childOf, type PptNode } from './record-node.js';
import { getProp, getProps, PROP, setProps } from './shape-props.js';
import { refuse } from './text-body.js';
import { checkColor, type PptColor } from './text-format.js';
import { rgbOf } from './text-styles.js';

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
}
/** Setting `color` or `type: 'solid'` replaces any other kind of fill. */
export interface PptFillChange {
	readonly visible?: boolean;
	readonly type?: 'solid';
	readonly color?: PptColor;
	readonly opacity?: number;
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
}
export type PptLineChange = { readonly [K in keyof PptLineFormat]?: PptLineFormat[K] };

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
const inherited = (chain: readonly PptNode[], id: number): number | undefined => {
	for (const owner of chain) {
		const value = getProp(owner, id);
		if (value !== undefined) return value;
	}
	return undefined;
};
/** A boolean only counts where its matching "use" bit is set. */
function flagOf(chain: readonly PptNode[], id: number, bit: number, fallback: boolean): boolean {
	for (const owner of chain)
		for (const value of getProps(owner, id)) if (value & (bit << 16)) return (value & bit) !== 0;
	return fallback;
}
function shapeColor(
	value: number | undefined,
	fallback: string,
	scheme: readonly string[] | undefined,
): PptColor | undefined {
	if (value === undefined) return { rgb: fallback };
	const flags = value >>> 24;
	if (flags & 0x08) {
		const index = value & 0xff;
		const rgb = scheme?.[index];
		return index > 7 ? undefined : rgb ? { scheme: index, rgb } : { scheme: index };
	}
	// System colours and colours computed from another property are not literal.
	return flags & 0x11 ? undefined : { rgb: rgbOf(value) };
}
const opacityOf = (value: number | undefined): number =>
	value === undefined ? 1 : Math.min(1, Math.round((value / 65536) * 10000) / 10000);

export function readFill(chain: readonly PptNode[], scheme?: readonly string[]): PptFillFormat {
	const type = inherited(chain, PROP.fillType) ?? 0;
	const color = shapeColor(inherited(chain, PROP.fillColor), 'FFFFFF', scheme);
	const kinds: readonly PptFillType[] = ['solid', 'pattern', 'texture', 'picture'];
	return Object.freeze({
		visible: flagOf(chain, PROP.fillFlags, FILL_ON, true),
		type: type === 9 ? 'background' : (kinds[type] ?? 'gradient'),
		...(color ? { color: Object.freeze(color) } : {}),
		opacity: opacityOf(inherited(chain, PROP.fillOpacity)),
	});
}
export function readLine(chain: readonly PptNode[], scheme?: readonly string[]): PptLineFormat {
	const color = shapeColor(inherited(chain, PROP.lineColor), '000000', scheme);
	const width = inherited(chain, PROP.lineWidth) ?? 9525;
	return Object.freeze({
		visible: flagOf(chain, PROP.lineFlags, LINE_ON, true),
		...(color ? { color: Object.freeze(color) } : {}),
		widthPoints: Math.round((width / EMU_PER_POINT) * 1000) / 1000,
		dash: DASHES[inherited(chain, PROP.lineDash) ?? 0] ?? 'solid',
		opacity: opacityOf(inherited(chain, PROP.lineOpacity)),
	});
}

function colorRef(color: PptColor): number {
	const { scheme, bgr } = checkColor(color);
	return scheme === undefined ? bgr : (0x08000000 | scheme) >>> 0;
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

export function writeFill(shape: PptNode, requested: PptFillChange): void {
	known(requested, ['visible', 'type', 'color', 'opacity'], 'fill');
	const { visible, type, color, opacity } = requested;
	const props = new Map<number, number | undefined>();
	if (type !== undefined && type !== 'solid') refuse('Only solid fills can be created');
	if (type !== undefined || color !== undefined) props.set(PROP.fillType, 0);
	if (color !== undefined) props.set(PROP.fillColor, colorRef(color));
	if (opacity !== undefined) props.set(PROP.fillOpacity, fixedOpacity(opacity));
	const on = visible === undefined ? (color === undefined ? undefined : true) : visibility(visible);
	if (on !== undefined) props.set(PROP.fillFlags, withFlag(shape, PROP.fillFlags, FILL_ON, on));
	setProps(shape, props);
}
export function writeLine(shape: PptNode, requested: PptLineChange): void {
	known(requested, ['visible', 'color', 'widthPoints', 'dash', 'opacity'], 'line');
	const { visible, color, widthPoints, dash, opacity } = requested;
	const props = new Map<number, number | undefined>();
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
