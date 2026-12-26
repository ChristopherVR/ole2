/**
 * Shadows ([MS-ODRAW] 2.3.13). Blur and inner shadows are newer than that
 * document; Publisher keeps them in the third property table.
 *
 * @module pub/shape-shadow
 */

import { colorRef } from '../ppt/edit/shape-colors.js';
import type { PptColor } from '../ppt/edit/text-format.js';
import type { ArtNode } from './escher.js';
import { refusePub } from './refusal.js';
import { checkChange, checked, colorOf, EMU, FIXED, flagOf, fraction, points, propOf, setPrimary, setTertiary, withFlags, type Changes } from './shape-look.js';

const P = {
	type: 0x200, color: 0x201, second: 0x202, opacity: 0x204, x: 0x205, y: 0x206, secondX: 0x207, secondY: 0x208, scaleX: 0x209, skewX: 0x20a, skewY: 0x20b,
	scaleY: 0x20c, perspectiveX: 0x20d, perspectiveY: 0x20e, weight: 0x20f, originX: 0x210, originY: 0x211, blur: 0x21c, flags: 0x23f,
} as const;
const ON = 2;
const OBSCURED = 1;
/** Only in the third table. */
const INNER = 4;
/** Publisher states that a shape with a shadow is flat, unless it has depth. */
const DEPTH = { flags: 0x2bf, on: 8 } as const;
const ALL = Array.from({ length: P.flags - P.type }, (_, i) => P.type + i);
const DEFAULT_OFFSET = 25400;
const TYPES = ['offset', 'double', 'skewed', 'skewed', 'skewed', 'embossed'] as const;
const NEW_TYPES: Readonly<Record<string, number>> = { offset: 0, double: 1, skewed: 2, embossed: 5, inner: 0 };
/** `perspectiveY` is stored as a fraction of this. */
const PERSPECTIVE = 256;

/** What is optional is left out where the shadow does not have it: no blur, the size of the shape, no lean. */
export interface PubShadow {
	readonly type: (typeof TYPES)[number] | 'inner';
	/** Missing when Publisher derives it from another colour. */
	readonly color?: PptColor;
	readonly opacity: number;
	readonly offsetX: number;
	readonly offsetY: number;
	readonly blurPoints?: number;
	/** Size compared with the shape; a negative height falls to the other side. */
	readonly scaleX?: number;
	readonly scaleY?: number;
	/** How far the shadow leans: sideways per unit of height, and down per unit of width. */
	readonly skewX?: number;
	readonly skewY?: number;
	/** Part of the size it narrows by towards the far side. */
	readonly perspectiveX?: number;
	readonly perspectiveY?: number;
	/** Point that scaling and leaning start from, as parts of the size from the centre: -0.5 to 0.5. */
	readonly originX?: number;
	readonly originY?: number;
	/** The shadow is also drawn where a shape without a fill lets it show through. */
	readonly hollow?: boolean;
	/** Second shadow of a double or embossed one. */
	readonly second?: { readonly color?: PptColor; readonly offsetX: number; readonly offsetY: number };
}
export type PubShadowChange = Partial<Omit<PubShadow, 'second'>> & {
	readonly second?: { readonly color?: PptColor; readonly offsetX?: number; readonly offsetY?: number };
	/**
	 * One of the 43 shadows of Publisher's menus, by the number that Office calls
	 * its shadow type: 1 to 20 are plain, 21 to 29 soft outer, 30 to 38 inner and
	 * 39 to 43 perspective ones. The other settings change what it starts from.
	 * The embossed ones, 17 and 18, also hide the line of the shape.
	 */
	readonly preset?: number;
};
const KEYS = ['type', 'color', 'opacity', 'offsetX', 'offsetY', 'blurPoints', 'scaleX', 'scaleY', 'skewX', 'skewY', 'perspectiveX', 'perspectiveY', 'originX', 'originY', 'hollow', 'second', 'preset'];

const stated = <K extends string, V>(key: K, value: V, rest: V): { readonly [key in K]?: V } => (value === rest ? {} : ({ [key]: value } as { readonly [key in K]: V }));
export function readShadow(shape: ArtNode, scheme: readonly string[]): PubShadow | undefined {
	const inner = flagOf(shape, P.flags, INNER);
	if (!inner && !flagOf(shape, P.flags, ON)) return undefined;
	const kind = propOf(shape, P.type, 0);
	const second = kind === NEW_TYPES['double'] || kind === NEW_TYPES['embossed'];
	const offset = (id: number, fallback: number): number => points(propOf(shape, id, fallback) | 0);
	const part = (id: number, fallback = 0): number => fraction(propOf(shape, id, fallback));
	return Object.freeze({
		type: inner ? 'inner' : (TYPES[kind] ?? 'offset'),
		...colorOf(shape, P.color, '808080', scheme),
		opacity: Math.min(1, part(P.opacity, FIXED)),
		offsetX: offset(P.x, DEFAULT_OFFSET),
		offsetY: offset(P.y, DEFAULT_OFFSET),
		...stated('blurPoints', offset(P.blur, 0), 0),
		...stated('scaleX', part(P.scaleX, FIXED), 1),
		...stated('scaleY', part(P.scaleY, FIXED), 1),
		...stated('skewX', part(P.skewX), 0),
		...stated('skewY', part(P.skewY), 0),
		...stated('perspectiveX', (propOf(shape, P.perspectiveX, 0) | 0) / PERSPECTIVE, 0),
		...stated('perspectiveY', (propOf(shape, P.perspectiveY, 0) | 0) / PERSPECTIVE, 0),
		...stated('originX', part(P.originX), 0),
		...stated('originY', part(P.originY), 0),
		...stated('hollow', flagOf(shape, P.flags, OBSCURED), false),
		...(second ? { second: Object.freeze({ ...colorOf(shape, P.second, 'CBCBCB', scheme), offsetX: offset(P.secondX, -DEFAULT_OFFSET), offsetY: offset(P.secondY, -DEFAULT_OFFSET) }) } : {}),
	});
}
/** Turn on a shadow with raw values, as the upgrade of old files needs it. */
export function writeShadow(shape: ArtNode, values: ReadonlyMap<number, number | undefined>, inner = false): void {
	const blur = values.get(P.blur);
	const first = new Map([...values].filter(([id]) => id !== P.blur));
	setPrimary(shape, new Map([...first, [P.flags, withFlags(shape, 'first', P.flags, ON, inner ? 0 : ON)], ...(flagOf(shape, DEPTH.flags, DEPTH.on) ? [] : [[DEPTH.flags, withFlags(shape, 'first', DEPTH.flags, DEPTH.on, 0)] as const])]));
	setTertiary(shape, new Map([...(values.has(P.blur) ? [[P.blur, blur] as const] : []), [P.flags, withFlags(shape, 'third', P.flags, INNER, inner ? INNER : 0)]]));
}
export const oldShadow: ReadonlyMap<number, number> = new Map([[P.color, 0x107f02f2], [P.x, 0xc670], [P.y, 0xc670]]);

const H = 0x8000;
/** Values of the presets in the order x, y; what is left out stays at its default. */
const preset = (x: number, y: number, rest: Readonly<Partial<Record<keyof typeof P, number>>> = {}): Changes =>
	new Map([[P.opacity, H], [P.x, x], [P.y, y], ...Object.entries(rest).map(([key, value]) => [P[key as keyof typeof P], value] as const)]);
const soft = (x: number, y: number, rest: Readonly<Partial<Record<keyof typeof P, number>>>): Changes => preset(x, y, { color: 0, opacity: 0x6666, blur: 0xc670, ...rest });
const inner = (x: number, y: number): Changes => preset(x, y, { color: 0, originX: -H, originY: -H, blur: 0xf80c });
const leaning = (x: number, y: number, rest: Readonly<Partial<Record<keyof typeof P, number>>>): Changes => preset(x, y, { color: 0, type: 2, opacity: 0x3333, blur: 0x129a8, ...rest });
const SIX = 0x129a8;
/** What Publisher 16 stores for each number. */
const PRESETS: readonly Changes[] = [
	preset(-SIX, -SIX), preset(SIX, -SIX),
	preset(0, 0, { type: 2, skewX: 0xddb4, scaleY: H, originY: H }), preset(0, 0, { type: 2, skewX: -0xddb4, scaleY: H, originY: H }),
	preset(-SIX, SIX), preset(SIX, SIX),
	preset(0, 0, { type: 2, skewX: 0xddb4, scaleY: -H, originY: H }), preset(0, 0, { type: 2, skewX: -0xddb4, scaleY: -H, originY: H }),
	preset(-SIX, -SIX, { type: 2, scaleX: 0xc000, scaleY: 0xc000, originX: -H, originY: -H }), preset(-SIX, -SIX, { type: 2, scaleX: 0x14000, scaleY: 0x14000, originX: H, originY: H }),
	preset(0, 0, { type: 2, skewX: 0x16a08, perspectiveY: -16, originX: -H, originY: H }), preset(0, 0, { type: 2, skewX: -0x16a08, perspectiveY: -16, originX: H, originY: H }),
	preset(-0x94d4, -0x94d4, { type: 1, second: 0x106603f3, secondX: -SIX, secondY: -SIX }), new Map([[P.x, undefined]]),
	preset(0, 0, { type: 2, skewX: 0x16a08, scaleY: -FIXED, perspectiveY: -16, originX: -H, originY: H }), preset(0, 0, { type: 2, skewX: -0x16a08, scaleY: -FIXED, perspectiveY: -16, originX: H, originY: H }),
	preset(0x319c, 0x319c, { type: 5, second: 0x106603f3, color: 0x109901f1, opacity: FIXED }), preset(-0x319c, -0x319c, { type: 5, second: 0x106603f3, color: 0x109901f1, opacity: FIXED }),
	preset(0, 0, { type: 2, scaleY: H, perspectiveY: -8, originY: H }), preset(0, 0, { type: 2, scaleY: -FIXED, originY: H }),
	soft(0x693d, 0x693d, { originX: -H, originY: -H }), soft(0, 0x94d4, { originY: -H }), soft(-0x693c, 0x693d, { originX: H, originY: -H }),
	soft(0x94d4, 0, { originX: -H }), soft(0, 0, { scaleX: 0x1051e, scaleY: 0x1051e, blur: 0xf80c }), soft(-0x94d3, 0, { originX: H }),
	soft(0x693d, -0x693c, { originX: -H, originY: H }), soft(0, -0x94d3, { originY: H }), soft(-0x693c, -0x693c, { originX: H, originY: H }),
	inner(-0x8c50, -0x8c50), inner(0, -0xc66f), inner(0x8c51, -0x8c50), inner(-0xc66f, 0),
	new Map([...inner(0, 0), [P.opacity, FIXED], [P.blur, 0x1be7c]]), inner(0xc670, 0), inner(-0x8c50, 0x8c51), inner(0, 0xc670), inner(0x8c51, 0x8c51),
	leaning(0, 0, { skewX: 0x5d2d, scaleY: 0x3ae1, originX: H, originY: H }), leaning(0, 0, { skewX: -0x5d2d, scaleY: 0x3ae1, originX: -H, originY: H }),
	leaning(0, 0x4d83c, { opacity: 0x2666, scaleX: 0xe666, scaleY: -0x30a3, originY: H, blur: 0x25350 }),
	leaning(-0x2313, 0x2314, { skewX: 0x3cb4, scaleY: -0x3ae1, originX: H, originY: H }), leaning(0x2314, 0x2314, { skewX: -0x3cb4, scaleY: -0x3ae1, originX: -H, originY: H }),
];
/** Embossed shadows come without a line; the colour change of pictures is part of what Publisher knows them by. */
const EMBOSSED: ReadonlySet<number> = new Set([17, 18]);
const PICTURE_COLOR = [0x10c, 0x103303f3] as const;
const LINE = { flags: 511, on: 8 } as const;
const FIRST_INNER = 30;
const LAST_INNER = 38;
const GREY = 0x00808080;
const TEXT_COLOR = 0x08000000;

export function setShadow(shape: ArtNode, change: PubShadowChange | null): void {
	if (change === null) {
		setPrimary(shape, new Map<number, number | undefined>([...ALL.filter((id) => id !== P.blur).map((id) => [id, undefined] as const), [P.color, 0x08000000], [P.flags, 0x20000]]));
		setTertiary(shape, new Map([[P.blur, undefined], [P.flags, 0x40000]]));
		return;
	}
	checkChange(change, KEYS, 'A shadow');
	const { type, color, hollow, second } = change;
	const values: Changes = new Map();
	const old = readShadow(shape, []);
	if (change.preset !== undefined && !(Number.isInteger(change.preset) && PRESETS[change.preset - 1])) refusePub(`A shadow preset is a number from 1 to ${PRESETS.length}`);
	if (!old || change.preset !== undefined) {
		for (const id of ALL) values.set(id, undefined);
		values.set(P.color, change.preset === undefined ? GREY : TEXT_COLOR);
	}
	if (change.preset !== undefined) for (const [id, value] of PRESETS[change.preset - 1]!) values.set(id, value);
	if (type !== undefined) {
		if (!Object.hasOwn(NEW_TYPES, type)) refusePub('Unknown kind of shadow');
		values.set(P.type, NEW_TYPES[type] || undefined);
	}
	if (color !== undefined) values.set(P.color, colorRef(color));
	const put = (id: number, value: number | undefined, factor: number, rest?: number): void => {
		if (value !== undefined) values.set(id, Math.round(value * factor) === rest ? undefined : Math.round(value * factor));
	};
	put(P.opacity, checked(change.opacity, 0, 1, 'Opacity'), FIXED, FIXED);
	put(P.x, checked(change.offsetX, -1584, 1584, 'A shadow offset'), EMU, DEFAULT_OFFSET);
	put(P.y, checked(change.offsetY, -1584, 1584, 'A shadow offset'), EMU, DEFAULT_OFFSET);
	put(P.blur, checked(change.blurPoints, 0, 1584, 'Blur'), EMU, 0);
	put(P.scaleX, checked(change.scaleX, -10, 10, 'The scale of a shadow'), FIXED, FIXED);
	put(P.scaleY, checked(change.scaleY, -10, 10, 'The scale of a shadow'), FIXED, FIXED);
	put(P.skewX, checked(change.skewX, -10, 10, 'The skew of a shadow'), FIXED, 0);
	put(P.skewY, checked(change.skewY, -10, 10, 'The skew of a shadow'), FIXED, 0);
	put(P.perspectiveX, checked(change.perspectiveX, -1, 1, 'The perspective of a shadow'), PERSPECTIVE, 0);
	put(P.perspectiveY, checked(change.perspectiveY, -1, 1, 'The perspective of a shadow'), PERSPECTIVE, 0);
	put(P.originX, checked(change.originX, -0.5, 0.5, 'The origin of a shadow'), FIXED, 0);
	put(P.originY, checked(change.originY, -0.5, 0.5, 'The origin of a shadow'), FIXED, 0);
	const isInner = type === undefined ? (change.preset === undefined ? old?.type === 'inner' : change.preset >= FIRST_INNER && change.preset <= LAST_INNER) : type === 'inner';
	if (second !== undefined) {
		checkChange(second, ['color', 'offsetX', 'offsetY'], 'The second shadow');
		const kind = values.has(P.type) ? values.get(P.type) : propOf(shape, P.type, 0);
		if (kind !== NEW_TYPES['double'] && kind !== NEW_TYPES['embossed']) refusePub('Only double and embossed shadows have a second shadow');
		if (second.color !== undefined) values.set(P.second, colorRef(second.color));
		put(P.secondX, checked(second.offsetX, -1584, 1584, 'A shadow offset'), EMU);
		put(P.secondY, checked(second.offsetY, -1584, 1584, 'A shadow offset'), EMU);
	}
	if (hollow !== undefined && typeof hollow !== 'boolean') refusePub('hollow must be true or false');
	writeShadow(shape, values, isInner);
	if (change.preset !== undefined && EMBOSSED.has(change.preset)) setPrimary(shape, new Map([PICTURE_COLOR, [LINE.flags, withFlags(shape, 'first', LINE.flags, LINE.on, 0)]]));
	if (hollow !== undefined) setPrimary(shape, new Map([[P.flags, withFlags(shape, 'first', P.flags, OBSCURED, hollow ? OBSCURED : 0)]]));
}
