/**
 * 3-D of a shape: depth and its colour, the direction it is seen from, light,
 * material, and the bevels and contour of newer versions. [MS-ODRAW] 2.3.15 and
 * 2.3.16 describe the older part; the third property table holds the rest.
 *
 * @module pub/shape-3d
 */

import { colorRef } from '../ppt/edit/shape-colors.js';
import type { PptColor } from '../ppt/edit/text-format.js';
import type { ArtNode } from './escher.js';
import { refusePub } from './refusal.js';
import { checkChange, checked, colorOf, EMU, FIXED, flagOf, points, propOf, setPrimary, setTertiary, withFlags, type Changes } from './shape-look.js';

const P = {
	specular: 0x280, diffuse: 0x281, depth: 0x285, color: 0x287, flags: 0x2bf, turnY: 0x2c0, turnX: 0x2c1, render: 0x2c9,
	viewX: 0x2cb, viewY: 0x2cc, originX: 0x2ce, originY: 0x2cf, skewAngle: 0x2d0, skewAmount: 0x2d1,
	ambient: 0x2d2, keyX: 0x2d3, keyY: 0x2d4, keyStrength: 0x2d6, fillX: 0x2d7, fillY: 0x2d8, fillStrength: 0x2da, styleFlags: 0x2ff,
} as const;
/** In the third table. */
const T = {
	contourWidth: 0x28e, contourColor: 0x28f, bottomInset: 0x295, bottomDepth: 0x296, bottomType: 0x297, topInset: 0x298, topDepth: 0x299, topType: 0x29a, fieldOfView: 0x2db,
} as const;
const FLAG = { color: 2, metal: 4, on: 8 } as const;
const STYLE = { harsh: 1, bright: 2, parallel: 4 } as const;
const WIREFRAME = 1;
const DEFAULT_DEPTH = 457200;
const DEFAULT_VIEW_ANGLE = 45;

/** Places around the shape; the numbers are the signs of x and y. */
const PLACES = {
	bottomRight: [1, 1], bottom: [0, 1], bottomLeft: [-1, 1], right: [1, 0], none: [0, 0], left: [-1, 0], topRight: [1, -1], top: [0, -1], topLeft: [-1, -1],
} as const;
export type Pub3dDirection = keyof typeof PLACES;
/** Angle of the depth of a parallel view. */
const ANGLES: Readonly<Record<Pub3dDirection, number>> = { bottomRight: 135, bottom: 90, bottomLeft: 45, right: 180, none: 0, left: -360, topRight: -135, top: -90, topLeft: -45 };
const DEFAULT_ANGLE = -135;
const VIEW = 1250000;
const ORIGIN = 0x8000;
const LIGHT = 50000;
const places = Object.keys(PLACES) as Pub3dDirection[];

/** Bevels by their number. A file that states none means `angle`, with a size of its own. */
const BEVELS = ['none', 'relaxedInset', 'circle', 'slope', 'cross', 'angle', 'softRound', 'convex', 'coolSlant', 'divot', 'riblet', 'hardEdge', 'artDeco'] as const;
export type PubBevelType = (typeof BEVELS)[number];
const DEFAULT_BEVEL = 5;
const DEFAULT_BEVEL_SIZE = 13500;
const SOFTNESS = {
	dim: [4000, 52000, 14000, STYLE.harsh | STYLE.bright],
	normal: [10000, 44000, 24000, STYLE.bright],
	bright: [undefined, undefined, undefined, STYLE.bright],
} as const;
const DEFAULT_LIGHT = [20000, 38000, 38000] as const;
export type Pub3dLight = keyof typeof SOFTNESS;
const MATERIALS = { matte: [undefined, undefined], plastic: [80000, undefined], metal: [80000, 43712], wireframe: [undefined, undefined] } as const;
export type Pub3dMaterial = keyof typeof MATERIALS;

export interface PubBevel {
	readonly type: PubBevelType;
	readonly heightPoints: number;
	/** How far it reaches into the face. */
	readonly widthPoints: number;
}
export interface Pub3d {
	readonly depthPoints: number;
	/** Colour of the sides; missing when they follow the fill. */
	readonly color?: PptColor;
	/** Side the body goes to; undefined for a direction that is not in Publisher's menu. */
	readonly direction?: Pub3dDirection;
	/** Sides that run towards a point instead of side by side. */
	readonly perspective: boolean;
	/** Turn around the horizontal and the vertical axis, in degrees. */
	readonly rotationX: number;
	readonly rotationY: number;
	readonly material: Pub3dMaterial;
	/** Where the light comes from; undefined for a place that is not in Publisher's menu. */
	readonly lightDirection?: Pub3dDirection;
	readonly light?: Pub3dLight;
	readonly bevelTop: PubBevel;
	readonly bevelBottom: PubBevel;
	readonly contour: { readonly widthPoints: number; readonly color?: PptColor };
	/** Angle of a perspective view in degrees. */
	readonly fieldOfView: number;
}
export type Pub3dChange = Partial<Omit<Pub3d, 'color' | 'bevelTop' | 'bevelBottom' | 'contour'>> & {
	/** `null` lets the sides follow the fill again. */
	readonly color?: PptColor | null;
	readonly bevelTop?: Partial<PubBevel>;
	readonly bevelBottom?: Partial<PubBevel>;
	readonly contour?: { readonly widthPoints?: number; readonly color?: PptColor };
};
const KEYS = ['depthPoints', 'color', 'direction', 'perspective', 'rotationX', 'rotationY', 'material', 'lightDirection', 'light', 'bevelTop', 'bevelBottom', 'contour', 'fieldOfView'];
const SIDES = { bevelTop: [T.topType, T.topDepth, T.topInset], bevelBottom: [T.bottomType, T.bottomDepth, T.bottomInset] } as const;

const sign = (value: number): number => Math.sign(value | 0);
const placeOf = (x: number, y: number): Pub3dDirection | undefined => places.find((name) => PLACES[name][0] === sign(x) && PLACES[name][1] === sign(y));
const angleOf = (value: number): number => Math.round(((value | 0) / FIXED) * 1000) / 1000;

function readBevel(shape: ArtNode, side: keyof typeof SIDES): PubBevel {
	const [type, depth, inset] = SIDES[side];
	return Object.freeze({
		type: BEVELS[propOf(shape, type, DEFAULT_BEVEL)] ?? 'angle',
		heightPoints: points(propOf(shape, depth, DEFAULT_BEVEL_SIZE)),
		widthPoints: points(propOf(shape, inset, DEFAULT_BEVEL_SIZE)),
	});
}
function readLight(shape: ArtNode): Pub3dLight | undefined {
	const stored = [P.ambient, P.keyStrength, P.fillStrength].map((id, i) => propOf(shape, id, DEFAULT_LIGHT[i]!));
	return (Object.keys(SOFTNESS) as Pub3dLight[]).find((name) => stored.every((value, i) => value === (SOFTNESS[name][i] ?? DEFAULT_LIGHT[i])));
}
function readMaterial(shape: ArtNode): Pub3dMaterial {
	if (propOf(shape, P.render, 0) === WIREFRAME) return 'wireframe';
	if (flagOf(shape, P.flags, FLAG.metal)) return 'metal';
	return propOf(shape, P.specular, 0) ? 'plastic' : 'matte';
}
export function read3d(shape: ArtNode, scheme: readonly string[]): Pub3d | undefined {
	if (!flagOf(shape, P.flags, FLAG.on)) return undefined;
	const direction = placeOf(propOf(shape, P.originX, ORIGIN), propOf(shape, P.originY, -ORIGIN));
	const lightDirection = placeOf(propOf(shape, P.keyX, LIGHT), propOf(shape, P.keyY, 0));
	const light = readLight(shape);
	return Object.freeze({
		depthPoints: points(propOf(shape, P.depth, DEFAULT_DEPTH)),
		...(flagOf(shape, P.flags, FLAG.color) ? colorOf(shape, P.color, 'FFFFFF', scheme) : {}),
		...(direction ? { direction } : {}),
		perspective: !flagOf(shape, P.styleFlags, STYLE.parallel, true),
		rotationX: angleOf(propOf(shape, P.turnX, 0)),
		rotationY: angleOf(propOf(shape, P.turnY, 0)),
		material: readMaterial(shape),
		...(lightDirection ? { lightDirection } : {}),
		...(light ? { light } : {}),
		bevelTop: readBevel(shape, 'bevelTop'),
		bevelBottom: readBevel(shape, 'bevelBottom'),
		contour: Object.freeze({ widthPoints: points(propOf(shape, T.contourWidth, 0)), ...colorOf(shape, T.contourColor, 'FFFFFF', scheme) }),
		fieldOfView: angleOf(propOf(shape, T.fieldOfView, DEFAULT_VIEW_ANGLE * FIXED)),
	});
}
function oneOf<T extends string>(value: T | undefined, list: Readonly<Record<string, unknown>>, what: string): T | undefined {
	if (value !== undefined && !Object.hasOwn(list, value)) refusePub(`Unknown ${what}`);
	return value;
}
/** A value that equals the default is left out, as Publisher does. */
const unless = (value: number, rest: number): number | undefined => (value === rest ? undefined : value);
function putBevel(values: Changes, side: keyof typeof SIDES, change: Partial<PubBevel>): void {
	checkChange(change, ['type', 'heightPoints', 'widthPoints'], 'A bevel');
	const [type, depth, inset] = SIDES[side];
	const height = checked(change.heightPoints, 0, 1584, 'The height of a bevel');
	const width = checked(change.widthPoints, 0, 1584, 'The width of a bevel');
	if (change.type !== undefined) {
		const number = BEVELS.indexOf(change.type);
		if (number < 0) refusePub('Unknown bevel');
		values.set(type, unless(number, DEFAULT_BEVEL));
	}
	if (height !== undefined) values.set(depth, Math.round(height * EMU));
	if (width !== undefined) values.set(inset, Math.round(width * EMU));
}
/** Properties of the older part that a new body starts without. */
const OLD = [P.specular, P.diffuse, P.depth, P.color, P.turnY, P.turnX, P.render, P.viewX, P.viewY, P.originX, P.originY, P.skewAngle, P.skewAmount, P.ambient, P.keyX, P.keyY, P.keyStrength, P.fillX, P.fillY, P.fillStrength, P.styleFlags];

export function set3d(shape: ArtNode, change: Pub3dChange | null): void {
	const flag = (bits: number, value: number): number => withFlags(shape, 'first', P.flags, bits, value);
	if (change === null) return setPrimary(shape, new Map([[P.flags, flag(FLAG.on, 0)]]));
	checkChange(change, KEYS, 'A 3-D change');
	const { color, contour, perspective } = change;
	const direction = oneOf(change.direction, PLACES, 'direction');
	const lightDirection = oneOf(change.lightDirection, PLACES, 'direction of the light');
	const light = oneOf(change.light, SOFTNESS, 'light');
	const material = oneOf(change.material, MATERIALS, 'material');
	const first: Changes = new Map();
	const third: Changes = new Map();
	if (!read3d(shape, [])) {
		for (const id of OLD) first.set(id, undefined);
		third.set(T.contourWidth, undefined).set(T.contourColor, undefined).set(T.fieldOfView, undefined);
		for (const side of ['bevelTop', 'bevelBottom'] as const) putBevel(third, side, { type: 'none', heightPoints: 0, widthPoints: 0 });
	}
	const depth = checked(change.depthPoints, 0, 9600, 'Depth');
	if (depth !== undefined) first.set(P.depth, unless(Math.round(depth * EMU), DEFAULT_DEPTH));
	if (direction !== undefined) {
		const [x, y] = PLACES[direction];
		first.set(P.viewX, unless(x * VIEW, VIEW)).set(P.viewY, unless(y * VIEW, -VIEW)).set(P.originX, unless(x * ORIGIN, ORIGIN)).set(P.originY, unless(y * ORIGIN, -ORIGIN));
		first.set(P.skewAngle, unless(ANGLES[direction], DEFAULT_ANGLE) === undefined ? undefined : ANGLES[direction] * FIXED).set(P.skewAmount, direction === 'none' ? 0 : undefined);
	}
	const turnX = checked(change.rotationX, -360, 360, 'A rotation');
	const turnY = checked(change.rotationY, -360, 360, 'A rotation');
	if (turnX !== undefined) first.set(P.turnX, unless(Math.round(turnX * FIXED), 0));
	if (turnY !== undefined) first.set(P.turnY, unless(Math.round(turnY * FIXED), 0));
	if (lightDirection !== undefined) {
		const [x, y] = PLACES[lightDirection];
		first.set(P.keyX, unless(x * LIGHT, LIGHT)).set(P.keyY, unless(y * LIGHT, 0));
		// A second light stands on the other side; for lights from the left or right it stays level.
		first.set(P.fillX, unless(-x * LIGHT || 0, -LIGHT)).set(P.fillY, unless(x ? 0 : -y * LIGHT || 0, 0));
	}
	let style = 0;
	let stated = 0;
	if (light !== undefined) {
		const [ambient, key, fill, bits] = SOFTNESS[light];
		first.set(P.ambient, ambient).set(P.keyStrength, key).set(P.fillStrength, fill);
		[style, stated] = [bits, STYLE.harsh | STYLE.bright];
	}
	if (perspective !== undefined) {
		if (typeof perspective !== 'boolean') refusePub('perspective must be true or false');
		[style, stated] = [style | (perspective ? 0 : STYLE.parallel), stated | STYLE.parallel];
	}
	if (stated) first.set(P.styleFlags, withFlags(shape, 'first', P.styleFlags, stated, style));
	let bits: number = FLAG.on;
	let mask: number = FLAG.on;
	if (material !== undefined) {
		const [specular, diffuse] = MATERIALS[material];
		first.set(P.specular, specular).set(P.diffuse, diffuse).set(P.render, material === 'wireframe' ? WIREFRAME : undefined);
		mask |= FLAG.metal;
		if (material === 'metal') bits |= FLAG.metal;
	}
	if (color !== undefined) {
		mask |= FLAG.color;
		if (color !== null) bits |= FLAG.color;
		first.set(P.color, color === null ? undefined : colorRef(color));
	}
	first.set(P.flags, flag(mask, bits));
	for (const side of ['bevelTop', 'bevelBottom'] as const) if (change[side] !== undefined) putBevel(third, side, change[side]);
	if (contour !== undefined) {
		checkChange(contour, ['widthPoints', 'color'], 'A contour');
		const width = checked(contour.widthPoints, 0, 1584, 'The width of a contour');
		if (width !== undefined) third.set(T.contourWidth, unless(Math.round(width * EMU), 0));
		if (contour.color !== undefined) third.set(T.contourColor, colorRef(contour.color));
	}
	const view = checked(change.fieldOfView, 0, 120, 'The field of view');
	if (view !== undefined) third.set(T.fieldOfView, unless(Math.round(view * FIXED), DEFAULT_VIEW_ANGLE * FIXED));
	setPrimary(shape, first);
	if (third.size) setTertiary(shape, third);
}
