/**
 * Glow, soft edges and reflection. These are newer than [MS-ODRAW]; the
 * numbers were learned from shapes that Publisher 16 saved. All of them are in
 * the third property table.
 *
 * @module pub/shape-glow
 */

import { colorRef } from '../ppt/edit/shape-colors.js';
import type { PptColor } from '../ppt/edit/text-format.js';
import type { ArtNode } from './escher.js';
import { refusePub } from './refusal.js';
import { checkChange, checked, colorOf, EMU, FIXED, flagOf, fraction, isNumber, points, propOf, setTertiary, type Changes } from './shape-look.js';

const ON = 1;
const SHOWN = 0x10001;
const HIDDEN = 0x10000;
const SOFT = { radius: 0x800, flags: 0x83f } as const;
const GLOW = { color: 0x840, opacity: 0x842, radius: 0x843, flags: 0x87f } as const;
const REFLECTION = { blur: 0x880, start: 0x881, end: 0x883, size: 0x884, distance: 0x885, side: 0x88c, flags: 0x8bf } as const;
/** The reflection starts from the lower left corner. */
const BELOW = 6;
/** What Publisher shows for a glow that states no radius. */
const DEFAULT_RADIUS = 10;
const MAX_RADIUS = 1584;

export interface PubGlow {
	/** Missing when Publisher derives it from another colour. */
	readonly color?: PptColor;
	readonly opacity: number;
	readonly radiusPoints: number;
}
export type PubGlowChange = Partial<PubGlow>;
export function readGlow(shape: ArtNode, scheme: readonly string[]): PubGlow | undefined {
	if (!flagOf(shape, GLOW.flags, ON)) return undefined;
	return Object.freeze({
		...colorOf(shape, GLOW.color, 'FFFFFF', scheme),
		opacity: fraction(propOf(shape, GLOW.opacity, FIXED)),
		radiusPoints: points(propOf(shape, GLOW.radius, DEFAULT_RADIUS * EMU)),
	});
}
export function setGlow(shape: ArtNode, change: PubGlowChange | null): void {
	if (change === null) return setTertiary(shape, new Map([[GLOW.color, undefined], [GLOW.opacity, undefined], [GLOW.radius, undefined], [GLOW.flags, HIDDEN]]));
	checkChange(change, ['color', 'opacity', 'radiusPoints'], 'A glow');
	const { color } = change;
	const opacity = checked(change.opacity, 0, 1, 'Opacity');
	const values: Changes = new Map([[GLOW.flags, SHOWN]]);
	values.set(GLOW.radius, Math.round((checked(change.radiusPoints, 0, MAX_RADIUS, 'The radius of a glow') ?? readGlow(shape, [])?.radiusPoints ?? DEFAULT_RADIUS) * EMU));
	if (color !== undefined) values.set(GLOW.color, colorRef(color));
	if (opacity !== undefined) values.set(GLOW.opacity, opacity === 1 ? undefined : Math.round(opacity * FIXED));
	setTertiary(shape, values);
}

/** Width in points of the edge that fades out. */
export const readSoftEdge = (shape: ArtNode): number | undefined => (flagOf(shape, SOFT.flags, ON) ? points(propOf(shape, SOFT.radius, 0)) : undefined);
export function setSoftEdge(shape: ArtNode, value: number | undefined): void {
	if (value !== undefined && !isNumber(value, 0, MAX_RADIUS)) refusePub(`Soft edges are 0 to ${MAX_RADIUS} points wide`);
	setTertiary(shape, value === undefined ? new Map([[SOFT.radius, undefined], [SOFT.flags, HIDDEN]]) : new Map([[SOFT.radius, Math.round(value * EMU)], [SOFT.flags, SHOWN]]));
}

export interface PubReflection {
	/** Opacity where the reflection begins, at the shape. */
	readonly opacity: number;
	/** Opacity where it ends. */
	readonly endOpacity: number;
	/** Part of the shape that is reflected. */
	readonly size: number;
	readonly distancePoints: number;
	readonly blurPoints: number;
}
export type PubReflectionChange = Partial<PubReflection>;
export function readReflection(shape: ArtNode): PubReflection | undefined {
	if (!flagOf(shape, REFLECTION.flags, ON)) return undefined;
	return Object.freeze({
		opacity: fraction(propOf(shape, REFLECTION.start, FIXED)),
		endOpacity: fraction(propOf(shape, REFLECTION.end, 0)),
		size: fraction(propOf(shape, REFLECTION.size, FIXED)),
		distancePoints: points(propOf(shape, REFLECTION.distance, 0)),
		blurPoints: points(propOf(shape, REFLECTION.blur, 0)),
	});
}
/** The first reflection of Publisher's menu. */
const TIGHT: PubReflection = { opacity: 0.52, endOpacity: 0.003, size: 0.35, distancePoints: 0, blurPoints: 0.5 };
export function setReflection(shape: ArtNode, change: PubReflectionChange | null): void {
	if (change === null) return setTertiary(shape, new Map([...Array.from({ length: REFLECTION.flags - REFLECTION.blur }, (_, i) => [REFLECTION.blur + i, undefined] as const), [REFLECTION.flags, HIDDEN]]));
	checkChange(change, Object.keys(TIGHT), 'A reflection');
	const old = readReflection(shape);
	const values: Changes = new Map(old ? [] : [[REFLECTION.side, BELOW]]);
	const put = (id: number, key: keyof PubReflection, most: number, factor: number): void => {
		const value = checked(change[key], 0, most, `${key} of a reflection`) ?? (old ? undefined : TIGHT[key]);
		if (value !== undefined) values.set(id, Math.round(value * factor));
	};
	put(REFLECTION.start, 'opacity', 1, FIXED);
	put(REFLECTION.end, 'endOpacity', 1, FIXED);
	put(REFLECTION.size, 'size', 1, FIXED);
	put(REFLECTION.distance, 'distancePoints', MAX_RADIUS, EMU);
	put(REFLECTION.blur, 'blurPoints', MAX_RADIUS, EMU);
	setTertiary(shape, values.set(REFLECTION.flags, SHOWN));
}
