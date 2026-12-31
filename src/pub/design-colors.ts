/**
 * Colours of Design Gallery objects: of the scheme, of their own, or a part of a
 * scheme colour in white. The file also names what the last ones are mixed of, so
 * that Publisher changes them with the scheme.
 *
 * @module pub/design-colors
 */
import type { PptColor } from '../ppt/edit/text-format.js';
import type { DesignColor } from './design-layouts.js';
import { schemeOf, type PubSession } from './session.js';
import { setTertiary } from './shape-look.js';

/** Properties that tell which colour is mixed; the one two further tells how ([MS-ODRAW] 2.3.7.13 and following). */
const MIXED = { fill: 414, back: 418, line: 473 } as const;
const TO_WHITE = 0x100002f4;

const isMixed = (color: DesignColor | undefined): color is readonly [number, number] => typeof color === 'object';
export function inkOf(session: PubSession, color: DesignColor): PptColor {
	if (typeof color === 'number') return { scheme: color };
	if (typeof color === 'string') return { rgb: color };
	const [scheme, part] = color;
	const share = Math.round(part * 255) / 255;
	// Publisher counts from 0 to 256 here and drops the rest.
	const mixed = (pair: string): string => Math.min(255, Math.floor(((255 - (255 - Number.parseInt(pair, 16)) * share) * 256) / 255 + 1e-9)).toString(16).padStart(2, '0');
	return { rgb: (schemeOf(session)[scheme] ?? '000000').replace(/../gu, mixed).toUpperCase() };
}
/** Tell what the given colours of a shape are mixed of, or that they are not. */
export function linkMixed(session: PubSession, handle: number, colors: Partial<Record<keyof typeof MIXED, DesignColor | undefined>>): void {
	const changes = (Object.keys(colors) as (keyof typeof MIXED)[]).flatMap((key): [number, number | undefined][] => {
		const [color, id] = [colors[key], MIXED[key]];
		return isMixed(color) ? [[id, 0x08000000 | color[0]], [id + 2, TO_WHITE | (Math.round(color[1] * 255) << 16)]] : [[id, undefined], [id + 2, undefined]];
	});
	setTertiary(session.shape(handle).shape, new Map(changes));
}
