/**
 * Colours of Design Gallery objects: of the scheme, of their own, or a part of a
 * scheme colour in white. The file also names what the last ones are mixed of, so
 * that Publisher changes them with the scheme.
 *
 * @module pub/design-colors
 */
import type { PptColor } from '../ppt/edit/text-format.js';
import type { DesignColor, DesignFont } from './design-types.js';
import type { ArtNode } from './escher.js';
import { schemeOf, type PubSession } from './session.js';
import { setTertiary } from './shape-look.js';
import type { MixedColor, PubCharacterChange } from './text-format.js';

/** Properties that tell which colour is mixed; the one two further tells how ([MS-ODRAW] 2.3.7.13 and following). */
const MIXED = { fill: 414, back: 418, line: 473 } as const;
const [TO_BLACK, TO_WHITE] = [0x100001f4, 0x100002f4];

type Mix = Exclude<DesignColor, number | string>;
const isMixed = (color: DesignColor | undefined): color is Mix => typeof color === 'object';
/** The scheme colour, and how much of it is in what. */
const mixOf = ([scheme, part, into]: Mix): readonly [number, number] => [0x08000000 | scheme, (into ? TO_BLACK : TO_WHITE) | (Math.round(part * 255) << 16)];
export function inkOf(session: PubSession, color: DesignColor): PptColor {
	if (typeof color === 'number') return { scheme: color };
	if (typeof color === 'string') return { rgb: color };
	const [scheme, part, into] = color;
	const end = into ? 0 : 255;
	const share = Math.round(part * 255) / 255;
	// Publisher counts from 0 to 256 here and drops the rest.
	const mixed = (pair: string): string => Math.min(255, Math.floor(((end - (end - Number.parseInt(pair, 16)) * share) * 256) / 255 + 1e-9)).toString(16).padStart(2, '0');
	return { rgb: (schemeOf(session)[scheme] ?? '000000').replace(/../gu, mixed).toUpperCase() };
}
/** Tell what the given colours of a shape are mixed of, or that they are not. */
export function linkMixed(shape: ArtNode, colors: Partial<Record<keyof typeof MIXED, DesignColor | undefined>>): void {
	const changes = (Object.keys(colors) as (keyof typeof MIXED)[]).flatMap((key): [number, number | undefined][] => {
		const [color, id] = [colors[key], MIXED[key]];
		const [from, how] = isMixed(color) ? mixOf(color) : [];
		return [[id, from], [id + 2, how]];
	});
	setTertiary(shape, new Map(changes));
}
/** Letters of a design as the text takes them. */
export function lettersOf(session: PubSession, { color, ...font }: DesignFont): PubCharacterChange {
	if (!color || !('mix' in color)) return { ...font, ...(color ? { color } : {}) };
	const mixed: MixedColor = { ...inkOf(session, color.mix), mix: mixOf(color.mix) } as MixedColor;
	return { ...font, color: mixed };
}
