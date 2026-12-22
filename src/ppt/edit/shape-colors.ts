/**
 * Inherited shape properties and OfficeArtCOLORREF values ([MS-ODRAW] 2.2.2).
 *
 * @module ppt/edit/shape-colors
 */

import type { PptNode } from './record-node.js';
import { getProp } from './shape-props.js';
import { checkColor, type PptColor } from './text-format.js';
import { rgbOf } from './text-styles.js';

/** First value found in the shape, its master shape and the defaults. */
export function inheritedProp(chain: readonly PptNode[], id: number): number | undefined {
	for (const owner of chain) {
		const value = getProp(owner, id);
		if (value !== undefined) return value;
	}
	return undefined;
}
export function shapeColor(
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
export function colorRef(color: PptColor): number {
	const { scheme, bgr } = checkColor(color);
	return scheme === undefined ? bgr : (0x08000000 | scheme) >>> 0;
}
