/**
 * Gradients, patterns and pictures of chart areas. A `GelFrame` record keeps
 * them as the fill properties of a drawing object ([MS-ODRAW] 2.3.7).
 *
 * @module legacy-excel-chart-fill
 */

import { decodeStoreEntry } from './doc-blip.js';
import { readArtRecord } from './doc-officeart.js';
import { patternBits, readGradient } from './ppt/edit/fill-effects.js';
import { parseNodes, type PptNode } from './ppt/edit/record-node.js';
import { shapeColor } from './ppt/edit/shape-colors.js';
import { getComplexProp, getProp, PROP } from './ppt/edit/shape-props.js';

export interface XlsChartGradient {
	/** Clockwise degrees, 0 from left to right; missing when the gradient spreads from `center`. */
	angle?: number;
	/** Where the gradient starts, as fractions of the area. */
	center?: { x: number; y: number };
	/** `transparency` is 0 (solid) to 1; missing when 0. */
	stops: { position: number; rgb: string; transparency?: number }[];
}
export interface XlsChartFillPicture {
	/** The picture as a file. */
	data: Uint8Array;
	format: 'png' | 'jpeg' | 'bmp' | 'emf' | 'wmf' | 'pict' | 'tiff';
	/** Whether the picture is repeated at its own size rather than stretched. */
	tile: boolean;
}
export interface XlsChartFillDetails {
	/** `RRGGBB` of what lies behind a pattern. */
	backRgb?: string;
	/** 8 rows of 8 bits; set bits show `rgb`. */
	pattern?: number[];
	gradient?: XlsChartGradient;
	picture?: XlsChartFillPicture;
}

const FILL_BLIP = 390;
const PATTERN = 1;
const TEXTURE = 2;
const PICTURE = 3;
const MAX_PICTURE = 1 << 26;

/** What a chart fill has besides its kind and colour; `data` is that of a `GelFrame`, `type` its `msofillType`. */
export function fillDetails(data: Uint8Array, type: number): XlsChartFillDetails {
	try {
		const children = parseNodes(data, { records: 64 });
		if (!children) return {};
		const owner: PptNode = { version: 15, instance: 0, type: 0xf004, children };
		if (type > PICTURE) {
			const { angle, center, stops = [] } = readGradient([owner], type) ?? {};
			const colors = stops.flatMap(({ position, color }) => (color.rgb ? [{ position, rgb: color.rgb.toUpperCase() }] : []));
			if (colors.length < 2 || colors.length < stops.length) return {};
			const middle = center ?? (angle === undefined ? { x: 0.5, y: 0.5 } : undefined);
			return { gradient: { ...(middle ? { center: middle } : { angle: angle! }), stops: colors } };
		}
		const stored = getComplexProp(owner, FILL_BLIP);
		const record = stored && readArtRecord(stored, 0, stored.length);
		const file = record && decodeStoreEntry(stored, record, 1, undefined, { maxBlipBytes: MAX_PICTURE, maxTotalBlipBytes: MAX_PICTURE, used: 0 });
		if (type === PATTERN) {
			const pattern = file && patternBits(file.data);
			const back = shapeColor(getProp(owner, PROP.fillBackColor), 'FFFFFF', undefined)?.rgb;
			return { ...(pattern ? { pattern } : {}), ...(back ? { backRgb: back.toUpperCase() } : {}) };
		}
		return file && (type === TEXTURE || type === PICTURE) ? { picture: { data: file.data, format: file.format, tile: type === TEXTURE } } : {};
	} catch {
		// Damaged properties leave the plain colour.
		return {};
	}
}
