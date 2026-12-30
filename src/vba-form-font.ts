/**
 * Fonts of a form as they are stored: text properties of [MS-OFORMS], or the
 * older font object of OLE (`StdFont`), which the common controls also use.
 *
 * @module vba-form-font
 */

import { readText, type TextState } from './ppt/edit/control-font.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { TEXT_FONT } from './vba-form-tree.js';
import { encodeVbaText } from './vba-codepage.js';

const STYLES = 0x0e;

/** Read a font with its class in front. */
export function readFormFont(stored: Uint8Array): TextState {
	const body = stored.subarray(16);
	if (stored[0] === TEXT_FONT[0]) return readText(body)?.state ?? {};
	const view = new DataView(body.buffer, body.byteOffset, body.byteLength);
	let name = '';
	for (const byte of body.subarray(11)) name += String.fromCharCode(byte);
	return { name, charset: body[1]!, effects: body[3]! & STYLES, weight: view.getUint16(4, true) || 400, height: Math.round(view.getUint32(6, true) / 500) };
}

/** The font object of OLE, without its class. */
export function writeStandardFont({ name = 'Tahoma', charset = 0, effects = 0, weight = 400, height = 165 }: TextState): Uint8Array {
	const face = encodeVbaText(name, 1252, true);
	return new ByteWriter().u8(1).u16(charset).u8(effects & STYLES).u16(weight).u32(height * 500).u8(face.length).bytes(face).toBytes();
}
