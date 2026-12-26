/** Pictures and embedded objects of versions 5 and 6 as version 11 stores them.
 *
 * All three keep the size, offset and formulas of a picture in the same record, and metafiles and
 * the pieces of an object in the same form. Later versions add a gamma value and the format of a
 * bitmap, which is always a device independent one before. */
import { dataView } from './vsd-chunks.js';
import { vsdPictureFormat } from './vsd-pictures.js';
import { VsdError } from './vsd-reader.js';

/** Offsets in an image record. */
const KIND = 36;
const OBJECT_FLAGS = 38;
const GAMMA = 40;
const FORMAT = 49;
const FLAG = 59;
const BITMAP = 1;
const OBJECT = 2;
const METAFILE = 4;
/** Versions up to 5 have metafiles of this kind too, which version 11 does not know. */
const OLD_METAFILE = 0;
/** An object of OLE 2 has the first flag, and one of the others: a link, an object that is stored in
 * the drawing, or a control. Visio 16 keeps all three in the same form. */
const OLE2 = 0x8000;
const OBJECT_KINDS = [1, 2, 8];
const PERCENT = 0x21;
const COMPOUND = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const EMF_SIGNATURE = [0x20, 0x45, 0x4d, 0x46];

/** Data of an object's list: its size in bytes and the number of its pieces. */
export const VSD_OBJECT_HEAD = { size: 8, count: 12, length: 28 };
/** Size of every piece of an object; the last one is filled up. */
export const VSD_OBJECT_PIECE = 8192;

const has = (data: Uint8Array, at: number, bytes: readonly number[]): boolean => bytes.every((byte, i) => data[at + i] === byte);

function isBitmap(data: Uint8Array): boolean {
	if (data.length < 40) return false;
	const view = dataView(data);
	return view.getUint32(0, true) === 40 && view.getUint16(12, true) === 1 && view.getInt32(4, true) > 0;
}

/** An enhanced metafile, or a Windows one without the header that files have. */
function isMetafile(data: Uint8Array): boolean {
	if (data.length < 18) return false;
	const view = dataView(data);
	if (view.getUint32(0, true) === 1 && data.length >= 88) return has(data, 40, EMF_SIGNATURE);
	return [1, 2].includes(view.getUint16(0, true)) && view.getUint16(2, true) === 9 && [0x100, 0x300].includes(view.getUint16(4, true));
}

function bitmapFormat(data: Uint8Array): number | undefined {
	if (isBitmap(data)) return 0;
	try {
		return vsdPictureFormat(data);
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
}

/** The image record of a picture for version 11; undefined for one that this does not know. */
export function upgradeVsdPicture(record: Uint8Array, picture: Uint8Array): Uint8Array | undefined {
	if (record.length <= FLAG) return undefined;
	const result = new Uint8Array(record);
	const view = dataView(result);
	const kind = view.getUint16(KIND, true);
	if (kind === METAFILE || kind === OLD_METAFILE) {
		if (!isMetafile(picture)) return undefined;
		view.setUint16(KIND, METAFILE, true);
		return result;
	}
	const format = kind === BITMAP ? bitmapFormat(picture) : undefined;
	if (format === undefined) return undefined;
	result.fill(0, GAMMA, FLAG);
	result[GAMMA] = PERCENT;
	view.setUint32(FORMAT, format, true);
	return result;
}

/** The image record of a shape that shows the picture of its master. */
export function upgradeVsdSharedImage(record: Uint8Array): Uint8Array {
	const result = new Uint8Array(record);
	const view = dataView(result);
	if (view.getUint16(KIND, true) === OLD_METAFILE) view.setUint16(KIND, METAFILE, true);
	return result;
}

/** Whether a shape without data of its own shows the picture or object of its master. */
export function isVsdForeign(record: Uint8Array): boolean {
	return record.length > FLAG && [OLD_METAFILE, BITMAP, OBJECT, METAFILE].includes(dataView(record).getUint16(KIND, true));
}

/** Pieces of an object, or undefined unless they are a whole compound file. */
export function vsdObjectPieces(record: Uint8Array, head: Uint8Array, pieces: readonly Uint8Array[]): { size: number; pieces: readonly Uint8Array[] } | undefined {
	if (record.length <= FLAG || head.length < VSD_OBJECT_HEAD.length) return undefined;
	const view = dataView(record);
	const flags = view.getUint16(OBJECT_FLAGS, true);
	if (view.getUint16(KIND, true) !== OBJECT || !(flags & OLE2) || !OBJECT_KINDS.includes(flags & 0xff)) return undefined;
	const size = dataView(head).getUint32(VSD_OBJECT_HEAD.size, true);
	const count = Math.ceil(size / VSD_OBJECT_PIECE);
	if (!size || pieces.length !== count || pieces.some((piece) => piece.length !== VSD_OBJECT_PIECE)) return undefined;
	return has(pieces[0]!, 0, COMPOUND) ? { size, pieces } : undefined;
}
