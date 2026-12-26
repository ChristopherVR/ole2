/**
 * OfficeArt records for DOC edits: property tables, picture blocks and image
 * files ([MS-ODRAW] 2.2.9, 2.2.32).
 *
 * @module doc-edit-art
 */
import { refuse } from './doc-edit-error.js';
import { concatBytes } from './doc-edit-prl.js';
import { ART } from './doc-officeart.js';
import type { ArtRecord } from './doc-officeart.js';
import { encodePicture } from './ppt/edit/pictures.js';
import { buildBlip, buildFbse, pictureUid } from './ppt/writer/blip-writer.js';
import { record } from './ppt/writer/byte-writer.js';
import type { WPictureData } from './ppt/writer/write-model.js';
import { imagePixelSize } from './doc-blip.js';
import { convertPictureForOffice } from './utils/picture-convert.js';

export { record };

/** Property id to a simple value, text (complex, UTF-16 with a NUL), a picture index, or `null` to remove it. */
export type ArtEdits = ReadonlyMap<number, number | string | { readonly blip: number } | null>;

interface ArtProperty {
	/** Id with its flag bits. */
	readonly opid: number;
	readonly value: number;
	readonly complex?: Uint8Array;
}

const utf16 = (text: string): Uint8Array => {
	const out = new Uint8Array(text.length * 2 + 2);
	for (let i = 0; i < text.length; i++) out.set([text.charCodeAt(i) & 255, text.charCodeAt(i) >>> 8], i * 2);
	return out;
};

function readProperties(bytes: Uint8Array, rec: ArtRecord): ArtProperty[] {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let extra = rec.body + rec.inst * 6;
	if (extra > rec.end) return refuse('invalid-drawing');
	return Array.from({ length: rec.inst }, (_, i) => {
		const opid = view.getUint16(rec.body + i * 6, true);
		const value = view.getUint32(rec.body + i * 6 + 2, true);
		if (!(opid & 0x8000)) return { opid, value };
		if (value > rec.end - extra) return refuse('invalid-drawing');
		extra += value;
		return { opid, value, complex: bytes.slice(extra - value, extra) };
	});
}

/** An OfficeArtFOPT (or `type`) with the properties of `old` and the edits applied, in id order. */
export function propertyTable(edits: ArtEdits, old?: { readonly bytes: Uint8Array; readonly rec: ArtRecord }, type: number = ART.fopt): Uint8Array {
	const kept = old ? readProperties(old.bytes, old.rec).filter((p) => !edits.has(p.opid & 0x3fff)) : [];
	for (const [id, value] of edits) {
		if (value === null) continue;
		if (typeof value === 'string') {
			const complex = utf16(value);
			kept.push({ opid: id | 0xc000, value: complex.length, complex });
		} else if (typeof value === 'object') kept.push({ opid: id | 0x4000, value: value.blip });
		else kept.push({ opid: id, value });
	}
	kept.sort((a, b) => (a.opid & 0x3fff) - (b.opid & 0x3fff));
	const table = new Uint8Array(kept.length * 6);
	const view = new DataView(table.buffer);
	kept.forEach((p, i) => {
		view.setUint16(i * 6, p.opid, true);
		view.setUint32(i * 6 + 2, p.value >>> 0, true);
	});
	return record(type, concatBytes([table, ...kept.flatMap((p) => (p.complex ? [p.complex] : []))]), kept.length, false, 3);
}

export interface PictureFile {
	readonly data: WPictureData;
	readonly uid: Uint8Array;
	/** Natural size in twips: 96 pixels per inch, or the size a metafile states. */
	readonly width: number;
	readonly height: number;
}

/** Recognise a PNG, JPEG, BMP, EMF or placeable WMF file, a GIF or TIFF file, which becomes a PNG as in Word, or an SVG file, which becomes an EMF. */
export function pictureFile(given: unknown): PictureFile {
	let data: WPictureData;
	const file = given instanceof Uint8Array ? convertPictureForOffice(given, { explain: true })?.bytes ?? given : given;
	try {
		data = encodePicture(file as Uint8Array);
	} catch {
		return refuse('unsupported-picture');
	}
	const uid = pictureUid(data);
	if (data.metafile) return { data, uid, width: Math.round(data.metafile.widthEmu / 635), height: Math.round(data.metafile.heightEmu / 635) };
	const size = data.extension === 'dib' ? imagePixelSize(file as Uint8Array, 'bmp') : imagePixelSize(data.bytes, data.extension === 'png' ? 'png' : 'jpeg');
	if (!size || !size[0] || !size[1]) return refuse('unsupported-picture');
	return { data, uid, width: size[0] * 15, height: size[1] * 15 };
}

/** A picture store entry with the picture inside it, as inline pictures have. */
export function embeddedEntry(file: PictureFile): Uint8Array {
	const blip = buildBlip(file.data, file.uid);
	const entry = buildFbse(file.data, file.uid, 0, blip.length);
	return record(ART.fbse, concatBytes([entry.subarray(8), blip]), entry[0]! >>> 4, false, 2);
}

/** Largest side of a picture or shape in twips (22 inches). */
export const MAX_SIDE = 31680;

/** Fit a natural size into the largest one Word accepts. */
export function fitSize(width: number, height: number): readonly [number, number] {
	const scale = Math.min(1, MAX_SIDE / Math.max(width, height, 1));
	return [Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale))];
}
