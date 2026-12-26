/**
 * The picture of its first page or slide that a program stored in an Office file.
 *
 * @module object-picture/thumbnail
 */

import { encodePicture } from '../ppt/edit/pictures.js';
import { readOleDocumentProperties } from '../ole-document-properties.js';
import { ByteWriter } from '../ppt/writer/byte-writer.js';
import { zipEntry } from '../utils/zip-entry.js';

const viewOf = (data: Uint8Array): DataView => new DataView(data.buffer, data.byteOffset, data.byteLength);

/** A Windows metafile with the header that states its size ([MS-WMF] 2.3.2.3). */
function placeable(data: Uint8Array): Uint8Array | undefined {
	if (data.length < 26) return undefined;
	const view = viewOf(data);
	// METAFILEPICT: the mapping mode and the size in hundredths of a millimetre.
	const [width, height] = [view.getInt16(2, true), view.getInt16(4, true)];
	if (view.getInt16(0, true) !== 8 || width <= 0 || height <= 0) return undefined;
	const head = new ByteWriter().u32(0x9ac6cdd7).u16(0).u16(0).u16(0).u16(width).u16(height).u16(2540).u32(0).toBytes();
	let sum = 0;
	for (let at = 0; at < 20; at += 2) sum ^= viewOf(head).getUint16(at, true);
	return new ByteWriter().bytes(head).u16(sum).bytes(data.subarray(8)).toBytes();
}
function bitmapWithHeader(data: Uint8Array): Uint8Array | undefined {
	if (data.length < 40) return undefined;
	const view = viewOf(data);
	const bits = view.getUint16(14, true);
	const colors = view.getUint32(32, true) || (bits <= 8 ? 2 ** bits : 0);
	const start = 14 + view.getUint32(0, true) + colors * 4;
	return start < data.length + 14 ? new ByteWriter().u16(0x4d42).u32(data.length + 14).u32(0).u32(start).bytes(data).toBytes() : undefined;
}

/** Picture stored in an Office file that a document can show, or undefined when it has none. */
export function storedThumbnail(file: Uint8Array): Uint8Array | undefined {
	try {
		let picture: Uint8Array | undefined;
		if (viewOf(file).getUint32(0) === 0x504b0304) picture = zipEntry(file, /^docProps\/thumbnail\.(jpe?g|png|emf|wmf)$/i);
		else {
			const { thumbnail } = readOleDocumentProperties(file).builtIn;
			// Clipboard formats: metafile, bitmap, enhanced metafile.
			if (thumbnail?.format === 3) picture = placeable(thumbnail.data);
			else if (thumbnail?.format === 8) picture = bitmapWithHeader(thumbnail.data);
			else if (thumbnail?.format === 14) picture = new Uint8Array(thumbnail.data);
		}
		if (!picture) return undefined;
		encodePicture(picture);
		return picture;
	} catch {
		// Without a usable picture the file is shown by an icon.
		return undefined;
	}
}
