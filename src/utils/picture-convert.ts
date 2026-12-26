/**
 * Pictures in the formats that binary Office files hold. Office stores a GIF
 * or TIFF file as PNG when it saves such a document, and so does this module.
 * An SVG file becomes an enhanced metafile.
 *
 * @module utils/picture-convert
 */
import { convertSvgToEmf, isSvg } from '../svg-to-emf.js';
import { decodeGif, gifAnimation } from './gif-decoder.js';
import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import type { PngPartOptions } from './png-encoder.js';
import { encodeRasterPng } from './raster-image.js';
import { decodeTiff, isTiff } from './tiff-decoder.js';

export type OfficePictureFormat = 'png' | 'jpg' | 'bmp' | 'emf' | 'wmf';

export interface OfficePicture {
	readonly format: OfficePictureFormat;
	readonly bytes: Uint8Array;
}

const MAX_FILE = 256 * 1024 * 1024;

function formatOf(bytes: Uint8Array): OfficePictureFormat | undefined {
	const starts = (...values: number[]): boolean => values.every((value, i) => bytes[i] === value);
	if (starts(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)) return 'png';
	if (starts(0xff, 0xd8, 0xff)) return 'jpg';
	if (starts(0x42, 0x4d) && bytes.length > 54) return 'bmp';
	if (starts(0xd7, 0xcd, 0xc6, 0x9a) && bytes.length > 40) return 'wmf';
	if (starts(1, 0, 0, 0) && bytes.length >= 88 && [0x20, 0x45, 0x4d, 0x46].every((value, i) => bytes[40 + i] === value)) return 'emf';
	return undefined;
}

/**
 * Office keeps an animation next to its first frame: a note about the frame
 * and the whole GIF file, in private chunks of the PNG.
 */
function animationChunks(gif: Uint8Array): PngPartOptions['after'] {
	const first = gifAnimation(gif);
	if (!first) return [];
	const marker = new TextEncoder().encode('MSOFFICE9.0'), whole = new Uint8Array(marker.length + gif.length);
	whole.set(marker);
	whole.set(gif, marker.length);
	return [['gIFg', Uint8Array.of(first.disposal, first.waits ? 1 : 0, first.delay >>> 8, first.delay & 255)], ['msOG', whole]];
}

/**
 * A picture file that DOC, XLS, PPT, VSD and PUB can store. PNG, JPEG, BMP, EMF
 * and placeable WMF files are returned as they are. The first frame of a GIF
 * and the first page of a TIFF become PNG; an animated GIF stays complete in a
 * chunk of the PNG, where Office looks for it. An SVG file becomes EMF.
 * Undefined for other formats, and for files that are damaged, too large or use
 * an unsupported variant; with `explain`, an SVG file that cannot be converted
 * throws the reason instead.
 */
export function convertPictureForOffice(bytes: Uint8Array, { explain = false }: { readonly explain?: boolean } = {}): OfficePicture | undefined {
	if (!(bytes instanceof Uint8Array) || bytes.length > MAX_FILE) return undefined;
	const format = formatOf(bytes);
	if (format) return { format, bytes };
	if (isSvg(bytes)) {
		try {
			return { format: 'emf', bytes: convertSvgToEmf(bytes) };
		} catch (error) {
			if (explain || !(error instanceof UnsupportedOle2EditError)) throw error;
			return undefined;
		}
	}
	const image = isTiff(bytes) ? decodeTiff(bytes) : decodeGif(bytes);
	if (!image) return undefined;
	return 'jpeg' in image ? { format: 'jpg', bytes: image.jpeg } : { format: 'png', bytes: encodeRasterPng(image, isTiff(bytes) ? [] : animationChunks(bytes)) };
}
