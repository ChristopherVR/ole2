/**
 * Pictures a deck may name that a BLIP cannot hold as they are.
 *
 * @module ppt/writer/source-picture
 */
import { UnsupportedOle2EditError } from '../../ole2-document-error.js';
import { encodePicture } from '../edit/pictures.js';
import { convertPictureForOffice } from '../../utils/picture-convert.js';
import type { WPictureData } from './write-model.js';

/** The picture as it is stored: a GIF or TIFF becomes PNG (or the JPEG a TIFF holds), an SVG becomes EMF. */
export function storedPicture(picture: WPictureData): WPictureData {
	if (picture.extension !== 'gif' && picture.extension !== 'tif' && picture.extension !== 'svg') return picture;
	const converted = convertPictureForOffice(picture.bytes, { explain: true });
	if (picture.extension === 'svg' ? converted?.format !== 'emf' : converted?.format !== 'png' && converted?.format !== 'jpg')
		throw new UnsupportedOle2EditError(`unsupported-picture: the ${picture.extension.toUpperCase()} file is damaged or of a kind that cannot be converted`);
	return encodePicture(converted!.bytes);
}
