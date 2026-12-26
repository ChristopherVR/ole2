/**
 * Converts SVG pictures to enhanced metafiles, which every version of Office
 * stores and draws. Shapes, lines and text stay what they are.
 *
 * @module svg-to-emf
 */

import { UnsupportedOle2EditError } from './ole2-document-error.js';
import { EmfWriter } from './svg/emf-writer.js';
import { parseSvg } from './svg/document.js';
import { drawItems } from './svg/render.js';
import { Scene } from './svg/scene.js';
import { svgText } from './svg/sniff.js';

export { isSvg } from './svg/sniff.js';

export interface SvgConversionOptions {
	/** The file behind the address of a picture that is not part of the SVG file itself. PNG, JPEG, GIF and SVG are drawn. */
	readonly loadImage?: (address: string) => Uint8Array | undefined;
}

const MAX_FILE = 64 * 1024 * 1024, MAX_SIDE = 100_000;

/**
 * Draw an SVG document as an enhanced metafile (EMF) of the same size.
 * Throws {@link UnsupportedOle2EditError} with the reason for documents that
 * are damaged or use what a metafile cannot hold, such as filters.
 */
export function convertSvgToEmf(svg: Uint8Array | string, options: SvgConversionOptions = {}): Uint8Array {
	const refuse = (what: string): never => {
		throw new UnsupportedOle2EditError(`unsupported-picture: the SVG file has ${what}`);
	};
	if (svg.length > MAX_FILE) refuse('more than 64 MiB');
	const scene = new Scene(parseSvg(typeof svg === 'string' ? svg : svgText(svg), refuse), refuse, options.loadImage), [width, height] = scene.size();
	if (!(width > 0 && height > 0) || width > MAX_SIDE || height > MAX_SIDE) refuse('no size, or one above 100,000 pixels');
	const items = scene.draw();
	if (!items.length) refuse('nothing to draw');
	const writer = new EmfWriter(width, height, () => refuse('too many parts for a metafile'));
	drawItems(writer, items, refuse);
	return writer.toBytes();
}
