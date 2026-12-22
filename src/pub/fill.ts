/**
 * Fills of shapes and pages. Publisher stores preset patterns as numbered
 * bitmaps, unlike the images PowerPoint writes, and knows them again only so.
 *
 * @module pub/fill
 */

import { patternImage, type PptPatternName } from '../ppt/edit/fill-effects.js';
import { pictureEntries, replaceStoredPicture } from '../ppt/edit/pictures.js';
import { writeFill, type PptFillChange } from '../ppt/edit/shape-format.js';
import { getProp, PROP, setProps, setTextProp } from '../ppt/edit/shape-props.js';
import { dropUnusedPictures } from './edit-shapes.js';
import type { ArtNode } from './escher.js';
import { joinBytes, u16, u32, viewOf } from './fields.js';
import type { PubSession } from './session.js';

/** `fillBlipName` of [MS-ODRAW] 2.3.7.8. */
const PICTURE_NAME = 391;
/** Number and name of each preset as Publisher 16 writes them; some names are cut off. */
const PRESETS: Readonly<Record<PptPatternName, readonly [number, string]>> = {
	percent5: [196, ' 5%'], percent10: [204, ' 10%'], percent20: [212, ' 20%'], percent25: [220, ' 25%'], percent30: [228, ' 30%'],
	percent40: [236, ' 40%'], percent50: [197, ' 50%'], percent60: [205, ' 60%'], percent70: [213, ' 70%'], percent75: [221, ' 75%'],
	percent80: [229, ' 80%'], percent90: [237, ' 90%'], darkHorizontal: [239, ' Dark'], darkVertical: [231, ' Dark'],
	darkDownwardDiagonal: [214, ' Dark downward'], darkUpwardDiagonal: [222, ' Dark upward'], smallCheckerBoard: [219, 'Small checker board'],
	trellis: [234, 'Trellis'], lightHorizontal: [207, ' Light'], lightVertical: [199, ' light'], lightDownwardDiagonal: [198, ' Light downward'],
	lightUpwardDiagonal: [206, ' Light upward'], smallGrid: [203, 'Small grid'], dottedDiamond: [218, 'Dotted diamond grid'],
	wideDownwardDiagonal: [230, ' Wide downward'], wideUpwardDiagonal: [238, ' Wide upward'], dashedUpwardDiagonal: [208, ' Slashes'],
	dashedDownwardDiagonal: [200, ' Backslashes'], narrowVertical: [215, ' Narrow'], narrowHorizontal: [223, ' Narrow'],
	dashedVertical: [224, ' Alternating vertical lines'], dashedHorizontal: [216, ' Alternating horizontal lines'],
	largeConfetti: [240, 'Large confetti'], largeGrid: [211, 'Large grid'], horizontalBrick: [225, 'Horizontal brick'],
	largeCheckerBoard: [227, 'Large checker board'], smallConfetti: [232, 'Small confetti'], zigZag: [201, 'Zig zag'],
	solidDiamond: [243, 'Solid diamond grid'], diagonalBrick: [217, 'Diagonal brick'], outlinedDiamond: [235, 'Outlined diamond grid'],
	plaid: [241, 'Plaid'], sphere: [242, 'Sphere'], weave: [233, 'Weave'], dottedGrid: [210, 'Dotted grid'], divot: [202, 'Divot'],
	shingle: [226, 'Shingle'], wave: [209, 'Wave'],
};
/** The number is the `tag` of the picture ([MS-ODRAW] 2.2.29), behind the record header and the checksum. */
const TAG = 8 + 16;
const OFFSET = 28;
const IDAT = [0x49, 0x44, 0x41, 0x54];
/** The 8 rows of a preset; set bits show the foreground. */
function rowsOf(name: PptPatternName): number[] {
	const png = patternImage(name)!;
	const at = png.findIndex((_byte, i) => IDAT.every((code, k) => png[i + k] === code));
	// The image is stored without compression: seven bytes of headers, then a filter byte before each row.
	return Array.from({ length: 8 }, (_, row) => png[at + IDAT.length + 7 + row * 2 + 1]!);
}
/** Two colour bitmap of a preset. Publisher does not take other pictures for its own patterns. */
function patternBitmap(name: PptPatternName): Uint8Array {
	const [header, info, palette, perMetre] = [14, 40, 8, 2953];
	const start = header + info + palette;
	const rows = rowsOf(name).reverse().map((row) => u32(~row & 0xff));
	const size = start + rows.length * 4;
	return joinBytes([
		u16(0x4d42), u32(size), u32(0), u32(start),
		u32(info), u32(8), u32(8), u16(1), u16(1), u32(0), u32(rows.length * 4), u32(perMetre), u32(perMetre), u32(2), u32(2),
		u32(0xffffff), u32(0), ...rows,
	]);
}
export function setFill(session: PubSession, shape: ArtNode, change: PptFillChange): void {
	writeFill(session.store, shape, change);
	const { type, color, gradient, pattern, picture, backColor } = change;
	if (pattern !== undefined) {
		const [tag, name] = PRESETS[pattern as PptPatternName];
		const { store } = session;
		const index = getProp(shape, PROP.fillPicture)!;
		replaceStoredPicture(store, index, patternBitmap(pattern as PptPatternName));
		const pictures = new Uint8Array(store.pictures!);
		pictures[viewOf(pictureEntries(store.document)[index - 1]!.data!).getUint32(OFFSET, true) + TAG] = tag;
		store.pictures = pictures;
		// The picture that stood in for the bitmap goes again.
		dropUnusedPictures(session);
		setTextProp(shape, PICTURE_NAME, name);
	} else if (type ?? gradient ?? picture ?? (backColor === undefined ? color : undefined)) setProps(shape, new Map([[PICTURE_NAME, undefined]]));
}
