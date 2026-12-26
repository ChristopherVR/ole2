/**
 * Inserts pictures, replaces their image and changes their looks: the shape in
 * the sheet's drawing, its `OBJ` and the image in the workbook's picture store.
 * The image can be a file that Excel loads, with or without a copy in the workbook.
 *
 * @module legacy-excel-picture-edit
 */
import type { ShapeTarget } from './legacy-excel-chart-grid.js';
import { art, objectId, type ArtNode, type DrawingShape } from './legacy-excel-drawing.js';
import {
	DrawingEdit,
	naturalSize,
	officeImage,
	objectRecord,
	parseImage,
	type XlsObjectInput,
} from './legacy-excel-object-edit.js';
import {
	BLACK_AND_WHITE,
	GRAYSCALE,
	isPicture,
	LINK,
	pictureIndex,
	PICTURE_OBJECT,
	PICTURE_PROPS,
} from './legacy-excel-object-read.js';
import { addShape, checkedFormat, colorValue, setLine, type XlsShapeLineInput } from './legacy-excel-shape-edit.js';
import { turnShape } from './legacy-excel-shape-frame.js';
import { ByteWriter, refuse } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { writeCrop } from './ppt/edit/shape-insert.js';
import { getProp, PROP, setProps, setTextProp } from './ppt/edit/shape-props.js';

/**
 * An image file, or a file or address that Excel loads the image from. `data` with a link is a copy
 * that is shown when the link cannot be followed.
 */
export type XlsImageSource = Uint8Array | { link: string; data?: Uint8Array };

/** How a picture is shown. Everything left out keeps its value. */
export interface XlsPictureLooks {
	/** Fractions of the image to cut off each side; negative values add space. */
	crop?: { left?: number; top?: number; right?: number; bottom?: number };
	/** Clockwise, in degrees. */
	rotation?: number;
	flipH?: boolean;
	flipV?: boolean;
	/** -1 (black) to 1 (white). */
	brightness?: number;
	/** -1 (grey) to 1 (only full colours). */
	contrast?: number;
	/** `automatic` shows the image's own colours; `watermark` also sets brightness and contrast. */
	colorMode?: 'automatic' | 'grayscale' | 'blackAndWhite' | 'watermark';
	/** `RRGGBB` colour to show as transparent; `null` shows all colours. */
	transparentColor?: string | null;
	/** Outline around the picture. */
	line?: XlsShapeLineInput;
}
export type XlsPictureInput = XlsObjectInput & XlsPictureLooks;

const LOOKS = ['crop', 'rotation', 'flipH', 'flipV', 'brightness', 'contrast', 'colorMode', 'transparentColor', 'line'] as const;
const WATERMARK = { brightness: 0.7, contrast: -0.7 };

function split(input: XlsPictureInput): { looks: XlsPictureLooks; place: XlsObjectInput } {
	const place: Record<string, unknown> = { ...input };
	const looks: Record<string, unknown> = {};
	for (const key of LOOKS) {
		if (input[key] !== undefined) looks[key] = input[key];
		delete place[key];
	}
	return { looks, place };
}

/** Point a shape at an image, a link or both. */
function setImage(edit: DrawingEdit, node: ArtNode, source: XlsImageSource): void {
	const file = source instanceof Uint8Array ? source : source.data;
	const link = source instanceof Uint8Array ? undefined : source.link;
	if (link !== undefined && (typeof link !== 'string' || !link || link.length > 2083 || link.includes('\u0000')))
		refuse('invalid-picture-link');
	if (!file && link === undefined) refuse('invalid-picture');
	const index = file && edit.group.addPicture(parseImage(officeImage(file)));
	art(() => {
		edit.drop(pictureIndex(node));
		const { index: at, link: name, linkFlags } = PICTURE_PROPS;
		setProps(node, new Map([[at, undefined], [name, undefined], [linkFlags, undefined]]));
		if (index) setProps(node, new Map([[at, index]]));
		if (link === undefined) return;
		setTextProp(node, name, link);
		const kind = /^[a-z][a-z\d+.-]+:\/\//i.test(link) ? LINK.url : LINK.file;
		setProps(node, new Map([[linkFlags, kind | LINK.linked | (file ? 0 : LINK.notSaved)]]));
	});
}

const inRange = (value: number): number =>
	typeof value === 'number' && value >= -1 && value <= 1 ? value : refuse('invalid-shape-format');

function setLooks(edit: DrawingEdit, shape: DrawingShape, looks: XlsPictureLooks): void {
	const { node } = shape;
	const { crop, colorMode, transparentColor, line, rotation, flipH, flipV } = looks;
	let { brightness, contrast } = looks;
	if (crop !== undefined) {
		if (typeof crop !== 'object' || crop === null) refuse('invalid-shape-format');
		const sides = Object.entries(crop).filter(([, value]) => value !== undefined);
		if (sides.some(([side]) => !['left', 'top', 'right', 'bottom'].includes(side))) refuse('invalid-shape-format');
		checkedFormat(() => writeCrop(node, Object.fromEntries(sides)));
	}
	const props = new Map<number, number | undefined>();
	if (colorMode !== undefined) {
		if (!['automatic', 'grayscale', 'blackAndWhite', 'watermark'].includes(colorMode)) refuse('invalid-shape-format');
		if (colorMode === 'watermark') {
			brightness ??= WATERMARK.brightness;
			contrast ??= WATERMARK.contrast;
		}
		const both = GRAYSCALE | BLACK_AND_WHITE;
		const on = colorMode === 'grayscale' ? GRAYSCALE : colorMode === 'blackAndWhite' ? BLACK_AND_WHITE : 0;
		const old = getProp(node, PICTURE_PROPS.flags) ?? 0;
		props.set(PICTURE_PROPS.flags, (old & ~both) | (both << 16) | on);
	}
	if (brightness !== undefined) props.set(PICTURE_PROPS.brightness, Math.round(inRange(brightness) * 0x8000) || undefined);
	if (contrast !== undefined) {
		const change = inRange(contrast);
		const gain = change <= 0 ? 1 + change : change === 1 ? 0x7fff : 1 / (1 - change);
		const value = Math.min(0x7fffffff, Math.round(gain * 0x10000));
		props.set(PICTURE_PROPS.contrast, value === 0x10000 ? undefined : value);
	}
	if (transparentColor !== undefined)
		props.set(PICTURE_PROPS.transparent, transparentColor === null ? undefined : colorValue({ rgb: transparentColor }));
	setProps(node, props);
	if (line !== undefined) setLine(node, line);
	turnShape(shape, { rotation, flipH, flipV }, edit.grid);
}

export function insertPicture(editor: XlsWorkbookEditor, target: ShapeTarget, source: XlsImageSource, input: XlsPictureInput): number {
	const edit = new DrawingEdit(editor, target);
	const { looks, place } = split(input);
	const image = source instanceof Uint8Array ? source : source?.data;
	const file = image && officeImage(image);
	if (!file && !(place.to || (place.width && place.height)) && !(source instanceof Uint8Array)) {
		if (typeof source?.link !== 'string') refuse('invalid-picture');
		refuse('linked-picture-needs-size');
	}
	const shape = addShape(edit, {
		type: 75,
		input: place,
		...(file ? { natural: naturalSize(parseImage(file), file) } : {}),
		label: 'Picture',
		// Keep the aspect ratio when resized; no fill; no line.
		props: [
			[PROP.protection, 0x00800080],
			[PROP.fillFlags, 0x00100000],
			[PROP.lineFlags, 0x00080000],
		],
		obj: (id) => objectRecord(PICTURE_OBJECT, id, new ByteWriter().u16(7).u16(2).u16(0xffff).u16(8).u16(2).u16(0)),
	});
	setImage(edit, shape.node, !file ? source : source instanceof Uint8Array ? file : { ...source, data: file });
	art(() => setLooks(edit, shape, looks));
	edit.finish();
	return objectId(shape.obj!);
}

function editPicture(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, apply: (edit: DrawingEdit, shape: DrawingShape) => void): void {
	const edit = new DrawingEdit(editor, target);
	const shape = edit.drawing.find(id);
	if (!shape || !isPicture(shape)) refuse('picture-not-found');
	apply(edit, shape);
	edit.finish();
}

/** Show another image in a picture, which keeps its position, size and labels but shows all of the image. */
export function replacePicture(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, source: XlsImageSource): void {
	editPicture(editor, target, id, (edit, { node }) => {
		setImage(edit, node, source);
		art(() => setProps(node, new Map([256, 257, 258, 259].map((item) => [item, undefined]))));
	});
}

export function adjustPicture(editor: XlsWorkbookEditor, target: ShapeTarget, id: number, looks: XlsPictureLooks): void {
	if (typeof looks !== 'object' || looks === null || Object.keys(looks).some((key) => !(LOOKS as readonly string[]).includes(key)))
		refuse('invalid-shape-format');
	editPicture(editor, target, id, (edit, shape) => art(() => setLooks(edit, shape, looks)));
}
