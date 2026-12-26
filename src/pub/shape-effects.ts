/**
 * Looks of a shape beside fill and line: border art, the look of a picture
 * and the distance of the text around it.
 *
 * @module pub/shape-effects
 */

import { colorRef, shapeColor } from '../ppt/edit/shape-colors.js';
import type { PptColor } from '../ppt/edit/text-format.js';
import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { objectType, PO } from './contents.js';
import { putObjects, setFields } from './edit-shapes.js';
import type { ArtNode } from './escher.js';
import { childrenOf, fieldOf, FT, longField, numberOf, structField, textField, textOf, trueField, withField, wordField, type PubField } from './fields.js';
import { shapeType } from './geometry.js';
import { refusePub } from './refusal.js';
import type { PubSession, ShapeRecord } from './session.js';
import { EMU, flagOf, isNumber, points, setPrimary, setTertiary, withFlags } from './shape-look.js';
import { SHAPE } from './shape-fields.js';


const ART_LIST = { count: 1, items: 2 } as const;
const ART_ITEM = { name: 3, widths: [4, 5, 6], parts: 7, partTypes: 8, pictureCount: 9, pictures: 0x0a } as const;
const PARTS = 8;
const PART_TYPE = 0x6c;
const DEFAULT_ART_WIDTH = 33 * EMU;
const OWN_COLORS = 0xffffffff;
const MAX_NAME = 64;
/** Kind of shape records that can have border art. */
const FRAMES = [1, 202];
export interface PubBorderArt {
	readonly name: string;
	readonly widthPoints: number;
	/** One colour for the whole border; without it the art has its own colours. */
	readonly color?: PptColor;
}
export type PubBorderArtChange = Partial<PubBorderArt>;
const artList = (session: PubSession) => [...session.contents.objects.values()].find((object) => objectType(object) === PO.borderArt);
const artItems = (session: PubSession): readonly PubField[] => {
	const list = artList(session);
	return list?.fields ? childrenOf(list.fields, ART_LIST.items) : [];
};
/** Border art stored in the publication, by the order that shapes refer to. */
export const borderArtNames = (session: PubSession): string[] => artItems(session).map((item) => textOf(item.fields, ART_ITEM.name) ?? '');
export function readBorderArt(session: PubSession, found: ShapeRecord, scheme: readonly string[]): PubBorderArt | undefined {
	const index = numberOf(session.fields(found.handle), SHAPE.borderArt);
	const name = index === undefined ? undefined : borderArtNames(session)[index];
	if (name === undefined) return undefined;
	const back = getProp(found.shape, 450);
	const color = back === undefined || back === OWN_COLORS ? undefined : shapeColor(back, '000000', scheme);
	return Object.freeze({ name, widthPoints: points(getProp(found.shape, PROP.lineWidth) ?? DEFAULT_ART_WIDTH), ...(color ? { color: Object.freeze(color) } : {}) });
}
export function setBorderArt(session: PubSession, found: ShapeRecord, change: PubBorderArtChange | null): void {
	const { handle, shape } = found;
	const old = numberOf(session.fields(handle), SHAPE.borderArt);
	if (change === null) {
		if (old === undefined) return;
		setFields(session, handle, (fields) => withField(fields, SHAPE.borderArt, undefined));
		setProps(shape, new Map([[448, 0x08000000], [450, 0x08000007], [PROP.lineWidth, 0x6338], [PROP.lineFlags, 0x80000]]));
		setTertiary(shape, new Map([[383, undefined], [PROP.lineFlags, 0x400000]]));
		return;
	}
	if (typeof change !== 'object') refusePub('A border art change must be an object or null');
	if (objectType(session.object(handle)) !== PO.shape || !FRAMES.includes(shapeType(shape)) || fieldOf(session.fields(handle), SHAPE.ole)) refusePub('Only rectangles, text boxes and pictures can have border art');
	const { name, widthPoints, color } = change;
	const index = name === undefined ? old : borderArtNames(session).indexOf(name);
	if (index === undefined) refusePub('Border art needs a name');
	if (index < 0) refusePub('The publication has no border art with this name; add it first');
	if (widthPoints !== undefined && !isNumber(widthPoints, 1, 250)) refusePub('Border art is 1 to 250 points wide');
	const props = new Map<number, number | undefined>([[PROP.lineFlags, 0x80008], [448, 0xffffff]]);
	if (index !== old) {
		props.set(PROP.lineWidth, numberOf(artItems(session)[index]!.fields, ART_ITEM.widths[0]) ?? DEFAULT_ART_WIDTH);
		if (old === undefined) props.set(450, OWN_COLORS);
	}
	if (widthPoints !== undefined) props.set(PROP.lineWidth, Math.round(widthPoints * EMU));
	if (color !== undefined) props.set(450, colorRef(color));
	setFields(session, handle, (fields) => withField(withField(fields, SHAPE.placed, trueField(SHAPE.placed)), SHAPE.borderArt, wordField(SHAPE.borderArt, index)));
	setProps(shape, props);
	setTertiary(shape, new Map([[383, 0x2000000], [PROP.lineFlags, 0x600060]]));
}
const PLACEABLE = [0xd7, 0xcd, 0xc6, 0x9a];
const PLACEABLE_SIZE = 22;
const isMetafile = (data: Uint8Array): boolean => data.length > 18 && data[0] === 1 && data[1] === 0 && data[2] === 9 && data[3] === 0;
/** Add border art that repeats one picture along the sides and in the corners. */
export function addBorderArt(session: PubSession, name: string, picture: Uint8Array): void {
	if (typeof name !== 'string' || !name || name.length > MAX_NAME || /\p{Cc}/u.test(name)) refusePub(`Border art needs a name of at most ${MAX_NAME} characters`);
	if (borderArtNames(session).includes(name)) refusePub('The publication already has border art with this name');
	if (!(picture instanceof Uint8Array)) refusePub('Border art needs a WMF picture');
	const data = new Uint8Array(PLACEABLE.every((byte, i) => picture[i] === byte) ? picture.subarray(PLACEABLE_SIZE) : picture);
	if (!isMetafile(data)) refusePub('Border art needs a WMF picture');
	const list = artList(session);
	if (!list?.fields) refusePub('The publication has no list of border art');
	const item = structField(0, [
		textField(ART_ITEM.name, `${name}\0`),
		...ART_ITEM.widths.map((id) => longField(id, DEFAULT_ART_WIDTH)),
		longField(ART_ITEM.parts, PARTS),
		{ id: ART_ITEM.partTypes, type: FT.structs, fields: Array.from({ length: PARTS }, () => wordField(0, PART_TYPE)) },
		wordField(ART_ITEM.pictureCount, 1),
		{ id: ART_ITEM.pictures, type: FT.array, fields: [structField(0, [{ id: 1, type: FT.blob, data }])] },
	]);
	const items = [...artItems(session), item];
	const fields = withField(withField(list.fields, ART_LIST.count, longField(ART_LIST.count, items.length)), ART_LIST.items, { id: ART_LIST.items, type: FT.array, fields: items });
	putObjects(session, [{ handle: list.handle, entry: list.entry, fields }]);
}

const PICTURE = { transparent: 0x107, contrast: 0x108, brightness: 0x109, recolor: 0x11a, base: 0x11b, change: 0x11d, flags: 0x13f } as const;
/** In the third table, as is the colour. */
const KEEP_BLACK = 0x40;

const MODES = { automatic: 0, grayscale: 4, blackAndWhite: 6 } as const;
const MODE_BITS = 6;
export interface PubPictureFormat {
	/** 0 to 1; 0.5 leaves the picture as it is. */
	readonly brightness: number;
	readonly contrast: number;
	readonly colorMode: keyof typeof MODES;
	/** Colour that is not painted. */
	readonly transparentColor?: PptColor;
	/** The picture in shades of one colour. */
	readonly recolor?: PubRecolor;
}
export interface PubRecolor {
	readonly color: PptColor;
	/** Black stays black instead of taking the colour. */
	readonly keepBlack: boolean;
}
export type PubPictureFormatChange = Partial<Omit<PubPictureFormat, 'transparentColor' | 'recolor'>> & {
	readonly transparentColor?: PptColor | null;
	readonly recolor?: { readonly color?: PptColor; readonly keepBlack?: boolean } | null;
};
function readRecolor(shape: ArtNode, scheme: readonly string[]): PubRecolor | undefined {
	const stored = getProp(shape, PICTURE.recolor);
	if (stored === undefined || stored === OWN_COLORS) return undefined;
	const color = shapeColor(stored, '000000', scheme);
	return color && Object.freeze({ color: Object.freeze(color), keepBlack: flagOf(shape, PICTURE.flags, KEEP_BLACK) });
}
function setRecolor(shape: ArtNode, change: NonNullable<PubPictureFormatChange['recolor']> | null): void {
	if (change === null) return setTertiary(shape, new Map([[PICTURE.recolor, undefined], [PICTURE.base, undefined], [PICTURE.change, undefined], [PICTURE.flags, withFlags(shape, 'third', PICTURE.flags, KEEP_BLACK, 0)]]));
	if (typeof change !== 'object') refusePub('A recolouring must be an object or null');
	const { color, keepBlack } = change;
	if (color === undefined && getProp(shape, PICTURE.recolor) === undefined) refusePub('Recolouring needs a colour');
	if (keepBlack !== undefined && typeof keepBlack !== 'boolean') refusePub('keepBlack must be true or false');
	const props = new Map<number, number | undefined>();
	if (color !== undefined) props.set(PICTURE.recolor, colorRef(color)).set(PICTURE.base, undefined).set(PICTURE.change, undefined);
	props.set(PICTURE.flags, withFlags(shape, 'third', PICTURE.flags, KEEP_BLACK, (keepBlack ?? flagOf(shape, PICTURE.flags, KEEP_BLACK)) ? KEEP_BLACK : 0));
	setTertiary(shape, props);
}
const share = (value: number): number => Math.min(1, Math.max(0, Math.round(value * 10000) / 10000));
export function readPictureFormat(shape: ArtNode, scheme: readonly string[]): PubPictureFormat {
	const contrast = (getProp(shape, PICTURE.contrast) ?? 65536) / 65536;
	const brightness = ((getProp(shape, PICTURE.brightness) ?? 0) | 0) / 65536;
	const transparent = getProp(shape, PICTURE.transparent);
	const color = transparent === undefined || transparent === OWN_COLORS ? undefined : shapeColor(transparent, '000000', undefined);
	const recolor = readRecolor(shape, scheme);
	return Object.freeze({
		brightness: share(brightness + 0.5),
		contrast: share(contrast <= 1 ? contrast / 2 : 1 - 1 / (2 * contrast)),
		colorMode: flagOf(shape, PICTURE.flags, 2) ? 'blackAndWhite' : flagOf(shape, PICTURE.flags, 4) ? 'grayscale' : 'automatic',
		...(color ? { transparentColor: Object.freeze(color) } : {}),
		...(recolor ? { recolor } : {}),
	});
}
export function setPictureFormat(shape: ArtNode, change: PubPictureFormatChange): void {
	if (typeof change !== 'object' || change === null) refusePub('A picture format change must be an object');
	const { brightness, contrast, colorMode, transparentColor, recolor } = change;
	const props = new Map<number, number | undefined>();
	if (brightness !== undefined) {
		if (!isNumber(brightness, 0, 1)) refusePub('Brightness must be 0 to 1');
		props.set(PICTURE.brightness, Math.round((brightness - 0.5) * 65536) || undefined);
	}
	if (contrast !== undefined) {
		if (!isNumber(contrast, 0, 1)) refusePub('Contrast must be 0 to 1');
		const value = contrast <= 0.5 ? contrast * 2 * 65536 : contrast === 1 ? 0x7fffffff : Math.min(0x7fffffff, 65536 / (2 * (1 - contrast)));
		props.set(PICTURE.contrast, contrast === 0.5 ? undefined : Math.round(value));
	}
	if (colorMode !== undefined) {
		if (!Object.hasOwn(MODES, colorMode)) refusePub('Unknown colour mode');
		const bits = MODES[colorMode];
		setPrimary(shape, new Map([[PICTURE.flags, withFlags(shape, 'first', PICTURE.flags, MODE_BITS, bits)]]));
	}
	if (transparentColor !== undefined) {
		if (transparentColor !== null && transparentColor.scheme !== undefined) refusePub('A transparent colour is part of the picture and cannot be a scheme colour');
		props.set(PICTURE.transparent, transparentColor === null ? undefined : colorRef(transparentColor));
	}
	setProps(shape, props);
	if (recolor !== undefined) setRecolor(shape, recolor);
}

const DISTANCE = { left: 900, top: 901, right: 902, bottom: 903 } as const;
const DEFAULT_DISTANCE = { left: 114300, top: 0, right: 114300, bottom: 0 } as const;
const AUTO_DISTANCE = 36576;
const SIDES = ['left', 'top', 'right', 'bottom'] as const;
export type PubWrapDistances = Readonly<Record<(typeof SIDES)[number], number>>;
/** Distances are Publisher's own choice unless the shape says otherwise. */
export function readWrapDistances(session: PubSession, { handle, shape }: ShapeRecord): PubWrapDistances | 'automatic' {
	if (fieldOf(session.fields(handle), SHAPE.autoDistance)?.type !== FT.none) return 'automatic';
	return Object.freeze(Object.fromEntries(SIDES.map((side) => [side, points(getProp(shape, DISTANCE[side]) ?? DEFAULT_DISTANCE[side])]))) as PubWrapDistances;
}
export function setWrapDistances(session: PubSession, { handle, shape }: ShapeRecord, value: PubWrapDistances | 'automatic'): void {
	const own = value !== 'automatic';
	if (own && (typeof value !== 'object' || value === null || SIDES.some((side) => !isNumber(value[side], 0, 1584)))) refusePub('Wrap distances are automatic, or 0 to 1584 points on every side');
	setProps(shape, new Map(SIDES.map((side) => [DISTANCE[side], own ? Math.round(value[side] * EMU) : AUTO_DISTANCE])));
	setFields(session, handle, (fields) => withField(fields, SHAPE.autoDistance, own ? { id: SHAPE.autoDistance, type: FT.none, data: new Uint8Array() } : undefined));
}
