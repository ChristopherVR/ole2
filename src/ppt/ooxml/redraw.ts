/**
 * Keeps the picture that stands in for a shape like the shape itself: after an
 * edit of the OOXML copy it is drawn again, and its frame follows, because
 * PowerPoint compares that frame with the one it expects for the copy and
 * stretches the shape by the difference.
 *
 * @module ppt/ooxml/redraw
 */

import { zlibCompress } from '../../utils/deflate.js';
import { encodePngParts } from '../../utils/png-encoder.js';
import type { PptPackage } from '../edit/persist-package.js';
import { addStoredPicture, packPictures, pictureReferences, replaceStoredPicture } from '../edit/pictures.js';
import { setBlip } from '../edit/fill-effects.js';
import { childOf, type PptNode } from '../edit/record-node.js';
import { EditSession } from '../edit/session.js';
import { getComplexProp, getProp, getTextProp, hasMirror, PROP } from '../edit/shape-props.js';
import { anchorForFrame, FSP, fspOf, groupSpace, placementOf, readAnchor, rotationOf, shapeFlags, shapeIdOf, shapesOf, writeAnchor, type FoundShape, type Rect } from '../edit/shape-tree.js';
import { OA } from '../record-types.js';
import { drawDiagram } from '../render/diagram-picture.js';
import { drawShape, pictureFrame, Undrawable, type PictureRequest, type PixelFrame } from '../render/shape-picture.js';
import { readTheme, type Theme } from '../render/theme.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { copyOf, guarded, isStandIn, PICTURE_FRAME, type ShapeCopy } from './shape-copy.js';
import { doubtOf, layOut } from './smart-art-layout.js';
import { drawingPart, drawnShapes, readSmartArt } from './smart-art.js';
import { definitionPart } from './smart-art-look.js';
import { attribute, child, writeXml } from './xml.js';

/** Asks for the picture of a shape that is not drawn here. */
export interface PptFallbackRequest {
	readonly name: string;
	/** The shape as DrawingML: p:sp, p:cxnSp, p:pic or p:graphicFrame. */
	readonly xml: string;
	/** The package with the shape and the parts it uses: a ZIP file. */
	readonly data: Uint8Array;
	/** Size in points of the frame that the picture fills, soft effects included. */
	readonly width: number;
	readonly height: number;
	/** Why this package cannot draw it. */
	readonly reason: string;
}
/** Returns an image file such as a PNG, or undefined to keep the old picture. */
export type PptFallbackPicture = (request: PptFallbackRequest) => Uint8Array | undefined;

const UNITS_PER_PIXEL = 576 / 150;
/** Parts of a shape that decide how it looks. */
const looks = ({ root }: ShapeCopy, text: boolean): string =>
	[child(root, 'p:spPr'), child(root, 'p:style'), child(root, 'p:blipFill'), text ? child(root, 'p:txBody') : undefined].map((item) => (item ? writeXml({ before: '', root: item, after: '' }) : '')).join();
const withoutPlace = (text: string): string => text.replace(/<a:off [^>]*>/, '');

/** Draw the stand-ins again whose copies changed. `before` holds the records as they were. */
export function redrawStandIns(session: EditSession, before: PptPackage, schemeOf: (persistId: number) => readonly string[] | undefined, fallback?: PptFallbackPicture): void {
	const past = new EditSession(before, false);
	let stored = false;
	for (const [persistId, node] of [...session.changes]) {
		if (!before.directory.has(persistId) || !node.children) continue;
		const standIns = drawn(node);
		if (!standIns.length) continue;
		const old = new Map([...shapesOf(past.read(persistId))].map((found) => [shapeIdOf(found.shape), found]));
		let theme: Theme | undefined;
		for (const found of standIns) {
			const was = old.get(shapeIdOf(found.shape));
			if (!was || !hasMirror(was.shape) || sameBytes(getComplexProp(was.shape, PROP.metroBlob), getComplexProp(found.shape, PROP.metroBlob))) continue;
			theme ??= readTheme(session, persistId, schemeOf(persistId));
			stored = guarded(() => (copyOf(found.shape)!.kind === 'smartArt' ? redrawDiagram : redraw)(session, was, found, theme!, fallback)) || stored;
		}
	}
	if (stored) packPictures(session);
}
function drawn(sheet: PptNode): FoundShape[] {
	try {
		return [...shapesOf(sheet)].filter(({ shape }) => {
			const copy = hasMirror(shape) ? copyOf(shape) : undefined;
			return copy?.kind === 'smartArt' || isStandIn(shape, copy);
		});
	} catch {
		// Objects without a drawing.
		return [];
	}
}
const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean => a?.length === b?.length && (a?.every((value, i) => value === b![i]) ?? true);

/** Whether a picture was stored. */
function redraw(session: EditSession, was: FoundShape, found: FoundShape, theme: Theme, fallback: PptFallbackPicture | undefined): boolean {
	const { shape, unit } = found;
	const [past, copy] = [copyOf(was.shape), copyOf(shape)!];
	const isGroup = (shapeFlags(shape) & FSP.group) !== 0;
	const image = isGroup ? unit.children!.find((node) => node.type === OA.SpContainer && fspOf(node).instance === PICTURE_FRAME) : shape;
	if (!past || !image || !isStandIn(was.shape, past)) return false;
	const [then, now] = [placementOf(was)?.frame, placementOf(found)?.frame];
	if (!then || !now) return false;
	const turned = rotationOf(shape) !== rotationOf(was.shape);
	if (!turned && withoutPlace(looks(past, !isGroup)) === withoutPlace(looks(copy, !isGroup))) return false;

	const request = (source: ShapeCopy, from: PptNode): PictureRequest => ({ shape: source.root, theme, turned: rotationOf(from), image: (id) => source.image(id) });
	const [expected, plan] = [attempt(() => pictureFrame(request(past, was.shape))), attempt(() => pictureFrame(request(copy, shape)))];
	let frame = now;
	let next: PixelFrame | string = plan;
	const resized = then.width !== now.width || then.height !== now.height;
	if (typeof expected !== 'string' && typeof plan !== 'string') {
		if (resized) next = fit(past, copy, then, now, expected, () => attempt(() => pictureFrame(request(copy, shape))));
		else if (!turned) frame = follow(now, expected, plan, rotationOf(shape));
	}
	if (frame !== now) place(found, image, now, frame);
	const result = typeof next === 'string' ? next : attempt(() => drawShape(request(copy, shape), isGroup));
	let file: Uint8Array | undefined;
	if (typeof result === 'string') {
		const name = getTextProp(shape, PROP.name) ?? '';
		file = fallback?.({ name, xml: writeXml({ before: '', root: copy.root, after: '' }), data: getComplexProp(shape, PROP.metroBlob)!.slice(), width: frame.width / 8, height: frame.height / 8, reason: result });
	} else {
		const { width, height } = result.canvas;
		const flags = shapeFlags(shape);
		file = pngOf(width, height, mirrored(result.canvas.toRgba(), width, (flags & FSP.flipH) !== 0, (flags & FSP.flipV) !== 0));
	}
	if (file) storePicture(session, image, file);
	if (file || frame !== now || resized) {
		if (typeof next !== 'string') copy.setPictureFrame({ x: next.x * UNITS_PER_PIXEL, y: next.y * UNITS_PER_PIXEL, width: next.width * UNITS_PER_PIXEL, height: next.height * UNITS_PER_PIXEL });
		// The checksums of the copy and of the picture itself cover both; a picture without one ends the copy.
		copy.store(shape, true);
		if (image !== shape) copyOf(image)?.store(image, true);
	}
	return file !== undefined;
}
/** The picture of SmartArt whose texts, look or size changed. It covers the frame that the shape has already. */
function redrawDiagram(session: EditSession, was: FoundShape, found: FoundShape, theme: Theme, fallback: PptFallbackPicture | undefined): boolean {
	const { shape } = found;
	const [past, copy] = [copyOf(was.shape), copyOf(shape)!];
	if (past?.kind !== 'smartArt' || fspOf(shape).instance !== PICTURE_FRAME) return false;
	const words = (source: ShapeCopy): string => JSON.stringify(readSmartArt(source).nodes);
	const look = (source: ShapeCopy): string => JSON.stringify({ ...readSmartArt(source), nodes: undefined });
	const kept = words(past) === words(copy);
	const [then, now] = [past.place, copy.place];
	const resized = then && now && (then.width !== now.width || then.height !== now.height) && layOut(copy, theme, true);
	if (kept && look(past) === look(copy) && !resized) return false;
	const frame = placementOf(found)?.frame;
	if (!frame) return false;
	// Where the drawing could not follow other colours, the old picture stays unless the caller has a new one.
	const same = kept && drawingText(past) === drawingText(copy);
	const name = getTextProp(shape, PROP.name) ?? '';
	const file = same ? askFor(name, copy, frame, fallback, 'SmartArt has other colours or another style') : diagramFile(name, copy, frame, theme, fallback);
	if (!file) return false;
	storePicture(session, shape, file);
	copy.store(shape, true);
	return true;
}
function drawingText(copy: ShapeCopy): string | undefined {
	const drawing = drawingPart(copy);
	return drawing && writeXml(drawing.xml);
}
const askFor = (name: string, copy: ShapeCopy, frame: Rect, fallback: PptFallbackPicture | undefined, reason: string): Uint8Array | undefined =>
	fallback?.({ name, xml: writeXml({ before: '', root: copy.root, after: '' }), data: copy.serialize(true), width: frame.width / 8, height: frame.height / 8, reason });
/** Picture of a graphic for programs that ignore the copy; undefined when it cannot be drawn and the caller has none. */
export function diagramFile(name: string, copy: ShapeCopy, frame: Rect, theme: Theme, fallback: PptFallbackPicture | undefined): Uint8Array | undefined {
	const [drawing, place] = [drawingPart(copy), copy.place];
	const sides = copy.pictureFrame ?? { left: 0, top: 0, right: 0, bottom: 0 };
	const [width, height] = [(place?.width ?? frame.width) / 8, (place?.height ?? frame.height) / 8];
	const area = { x: sides.left * width, y: sides.top * height, width: width * (1 + sides.right - sides.left), height: height * (1 + sides.bottom - sides.top) };
	const drawn = drawing ? attempt(() => drawDiagram(drawnShapes(drawing.xml), theme, area, (id) => copy.image(id, drawing.name))) : 'SmartArt has no drawing';
	const ask = (reason: string): Uint8Array | undefined => askFor(name, copy, frame, fallback, reason);
	if (typeof drawn === 'string') return ask(drawn);
	const reason = (fallback ? doubtOf(copy, theme) : undefined) ?? (drawn.exact && !isTurned(copy) ? undefined : 'SmartArt has looks that are not drawn here');
	return (reason === undefined ? undefined : ask(reason)) ?? drawn.file;
}
/** Whether the quick style shows the whole graphic from the side. */
function isTurned(copy: ShapeCopy): boolean {
	const camera = child(child(definitionPart(copy, 'style')?.root, 'dgm:scene3d'), 'a:camera');
	return camera !== undefined && attribute(camera, 'prst') !== 'orthographicFront';
}
/** The result, or why it cannot be had. */
function attempt<T>(work: () => T): T | string {
	try {
		return work();
	} catch (error) {
		if (error instanceof Undrawable) return error.message;
		throw error;
	}
}
/** Frame in units that leads from the old one like the expected ones do. */
function follow(then: Rect, expected: PixelFrame, plan: PixelFrame, angle: number): Rect {
	if (expected.x === plan.x && expected.y === plan.y && expected.width === plan.width && expected.height === plan.height) return then;
	const [sx, sy] = [then.width / expected.width, then.height / expected.height];
	const [width, height] = [plan.width * sx, plan.height * sy];
	const turn = (angle * Math.PI) / 180;
	const [dx, dy] = [(plan.x + plan.width / 2 - expected.x - expected.width / 2) * sx, (plan.y + plan.height / 2 - expected.y - expected.height / 2) * sy];
	return {
		x: then.x + then.width / 2 + dx * Math.cos(turn) - dy * Math.sin(turn) - width / 2,
		y: then.y + then.height / 2 + dx * Math.sin(turn) + dy * Math.cos(turn) - height / 2,
		width,
		height,
	};
}
/**
 * Give the shape of a copy the size at which its effects end at the frame that the
 * caller asked for: the soft effects around it keep their own size.
 */
function fit(past: ShapeCopy, copy: ShapeCopy, then: Rect, now: Rect, expected: PixelFrame, measure: () => PixelFrame | string): PixelFrame | string {
	const [old, scaled, plan] = [past.place, copy.place, measure()];
	if (!old || !scaled || typeof plan === 'string') return plan;
	// The frame grows evenly with the shape, twice as fast where it is reflected.
	const extent = (key: 'width' | 'height'): number => {
		const wanted = expected[key] * (now[key] / then[key]);
		const slope = (plan[key] - expected[key]) / (scaled[key] - old[key]);
		return then[key] && Number.isFinite(slope) && slope > 0 ? Math.max(1, old[key] + (wanted - expected[key]) / slope) : scaled[key];
	};
	const size = { width: extent('width'), height: extent('height') };
	copy.moveFrame(scaled, { ...scaled, ...size });
	const sized = measure();
	if (typeof sized === 'string') return sized;
	const place = { ...scaled, ...size };
	copy.moveFrame(place, { ...place, x: place.x + now.x - then.x + (expected.x - sized.x) * UNITS_PER_PIXEL, y: place.y + now.y - then.y + (expected.y - sized.y) * UNITS_PER_PIXEL });
	return measure();
}
/** Give a stand-in another frame; a text box in it stays where it is. */
function place(found: FoundShape, image: PptNode, now: Rect, frame: Rect): void {
	const { shape, groups } = found;
	const space = groupSpace(shape);
	const anchor = anchorForFrame(found, frame);
	if (image !== shape && space) {
		const [sx, sy] = [space.width / now.width, space.height / now.height];
		const [width, height] = [frame.width * sx, frame.height * sy];
		const next = { x: Math.round(space.x + (frame.x - now.x) * sx), y: Math.round(space.y + (frame.y - now.y) * sy), width: Math.round(width), height: Math.round(height) };
		const own = readAnchor(image);
		if (own) writeAnchor(image, { x: own.x + next.x - space.x, y: own.y + next.y - space.y, width: Math.max(0, own.width + next.width - space.width), height: Math.max(0, own.height + next.height - space.height) }, true);
		childOf(shape, OA.FSPGR)!.data = new ByteWriter().i32(next.x).i32(next.y).i32(next.x + next.width).i32(next.y + next.height).toBytes();
	}
	writeAnchor(shape, anchor, groups.length > 0);
}
function pngOf(width: number, height: number, pixels: Uint8Array): Uint8Array {
	const header = new Uint8Array(13);
	const view = new DataView(header.buffer);
	view.setUint32(0, width);
	view.setUint32(4, height);
	header.set([8, 6], 8);
	const stride = width * 4;
	const raw = new Uint8Array((stride + 1) * height);
	// Rows as differences from the one above pack best for areas of one colour.
	for (let y = 0; y < height; y++) {
		raw[y * (stride + 1)] = 2;
		for (let x = 0; x < stride; x++) raw[y * (stride + 1) + 1 + x] = pixels[y * stride + x]! - (y ? pixels[(y - 1) * stride + x]! : 0);
	}
	return encodePngParts(header, undefined, raw, { compress: zlibCompress });
}
function mirrored(pixels: Uint8Array, width: number, across: boolean, down: boolean): Uint8Array {
	if (!across && !down) return pixels;
	const height = pixels.length / 4 / width;
	const result = new Uint8Array(pixels.length);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const from = ((down ? height - 1 - y : y) * width + (across ? width - 1 - x : x)) * 4;
			result.set(pixels.subarray(from, from + 4), (y * width + x) * 4);
		}
	return result;
}
function storePicture(session: EditSession, image: PptNode, file: Uint8Array): void {
	const index = getProp(image, PROP.pictureIndex);
	if (index && pictureReferences(session.document, index) === 1) replaceStoredPicture(session, index, file);
	else setBlip(session, image, PROP.pictureIndex, addStoredPicture(session, file));
}
