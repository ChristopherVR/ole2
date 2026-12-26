/**
 * New shapes: presets, text boxes, pictures, lines and connectors.
 *
 * @module ppt/edit/shape-insert
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { connectionSites } from './connection-sites.js';
import { newShapeId } from './drawing-ids.js';
import { freeformSites, writePath, type PptOutlineCommand } from './geometry.js';
import { addStoredPicture } from './pictures.js';
import { atom, childOf, container, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getProp, PROP, setProps, setTextProp } from './shape-props.js';
import { presetType } from './shape-presets.js';
import { drawingOf, findShape, FSP, fspOf, patriarchOf, placementOf, shapeFlags, writeAnchor, type FoundShape, type Rect } from './shape-tree.js';
import { encodeText, refuse } from './text-body.js';

const PICTURE_FRAME = 75;
const TEXT_BOX = 202;
const FIXED = 65536;

export interface NewShape {
	type: number;
	flags?: number;
	bounds: Rect;
	/** Used as is, or followed by a number when it ends with a space. */
	name: string;
	props: ReadonlyArray<readonly [number, number | undefined]>;
}
/** Append a shape above the existing ones. The caller has the slide open for editing. */
export function insertShape(session: EditSession, sheetId: number, spec: NewShape): { id: number; shape: PptNode } {
	const sheet = session.edit(sheetId, 'Slide');
	const id = newShapeId(session.editDocument(), sheet);
	const fsp = new ByteWriter().u32(id).u32((spec.flags ?? 0) | FSP.hasAnchor | FSP.hasType).toBytes();
	const shape = container(OA.SpContainer, [atom(OA.FSP, fsp, spec.type, 2)]);
	setProps(shape, new Map(spec.props));
	setTextProp(shape, PROP.name, spec.name.endsWith(' ') ? `${spec.name}${id & 0x3ff}` : spec.name);
	writeAnchor(shape, spec.bounds, false);
	patriarchOf(sheet).children!.push(shape);
	return { id, shape };
}
export function addTextRecords(shape: PptNode, text: string): void {
	const wide = /[^\u0000-\u00ff]/u.test(text);
	shape.children!.push({
		...container(OA.ClientTextbox, [
			atom(RT.TextHeaderAtom, new ByteWriter().u32(4).toBytes()),
			...(text ? [atom(wide ? RT.TextCharsAtom : RT.TextBytesAtom, encodeText(text, wide))] : []),
		]),
		version: 0,
	});
}

export function addTextBox(session: EditSession, sheetId: number, bounds: Rect, text: string, name: string | undefined): number {
	const { id, shape } = insertShape(session, sheetId, {
		type: TEXT_BOX,
		bounds,
		name: name ?? 'TextBox ',
		props: [
			[PROP.fillFlags, 0x100000],
			[PROP.lineFlags, 0x80000],
		],
	});
	addTextRecords(shape, text);
	return id;
}

/** MSOSPT value of a preset that can be drawn from its frame. */
export function presetNumber(type: string | number): number {
	const value = typeof type === 'number' ? type : presetType(type);
	return value === undefined || !Number.isInteger(value) || value < 1 || value > 201 || value === PICTURE_FRAME ? refuse('Unknown preset shape') : value;
}

/** Whether a shape of this stored type can become another preset. */
export const isPreset = (type: number): boolean => type >= 1 && type <= TEXT_BOX && type !== PICTURE_FRAME;

/** Add a preset shape filled with the scheme's fill colour and outlined with its text colour. */
export function addPreset(session: EditSession, sheetId: number, type: string | number, bounds: Rect, name: string | undefined, adjustments: readonly (number | undefined)[]): { id: number; shape: PptNode } {
	const value = presetNumber(type);
	return insertShape(session, sheetId, {
		type: value,
		bounds,
		name: name ?? 'Shape ',
		props: [
			[PROP.textAnchor, 1],
			[PROP.fillColor, 0x08000004],
			[PROP.fillFlags, 0x100010],
			[PROP.lineColor, 0x08000001],
			[PROP.lineWidth, 9525],
			[PROP.lineFlags, 0x80008],
			...adjustmentProps(adjustments),
		],
	});
}
/** Add a shape with an outline of its own, filled when it is closed. */
export function addFreeform(session: EditSession, sheetId: number, path: readonly PptOutlineCommand[], name: string | undefined): { id: number; shape: PptNode } {
	const closed = Array.isArray(path) && path.some((command: PptOutlineCommand) => command.type === 'close');
	const { id, shape } = insertShape(session, sheetId, {
		type: 0,
		bounds: { x: 0, y: 0, width: 0, height: 0 },
		name: name ?? 'Freeform ',
		props: [
			...(closed ? ([[PROP.fillColor, 0x08000004]] as const) : []),
			[PROP.fillFlags, closed ? 0x100010 : 0x100000],
			[PROP.lineColor, 0x08000001],
			[PROP.lineWidth, 9525],
			[PROP.lineFlags, closed ? 0x80008 : 0x180018],
		],
	});
	writeAnchor(shape, writePath(shape, path), false);
	return { id, shape };
}
/** Properties that describe an outline: 320 to 382, with the adjustments among them. */
const OUTLINE = Array.from({ length: 382 - 320 + 1 }, (_, i) => 320 + i);
/** Show a shape as another preset, with its place, look and text as they are. */
export function changePreset(shape: PptNode, type: string | number, adjustments: readonly (number | undefined)[]): void {
	const value = presetNumber(type);
	setProps(shape, new Map([...OUTLINE.map((id) => [id, undefined] as const), ...adjustmentProps(adjustments)]));
	fspOf(shape).instance = value;
}
/** Adjustment handles in the preset's own units; most use a 21600 unit square. */
export function adjustmentProps(values: readonly (number | undefined)[]): Array<[number, number | undefined]> {
	if (!Array.isArray(values) || values.length > 10) refuse('A shape has at most ten adjustments');
	return Array.from(values as readonly (number | undefined)[], (value, i) => {
		if (value !== undefined && (!Number.isInteger(value) || Math.abs(value) > 0x7fffffff))
			refuse('Adjustments must be 32-bit integers');
		return [PROP.adjustment + i, value];
	});
}
export function readAdjustments(shape: PptNode): (number | undefined)[] {
	const values = Array.from({ length: 10 }, (_, i) => {
		const value = getProp(shape, PROP.adjustment + i);
		return value === undefined ? undefined : value | 0;
	});
	while (values.length && values[values.length - 1] === undefined) values.pop();
	return values;
}

export interface PptCrop {
	/** Fractions of the image cut from each side; negative values add space. */
	readonly left: number;
	readonly top: number;
	readonly right: number;
	readonly bottom: number;
}
const CROP = [
	['left', PROP.cropLeft],
	['top', PROP.cropTop],
	['right', PROP.cropRight],
	['bottom', PROP.cropBottom],
] as const;
export function readCrop(shape: PptNode): PptCrop {
	const [left, top, right, bottom] = CROP.map(([, id]) => Math.round((((getProp(shape, id) ?? 0) | 0) / FIXED) * 1e5) / 1e5);
	return Object.freeze({ left: left!, top: top!, right: right!, bottom: bottom! });
}
/** Sides that are left out keep their value. */
export function writeCrop(shape: PptNode, change: Partial<PptCrop>): void {
	const next = checkCrop({ ...readCrop(shape), ...change });
	setProps(shape, new Map(CROP.map(([side, id]) => [id, next[side] ? Math.round(next[side] * FIXED) : undefined])));
}
export function checkCrop(next: PptCrop): PptCrop {
	for (const [side] of CROP)
		if (!Number.isFinite(next[side]) || Math.abs(next[side]) > 100) refuse('Crop must be given as fractions of the image');
	if (next.left + next.right >= 1 || next.top + next.bottom >= 1) refuse('Crop would leave nothing of the image');
	return next;
}

export function addPicture(session: EditSession, sheetId: number, data: Uint8Array, bounds: Rect, name: string | undefined, crop: Partial<PptCrop> | undefined): number {
	const picture = addStoredPicture(session, data);
	const { id, shape } = insertShape(session, sheetId, {
		type: PICTURE_FRAME,
		bounds,
		name: name ?? 'Picture ',
		props: [
			[PROP.protection, 0x00800080], // keep the aspect ratio when resized by hand
			[PROP.pictureIndex, picture],
			[PROP.pictureFlags, 0x60000],
			[PROP.fillFlags, 0x100000],
			[PROP.lineFlags, 0x80000],
		],
	});
	if (crop) writeCrop(shape, crop);
	return id;
}

export type PptConnectorKind = 'line' | 'straight' | 'elbow' | 'curved';
/** An end of a line: a slide position, or a connection site of a shape. */
export type PptConnectorEnd =
	| { readonly x: number; readonly y: number }
	| { readonly shapeId: number; readonly site: number };
const CONNECTORS: Readonly<Record<PptConnectorKind, { type: number; style: number }>> = {
	line: { type: 20, style: 3 },
	straight: { type: 32, style: 0 },
	elbow: { type: 34, style: 1 },
	curved: { type: 38, style: 2 },
};
/** Slide positions of the connection sites of a shape; undefined when they are not known. */
export function sitePositions(found: FoundShape): { x: number; y: number }[] | undefined {
	const place = placementOf(found);
	if (!place || shapeFlags(found.shape) & FSP.group) return undefined;
	const { frame, rotation, flipH, flipV } = place;
	const angle = (rotation * Math.PI) / 180;
	const type = fspOf(found.shape).instance;
	const sites = type ? connectionSites(found.shape, type, frame.width, frame.height) : freeformSites(found.shape);
	return sites?.map((at) => {
		const dx = (at[0] - 0.5) * frame.width * (flipH ? -1 : 1);
		const dy = (at[1] - 0.5) * frame.height * (flipV ? -1 : 1);
		return {
			x: Math.round(frame.x + frame.width / 2 + dx * Math.cos(angle) - dy * Math.sin(angle)),
			y: Math.round(frame.y + frame.height / 2 + dx * Math.sin(angle) + dy * Math.cos(angle)),
		};
	});
}
function sitePosition(sheet: PptNode, shapeId: number, site: number): { x: number; y: number } {
	const sites = sitePositions(findShape(sheet, shapeId)) ?? refuse('Shape has no known connection sites; use a position instead');
	return (Number.isInteger(site) ? sites[site] : undefined) ?? refuse('Shape has no such connection site');
}

export function addConnector(session: EditSession, sheetId: number, kind: PptConnectorKind, from: PptConnectorEnd, to: PptConnectorEnd, name: string | undefined): { id: number; shape: PptNode } {
	const type = Object.hasOwn(CONNECTORS, kind) ? CONNECTORS[kind] : refuse('Unknown line kind');
	const sheet = session.edit(sheetId, 'Slide');
	const [start, end] = [from, to].map((point) => {
		if ('shapeId' in point) {
			if (kind === 'line') refuse('Only a connector can be attached to a shape');
			return sitePosition(sheet, point.shapeId, point.site);
		}
		if (![point.x, point.y].every(Number.isSafeInteger)) refuse('Line ends must use integer master units');
		return point;
	}) as [{ x: number; y: number }, { x: number; y: number }];
	const result = insertShape(session, sheetId, {
		type: type.type,
		flags: (kind === 'line' ? 0 : FSP.connector) | (end.x < start.x ? FSP.flipH : 0) | (end.y < start.y ? FSP.flipV : 0),
		bounds: {
			x: Math.min(start.x, end.x),
			y: Math.min(start.y, end.y),
			width: Math.abs(end.x - start.x),
			height: Math.abs(end.y - start.y),
		},
		name: name ?? (kind === 'line' ? 'Line ' : 'Connector '),
		props: [
			[PROP.fillFlags, 0x100000],
			[PROP.lineColor, 0x08000001],
			[PROP.lineWidth, 9525],
			[PROP.lineFlags, 0x180018], // arrowheads allowed
			...(kind === 'line' ? [] : ([[PROP.connectorStyle, type.style]] as const)),
		],
	});
	const ends = [from, to].map((point) => ('shapeId' in point ? point : undefined));
	// PowerPoint states a rule for every connector, attached or not.
	if (kind !== 'line') connect(sheet, result.id, ends[0], ends[1]);
	return result;
}
function connect(sheet: PptNode, connector: number, from: { shapeId: number; site: number } | undefined, to: { shapeId: number; site: number } | undefined): void {
	const drawing = drawingOf(sheet);
	let solver = childOf(drawing, OA.SolverContainer);
	if (!solver?.children) {
		solver = container(OA.SolverContainer, []);
		drawing.children!.push(solver);
	}
	const rules = solver.children!;
	const next = rules.reduce((max, rule) => Math.max(max, rule.data && rule.data.length >= 4 ? new DataView(rule.data.buffer, rule.data.byteOffset).getUint32(0, true) : 0), 0) + 1;
	rules.push(
		atom(
			0xf012,
			new ByteWriter()
				.u32(next)
				.u32(from?.shapeId ?? 0)
				.u32(to?.shapeId ?? 0)
				.u32(connector)
				.u32(from?.site ?? 0xffffffff)
				.u32(to?.site ?? 0xffffffff)
				.toBytes(),
			0,
			1,
		),
	);
	solver.instance = rules.length;
}
