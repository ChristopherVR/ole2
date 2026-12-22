/**
 * Groups of shapes. A group is one anchored
 * shape; its members have rectangles in the group's own coordinates
 * ([MS-ODRAW] 2.2.16, 2.2.38, 2.2.39).
 *
 * @module doc-edit-groups
 */
import { pictureFile } from './doc-edit-art.js';
import type { ArtEdits } from './doc-edit-art.js';
import { editTable, FTXBXS_SIZE, insertBoxText, propertyValue, readPlc, releaseTexts, SPA_SIZE, u32, view, writePlc } from './doc-edit-boxes.js';
import type { Host } from './doc-edit-boxes.js';
import type { TableUpdates } from './doc-edit-cp.js';
import { childOf, container, DrawingEditor, DRAWINGS, headOf } from './doc-edit-drawing.js';
import type { ArtNode } from './doc-edit-drawing.js';
import { refuse } from './doc-edit-error.js';
import { replaceText } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import { chosenSize } from './doc-edit-pictures.js';
import { concatBytes } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { checkChange, defined, drawingEdits, editAnchor, locate, lookEdits, newShapeNode, placePicture, shapeKind, shiftAnchors, showPicture, takeOut } from './doc-edit-shapes.js';
import type { DocNewShapeOptions, DocShapeFormatChange } from './doc-edit-shapes.js';
import { chain } from './doc-edit-text.js';
import { ART } from './doc-officeart.js';

export interface DocNewMemberOptions extends DocNewShapeOptions {
	/** Image of a picture member, instead of a type and text. */
	picture?: Uint8Array | undefined;
}

type Rect = [left: number, top: number, right: number, bottom: number];

const rectOf = (data: Uint8Array | undefined, at = 0): Rect => {
	if (!data || data.length < at + 16) return refuse('invalid-drawing');
	const v = view(data);
	return [v.getInt32(at, true), v.getInt32(at + 4, true), v.getInt32(at + 8, true), v.getInt32(at + 12, true)];
};
const setRect = (data: Uint8Array, rect: Rect, at = 0) => rect.forEach((value, i) => view(data).setInt32(at + i * 4, Math.round(value), true));
const rectBytes = (rect: Rect) => {
	const out = new Uint8Array(16);
	setRect(out, rect);
	return out;
};

/** Map a rectangle from one coordinate space to another; a space without extent keeps its scale. */
function map([l, t, r, b]: Rect, from: Rect, to: Rect): Rect {
	const sx = from[2] > from[0] ? (to[2] - to[0]) / (from[2] - from[0]) : 1;
	const sy = from[3] > from[1] ? (to[3] - to[1]) / (from[3] - from[1]) : 1;
	return [to[0] + (l - from[0]) * sx, to[1] + (t - from[1]) * sy, to[0] + (r - from[0]) * sx, to[1] + (b - from[1]) * sy];
}

const space = (group: ArtNode): Uint8Array => childOf(headOf(group), ART.groupSpace)?.data ?? refuse('invalid-drawing');
const members = (group: ArtNode): ArtNode[] => group.children!.slice(1);
const childAnchor = (node: ArtNode): Uint8Array => childOf(headOf(node), ART.childAnchor)?.data ?? refuse('invalid-drawing');
const isGroup = (node: ArtNode) => node.type === ART.spgrContainer;

interface Member {
	readonly place: ReturnType<typeof locate>;
	/** Groups around the member, outermost first. */
	readonly groups: ArtNode[];
	readonly node: ArtNode;
}

/** Find a member of the group anchored at `cp`. */
function locateMember(src: EditSource, cp: number, group: number, spid: number): Member {
	const place = locate(src, cp, group);
	const path = place.drawing.path(place.entry.node, spid);
	if (!path || path.length < 2) return refuse('stale-shape');
	return { place, groups: path.slice(0, -1), node: path.at(-1)! };
}

/** Rectangle of the outermost group with its corner at 0, 0. */
const outerRect = (spa: Uint8Array): Rect => {
	const [l, t, r, b] = rectOf(spa, 4);
	return [0, 0, r - l, b - t];
};

/** Rectangle, in twips from the corner of the outermost group, that a group's own coordinates stand for. */
function spaceRect(groups: readonly ArtNode[], spa: Uint8Array): Rect {
	let rect = outerRect(spa);
	groups.slice(1).forEach((group, i) => { rect = map(rectOf(childAnchor(group)), rectOf(space(groups[i]!)), rect); });
	return rect;
}

/** Fit each group around its members, from the innermost out. */
function refit(groups: readonly ArtNode[], spa: Uint8Array): void {
	for (let i = groups.length - 1; i >= 0; i--) {
		const group = groups[i]!;
		const rects = members(group).map((m) => rectOf(childAnchor(m)));
		const all: Rect = [Math.min(...rects.map((r) => r[0])), Math.min(...rects.map((r) => r[1])), Math.max(...rects.map((r) => r[2])), Math.max(...rects.map((r) => r[3]))];
		const old = rectOf(space(group));
		if (all.every((v, k) => v === old[k])) continue;
		const outer = i ? childAnchor(group) : spa;
		const at = i ? 0 : 4;
		setRect(outer, map(all, old, rectOf(outer, at)), at);
		setRect(space(group), all);
	}
}

const tablesOf = (place: ReturnType<typeof locate>, more: TableUpdates = new Map()): TableUpdates =>
	new Map([[place.host.anchors, writePlc(place.anchors)], [DRAWINGS, place.drawing.bytes()], ...more]);

const ANCHORED = ['relativeX', 'relativeY', 'wrap', 'wrapSide', 'behindText'] as const;
const PLACED = ['leftTwips', 'topTwips', 'widthTwips', 'heightTwips'] as const;

function checkMember(change: DocShapeFormatChange): void {
	checkChange(change);
	// Only the whole group stands in the text.
	if (ANCHORED.some((key) => change[key] !== undefined)) refuse('group-member');
}

/** A rectangle with the position and size of a change, checked as for an anchored shape. */
function movedRect(rect: Rect, change: DocShapeFormatChange): Rect {
	const spa = new Uint8Array(26);
	setRect(spa, rect, 4);
	return rectOf(editAnchor(spa, Object.fromEntries(PLACED.map((key) => [key, change[key]]))), 4);
}

/** Change the look or place of one member. The group is fitted around its members. */
export function formatMember(src: EditSource, cp: number, group: number, spid: number, change: DocShapeFormatChange): EditOutcome {
	checkMember(change);
	if ('type' in change || 'text' in change) refuse('invalid-formatting');
	const { place, groups, node } = locateMember(src, cp, group, spid);
	lookEdits(node, change);
	const spa = place.anchors.data[place.index]!;
	if (PLACED.some((key) => change[key] !== undefined)) {
		const inside = rectOf(space(groups.at(-1)!)), shown = spaceRect(groups, spa), anchor = childAnchor(node);
		setRect(anchor, map(movedRect(map(rectOf(anchor), inside, shown), change), shown, inside));
		refit(groups, spa);
	}
	return { bytes: writeEdit(src, { tables: tablesOf(place) }), text: src.ctx.text, moves: [] };
}

/** Add a shape, text box or picture in front of the members of a group. */
export function addMember(src: EditSource, cp: number, top: number, group: number, options: DocNewMemberOptions): EditOutcome {
	const { picture, ...rest } = options ?? refuse('invalid-formatting');
	if (picture !== undefined) {
		if ('type' in rest || 'text' in rest || 'wordArt' in rest) refuse('invalid-formatting');
		checkMember(rest);
		const file = pictureFile(picture);
		const [widthTwips, heightTwips] = chosenSize(file, rest);
		return chain(src, [
			(s) => placePicture(s, file),
			(s) => insertMember(s, cp, top, group, { ...rest, widthTwips, heightTwips }, 75, undefined, new DrawingEditor(s).store.length),
		]);
	}
	checkMember(rest);
	const { kind, text } = shapeKind(rest);
	return insertMember(src, cp, top, group, { widthTwips: 1440, heightTwips: 720, ...defined(rest) }, kind, text, 0);
}

function insertMember(src: EditSource, cp: number, top: number, spid: number, change: DocShapeFormatChange, kind: number, text: string | undefined, picture: number): EditOutcome {
	const place = locate(src, cp, top);
	const { host, drawing } = place;
	const groups = drawing.path(place.entry.node, spid);
	if (!groups || !isGroup(groups.at(-1)!)) return refuse('not-a-group');
	const spa = place.anchors.data[place.index]!;
	const inside = rectOf(space(groups.at(-1)!));
	const rect = map(movedRect([0, 0, 0, 0], { leftTwips: 0, topTwips: 0, ...defined(change) }), spaceRect(groups, spa), inside);
	const entry = text === undefined ? 0 : Math.max(1, readPlc(src, host.texts, FTXBXS_SIZE).data.length);
	const edits: ArtEdits = drawingEdits(change, () => 0);
	const id = drawing.allocate(place.entry.drawing);
	groups.at(-1)!.children!.push(newShapeNode(id, kind, edits, { child: rectBytes(rect) }, entry * 0x10000, picture));
	if (picture) drawing.countReference(picture, 1);
	refit(groups, spa);
	return chain(src, [
		...(text === undefined ? [] : [(s: EditSource) => insertBoxText(s, host, id, text)]),
		(s) => ({ bytes: writeEdit(s, { tables: tablesOf(place) }), text: s.ctx.text, moves: [] }),
	]);
}

/** Show another image in a picture of a group. */
export function replaceMemberPicture(src: EditSource, cp: number, group: number, spid: number, bytes: unknown): EditOutcome {
	const file = pictureFile(bytes);
	const { place, node } = locateMember(src, cp, group, spid);
	return showPicture(src, place.drawing, node, file);
}

/** Delete a member with its text; a group keeps at least one. */
export function removeMember(src: EditSource, cp: number, group: number, spid: number): EditOutcome {
	const { place, groups, node } = locateMember(src, cp, group, spid);
	const parent = groups.at(-1)!;
	if (members(parent).length < 2) refuse('last-group-member');
	const inside = takeOut(place.drawing, { node, parent, drawing: place.entry.drawing });
	refit(groups, place.anchors.data[place.index]!);
	const texts = releaseTexts(src, place.host, place.drawing, inside);
	const outcome = chain(src, [
		(s) => ({ bytes: writeEdit(s, { tables: tablesOf(place, texts.tables) }), text: s.ctx.text, moves: [] }),
		...texts.steps,
	]);
	return { ...outcome, items: { textboxes: -texts.gone } };
}

/** Position properties Word keeps with the anchored shape: origins, and whether it is behind the text. */
const ORIGINS = [0x38f, 0x390, 0x391, 0x392];
function copyOrigins(from: ArtNode, to: ArtNode): void {
	const edits = new Map<number, number | null>();
	for (const id of ORIGINS) edits.set(id, propertyValue(headOf(from), ART.tertiaryFopt, id) ?? null);
	editTable(headOf(to), ART.tertiaryFopt, edits, [...edits.values()].some((v) => v !== null));
}

/** Make an anchored shape a member, or a member an anchored shape. */
function setAnchor(node: ArtNode, anchor: { child: Uint8Array } | { index: number }): void {
	const sp = headOf(node);
	const fsp = childOf(sp, ART.fsp) ?? refuse('invalid-drawing');
	const kept = sp.children!.filter((c) => c.type !== ART.childAnchor && c.type !== ART.clientAnchor);
	const child = 'child' in anchor;
	fsp.data[4] = child ? fsp.data[4]! | 2 : fsp.data[4]! & ~2;
	fsp.data[5]! |= 2;
	const data = child ? anchor.child : u32(anchor.index);
	const at = kept.map((c) => [ART.fsp, ART.fopt, ART.secondaryFopt, ART.tertiaryFopt].some((t) => t === c.type)).lastIndexOf(true) + 1;
	kept.splice(at, 0, { ver: 0, inst: 0, type: child ? ART.childAnchor : ART.clientAnchor, data });
	sp.children = kept;
}

const ORIGIN_BITS = 0x1e;

/** Group anchored shapes; the group stands at the anchor of the first one. */
export function groupShapes(src: EditSource, shapes: readonly { cp: number; spid: number }[], name: string | undefined): EditOutcome {
	if (shapes.length < 2 || new Set(shapes.map((s) => s.spid)).size !== shapes.length) refuse('invalid-group');
	const place = locate(src, shapes[0]!.cp, shapes[0]!.spid);
	const { host, anchors, drawing } = place;
	const found = shapes.map(({ cp, spid }) => {
		const own = locate(src, cp, spid);
		if (own.host !== host) refuse('different-stories');
		return { cp, spid, index: own.index, spa: anchors.data[own.index]!, node: drawing.find(spid)!.node };
	});
	const origin = (spa: Uint8Array) => view(spa).getUint16(20, true) & ORIGIN_BITS;
	const byParagraph = ((origin(found[0]!.spa) >>> 3) & 3) === 2;
	for (const s of found) {
		if (origin(s.spa) !== origin(found[0]!.spa) || (byParagraph && paragraphAt(src, s.cp) !== paragraphAt(src, shapes[0]!.cp))) refuse('different-positions');
	}
	const rects = found.map((s) => rectOf(s.spa, 4));
	const all: Rect = [Math.min(...rects.map((r) => r[0])), Math.min(...rects.map((r) => r[1])), Math.max(...rects.map((r) => r[2])), Math.max(...rects.map((r) => r[3]))];
	const parent = place.entry.parent;
	const id = drawing.allocate(place.entry.drawing);
	const head: ArtNode = container(ART.spContainer, [
		{ ver: 1, inst: 0, type: ART.groupSpace, data: rectBytes(all) },
		{ ver: 2, inst: 0, type: ART.fsp, data: concatBytes([u32(id), u32(0x201)]) },
		{ ver: 0, inst: 0, type: ART.clientData, data: u32(1) },
	]);
	const group = container(ART.spgrContainer, [head]);
	if (name !== undefined) lookEdits(head, { name });
	copyOrigins(place.entry.node, group);
	setAnchor(group, { index: place.index });
	// Members keep their order from back to front; the group takes the place of the frontmost.
	const ordered = [...found].sort((a, b) => parent.children!.indexOf(a.node) - parent.children!.indexOf(b.node));
	const nodes = new Set(found.map((s) => s.node));
	const front = parent.children!.indexOf(ordered.at(-1)!.node);
	const at = parent.children!.slice(0, front + 1).filter((n) => !nodes.has(n)).length;
	parent.children = parent.children!.filter((n) => !nodes.has(n));
	parent.children.splice(at, 0, group);
	for (const s of ordered) {
		setAnchor(s.node, { child: rectBytes(rectOf(s.spa, 4)) });
		editTable(headOf(s.node), ART.tertiaryFopt, new Map(ORIGINS.map((id) => [id, null])), false);
		group.children!.push(s.node);
	}
	const spa = anchors.data[place.index]!;
	setRect(spa, all, 4);
	view(spa).setUint32(0, id, true);
	const others = found.slice(1).sort((a, b) => b.index - a.index);
	return {
		...chain(src, [
			(s) => ({ bytes: writeEdit(s, { tables: tablesOf(place) }), text: s.ctx.text, moves: [] }),
			...others.map((other) => (s: EditSource) => removeAnchor(s, host, other.cp, other.index)),
		]),
		items: { shapes: 1 - shapes.length },
	};
}

/** Delete an anchor character whose shape is no longer anchored. */
function removeAnchor(src: EditSource, host: Host, cp: number, index: number): EditOutcome {
	const anchors = readPlc(src, host.anchors, SPA_SIZE);
	const drawing = new DrawingEditor(src);
	shiftAnchors(drawing, host, index + 1, -1);
	anchors.cps = anchors.cps.map((at, i) => (i > index ? at - 1 : at));
	anchors.cps.splice(index, 1);
	anchors.data.splice(index, 1);
	return replaceText(src, cp, cp + 1, '', { dropReferences: true, tables: new Map([[host.anchors, writePlc(anchors)], [DRAWINGS, drawing.bytes()]]) });
}

/** Replace a group by its members, each anchored where the group was. */
export function ungroupShape(src: EditSource, cp: number, spid: number): EditOutcome {
	const place = locate(src, cp, spid);
	const { host, anchors, index, drawing, entry } = place;
	const group = entry.node;
	if (!isGroup(group)) refuse('not-a-group');
	const fsp = childOf(headOf(group), ART.fsp)!;
	// A turned or mirrored group would need its members turned around its own centre.
	if (propertyValue(headOf(group), ART.fopt, 4) || fsp.data[4]! & 0xc0) refuse('rotated-group');
	const inside = members(group);
	if (!inside.length) refuse('invalid-drawing');
	const spa = anchors.data[index]!;
	const outer = rectOf(spa, 4), own = rectOf(space(group));
	shiftAnchors(drawing, host, index + 1, inside.length - 1);
	const next = inside.map((node, i) => {
		const data = new Uint8Array(spa);
		setRect(data, map(rectOf(childAnchor(node)), own, outer), 4);
		view(data).setUint32(0, view(childOf(headOf(node), ART.fsp)!.data).getUint32(0, true), true);
		setAnchor(node, { index: index + i });
		copyOrigins(group, node);
		return data;
	});
	entry.parent.children!.splice(entry.parent.children!.indexOf(group), 1, ...inside);
	drawing.uncount(entry.drawing, 1);
	const local = anchors.cps[index]!;
	const added = inside.length - 1;
	anchors.cps = [...anchors.cps.slice(0, index), ...inside.map((_, i) => local + i), ...anchors.cps.slice(index + 1).map((at) => at + added)];
	anchors.data.splice(index, 1, ...next);
	const mark = readBlock(src, cp, cp + 1).runs[0]!.grpprl;
	const outcome = added
		? writeSplices(src, [{ start: cp + 1, end: cp + 1, text: '\u0008'.repeat(added), runs: [{ length: added, grpprl: mark }] }], tablesOf(place))
		: { bytes: writeEdit(src, { tables: tablesOf(place) }), text: src.ctx.text, moves: [] };
	return { ...outcome, items: { shapes: added } };
}
