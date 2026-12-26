/**
 * Takes a group apart that exists only in an OOXML copy. PowerPoint stores a
 * group with a three-dimensional rotation as one picture with such a copy.
 *
 * As in PowerPoint, every member keeps its place and size, turns and flips with
 * the group, and gets the rotation, camera and light of the group instead of its own.
 *
 * @module ppt/ooxml/group-copy
 */

import { forgetShapes } from '../edit/drawing-ids.js';
import { writeShapeLink } from '../edit/links.js';
import { addStoredPicture, releasePictures } from '../edit/pictures.js';
import { childOf, viewOf } from '../edit/record-node.js';
import type { EditSession } from '../edit/session.js';
import { insertShape } from '../edit/shape-insert.js';
import { PROP, setProps, setTextProp } from '../edit/shape-props.js';
import { isAnimated } from '../edit/shape-structure.js';
import { FSP, setShapeFlags, shapeFlags, storedFrame, storeRotation, writeAnchor, type FoundShape, type Rect } from '../edit/shape-tree.js';
import { refuse } from '../edit/text-body.js';
import { OA } from '../record-types.js';
import { drawDiagram, outlineWidth } from '../render/diagram-picture.js';
import { Undrawable } from '../render/shape-picture.js';
import type { Theme } from '../render/theme.js';
import { drawing, FILLS, SHAPE_ORDER } from './drawing-xml.js';
import type { PptFallbackPicture } from './redraw.js';
import { PICTURE_FRAME, ShapeCopy } from './shape-copy.js';
import { attribute, child, cloneElement, element, elements, isElement, placeChild, removeChildren, setAttribute, writeXml, type XmlElement } from './xml.js';
import { ZipPackage } from './zip.js';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const EMU_PER_UNIT = 1587.5;
const EMU_PER_POINT = 12700;
/** Part, relationship and content type for each kind of member. */
const KINDS: Readonly<Record<string, readonly [part: string, relation: string, content: string]>> = {
	'p:sp': ['drs/shapexml.xml', 'shapeXml', 'DrsShape'],
	'p:cxnSp': ['drs/connectorxml.xml', 'connectorXml', 'DrsConnector'],
	'p:pic': ['drs/picturexml.xml', 'pictureXml', 'DrsPicture'],
	'p:grpSp': ['drs/groupshapexml.xml', 'groupShapeXml', 'DrsGroupShape'],
};
const PROPERTIES = ['p:spPr', 'p:grpSpPr'];

/** Place in EMU, with clockwise degrees. */
interface Placed extends Rect {
	rotation: number;
	flipH: boolean;
	flipV: boolean;
}
const settingsOf = (shape: XmlElement): XmlElement => elements(shape).find((item) => PROPERTIES.includes(item.name)) ?? refuse('Member of the group has no properties');
const on = (node: XmlElement, name: string): boolean => ['1', 'true'].includes(attribute(node, name) ?? '');
const frameOf = (shape: XmlElement): XmlElement => child(settingsOf(shape), 'a:xfrm') ?? refuse('Member of the group has no place');
function read(frame: XmlElement, position: string, extent: string): Rect {
	const [off, ext] = [child(frame, position), child(frame, extent)];
	const value = (node: XmlElement | undefined, name: string): number => Number(node && attribute(node, name));
	const rect = { x: value(off, 'x'), y: value(off, 'y'), width: value(ext, 'cx'), height: value(ext, 'cy') };
	return Object.values(rect).every(Number.isFinite) ? rect : refuse('Member of the group has no place');
}
const placeOf = (frame: XmlElement): Placed => ({ ...read(frame, 'a:off', 'a:ext'), rotation: Number(attribute(frame, 'rot') ?? 0) / 60000, flipH: on(frame, 'flipH'), flipV: on(frame, 'flipV') });
/** Where the group puts a member. */
function through(group: Placed, space: Rect, member: Placed): Placed {
	const [sx, sy] = [space.width ? group.width / space.width : 1, space.height ? group.height / space.height : 1];
	const [width, height] = [member.width * sx, member.height * sy];
	let dx = (member.x + member.width / 2 - space.x) * sx - group.width / 2;
	let dy = (member.y + member.height / 2 - space.y) * sy - group.height / 2;
	if (group.flipH) dx = -dx;
	if (group.flipV) dy = -dy;
	const angle = (group.rotation * Math.PI) / 180;
	const mirrored = group.flipH !== group.flipV;
	return {
		x: group.x + group.width / 2 + dx * Math.cos(angle) - dy * Math.sin(angle) - width / 2,
		y: group.y + group.height / 2 + dx * Math.sin(angle) + dy * Math.cos(angle) - height / 2,
		width,
		height,
		rotation: (((group.rotation + (mirrored ? -member.rotation : member.rotation)) % 360) + 360) % 360,
		flipH: group.flipH !== member.flipH,
		flipV: group.flipV !== member.flipV,
	};
}
function move(frame: XmlElement, place: Placed): void {
	setAttribute(frame, 'rot', Math.round(place.rotation * 60000) || undefined);
	setAttribute(frame, 'flipH', place.flipH ? 1 : undefined);
	setAttribute(frame, 'flipV', place.flipV ? 1 : undefined);
	const [off, ext] = [child(frame, 'a:off')!, child(frame, 'a:ext')!];
	setAttribute(off, 'x', Math.round(place.x));
	setAttribute(off, 'y', Math.round(place.y));
	setAttribute(ext, 'cx', Math.round(place.width));
	setAttribute(ext, 'cy', Math.round(place.height));
}
const membersOf = (group: XmlElement): XmlElement[] =>
	elements(group).filter((item) => !['p:nvGrpSpPr', 'p:grpSpPr', 'p:extLst'].includes(item.name)).map((item) => (KINDS[item.name] ? item : refuse('Group holds a member that cannot stand alone here')));
/** Members with the place and fill that the group gives them. */
function released(group: XmlElement): XmlElement[] {
	const frame = frameOf(group);
	const [place, space] = [placeOf(frame), read(frame, 'a:chOff', 'a:chExt')];
	const fill = elements(settingsOf(group)).find((item) => FILLS.includes(item.name));
	const namespaces = group.head.match(/\sxmlns:\w+\s*=\s*(?:"[^"]*"|'[^']*')/g) ?? [];
	return membersOf(group).map((item) => {
		const member = cloneElement(item);
		for (const text of namespaces) if (attribute(member, text.trim().split(/\s*=/)[0]!) === undefined) member.head += text;
		const settings = settingsOf(member);
		const inherits = settings.children.findIndex((part) => isElement(part) && part.name === 'a:grpFill');
		if (inherits >= 0) settings.children.splice(inherits, 1, ...(fill ? [cloneElement(fill)] : []));
		move(frameOf(member), through(place, space, placeOf(frameOf(member))));
		return member;
	});
}
/** The single shapes of a member, for its picture. */
const leaves = (member: XmlElement): XmlElement[] => (member.name === 'p:grpSp' ? released(member).flatMap(leaves) : [member]);
const asDrawing = (shape: XmlElement): XmlElement => ({
	...shape,
	name: 'dsp:sp',
	children: elements(shape).map((item) => (['p:spPr', 'p:style', 'p:txBody'].includes(item.name) ? { ...item, name: item.name.replace('p:', 'dsp:') } : item)),
});

function packageOf(source: Uint8Array, member: XmlElement, groupPart: string, id: number): Uint8Array {
	const [part, relation, content] = KINDS[member.name]!;
	const old = new ZipPackage(source);
	const relations = (name: string): string => name.replace(/[^/]*$/, (file) => `_rels/${file}.rels`);
	const xml = writeXml({ before: HEAD, root: member, after: '' });
	const links = old.read(relations(groupPart));
	const encode = (text: string): Uint8Array => new TextEncoder().encode(text);
	const result = new ZipPackage();
	const types = new TextDecoder().decode(old.read('[Content_Types].xml') ?? refuse('OOXML copy has no content types'));
	result.set('[Content_Types].xml', encode(types.replace(`/${groupPart}`, `/${part}`).replace('DrsGroupShape', content)));
	result.set('_rels/.rels', encode(`${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/downRev" Target="drs/downrev.xml"/><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/${relation}" Target="${part}"/></Relationships>`));
	result.set(part, encode(xml));
	result.set('drs/downrev.xml', encode(`${HEAD}<a:downRevStg xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" shapeCheckSum="" textCheckSum="" shapeId="${id}" fHybridRaster="0" ver="1"/>`));
	if (links) {
		result.set(relations(part), links);
		const used = new TextDecoder().decode(links);
		const kept = ['[Content_Types].xml', '_rels/.rels', groupPart, relations(groupPart), 'drs/downrev.xml'];
		// A part that no relationship of the group names can belong to one that does.
		for (const name of old.names) if (!kept.includes(name) && (!name.includes('/media/') || used.includes(name.slice(name.lastIndexOf('/') + 1)))) result.set(name, old.read(name)!);
	}
	return result.serialize();
}
/** The picture for programs that ignore the copy: the member as a flat shape, or its own image. */
function pictureOf(copy: ShapeCopy, member: XmlElement, area: Rect, theme: Theme, fallback: PptFallbackPicture | undefined, name: string, data: Uint8Array): Uint8Array {
	const asked = fallback?.({ name, xml: writeXml({ before: '', root: member, after: '' }), data, width: area.width, height: area.height, reason: 'Shape has a three-dimensional rotation' });
	if (asked) return asked;
	const image = member.name === 'p:pic' && attribute(child(child(member, 'p:blipFill'), 'a:blip') ?? member, 'r:embed');
	const own = image ? copy.image(image) : undefined;
	if (own) return own;
	const upright = cloneElement(member);
	const frame = frameOf(upright);
	move(frame, { ...placeOf(frame), rotation: 0, flipH: false, flipV: false });
	try {
		return drawDiagram(leaves(upright).map(asDrawing), theme, area).file;
	} catch (error) {
		if (error instanceof Undrawable) refuse(error.message);
		throw error;
	}
}

/** Returns the identifiers of the members. */
export function ungroupCopy(session: EditSession, sheetId: number, found: FoundShape, group: ShapeCopy, bytes: Uint8Array, theme: Theme, fallback: PptFallbackPicture | undefined): number[] {
	if (found.groups.length) refuse('Shape is part of another OOXML copy');
	const sheet = session.edit(sheetId, 'Slide');
	if (childOf(found.shape, OA.ClientData) || isAnimated(sheet, found.unit)) refuse('Group has a link, placeholder or animation of its own; remove it first');
	const scene = child(settingsOf(group.root), 'a:scene3d');
	const units = found.parent.children!;
	const at = units.indexOf(found.unit);
	const members = released(group.root);
	if (!members.length) refuse('Group has no members');
	const ids = members.map((member) => {
		const settings = settingsOf(member);
		if (scene) placeChild(settings, cloneElement(scene), member.name === 'p:grpSp' ? [...FILLS, 'a:effectLst', 'a:effectDag', 'a:scene3d', 'a:extLst'] : SHAPE_ORDER);
		const place = placeOf(frameOf(member));
		const identity = child(elements(member).find((item) => item.name.startsWith('p:nv')), 'p:cNvPr');
		const name = (identity && attribute(identity, 'name')) || 'Shape ';
		const data = packageOf(bytes, member, group.part!, 0);
		const copy = new ShapeCopy(data);
		// The line reaches over the edge by half its width.
		const margin = member.name === 'p:pic' ? 0 : Math.max(0, ...leaves(member).map((leaf) => outlineWidth(asDrawing(leaf), theme))) / 2;
		const area = { x: place.x / EMU_PER_POINT - margin, y: place.y / EMU_PER_POINT - margin, width: place.width / EMU_PER_POINT + margin * 2, height: place.height / EMU_PER_POINT + margin * 2 };
		const picture = addStoredPicture(session, pictureOf(copy, member, area, theme, fallback, name, data));
		const unitsOf = (value: number): number => (value * EMU_PER_POINT) / EMU_PER_UNIT;
		const bounds = { x: unitsOf(area.x), y: unitsOf(area.y), width: unitsOf(area.width), height: unitsOf(area.height) };
		const { id, shape } = insertShape(session, sheetId, { type: PICTURE_FRAME, bounds: { x: 0, y: 0, width: 1, height: 1 }, name, props: [[PROP.protection, 0x1ff0100], [PROP.pictureIndex, picture], [959, 0x20000]] });
		setShapeFlags(shape, shapeFlags(shape) | (place.flipH ? FSP.flipH : 0) | (place.flipV ? FSP.flipV : 0));
		storeRotation(shape, place.rotation);
		writeAnchor(shape, storedFrame(shape, bounds), false);
		const description = identity && attribute(identity, 'descr');
		if (description) setTextProp(shape, PROP.description, description);
		const checked = new ShapeCopy(packageOf(bytes, member, group.part!, id));
		checked.setPictureFrame(bounds);
		checked.store(shape, true);
		const link = child(identity, 'a:hlinkClick');
		const target = link && attribute(link, 'r:id') ? checked.target(attribute(link, 'r:id')!) : undefined;
		if (target && /^(?:https?|mailto):/i.test(target)) writeShapeLink(session, shape, { type: 'url', url: target }, 'click');
		return id;
	});
	const added = units.splice(units.length - ids.length, ids.length);
	units.splice(at, 1, ...added);
	releasePictures(session.editDocument(), [found.shape]);
	forgetShapes(session.editDocument(), sheet, 1);
	return ids;
}
