/**
 * New OOXML copies for shapes that have none, made from their binary records.
 * They carry what the binary format has no value for: a round gradient, and a
 * pattern that PowerPoint lists as a pattern instead of a texture.
 *
 * @module ppt/ooxml/copy-writer
 */

import { OA, RT } from '../record-types.js';
import { childOf, type PptNode } from '../edit/record-node.js';
import type { EditSession } from '../edit/session.js';
import { inheritedProp } from '../edit/shape-colors.js';
import { readLine, type PptFillChange, type PptFillFormat } from '../edit/shape-format.js';
import { getProp, getTextProp, hasMirror, PROP, propertyTexts } from '../edit/shape-props.js';
import { FSP, placementOf, rotationOf, shapeFlags, shapeIdOf, type FoundShape } from '../edit/shape-tree.js';
import { PptEditRefusal, refuse, TextBody } from '../edit/text-body.js';
import { drawing } from './drawing-xml.js';
import { geometryXml } from './geometry-xml.js';
import { copyOf, guarded, PICTURE_FRAME, ShapeCopy } from './shape-copy.js';
import { fillChange, isRound, type Lineage } from './sync.js';
import { writeTextXml } from './text-xml.js';
import { element, writeXml, type XmlElement } from './xml.js';
import { ZipPackage } from './zip.js';

const PRESENTATION = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const RELATIONS = 'http://schemas.microsoft.com/office/2006/relationships/';
const TYPES = `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/drs/shapexml.xml" ContentType="application/vnd.ms-office.DrsShape+xml"/><Override PartName="/drs/downrev.xml" ContentType="application/vnd.ms-office.DrsDownRev+xml"/></Types>`;
const ROOTS = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${RELATIONS}downRev" Target="drs/downrev.xml"/><Relationship Id="rId1" Type="${RELATIONS}shapeXml" Target="drs/shapexml.xml"/></Relationships>`;
/** PowerPoint takes empty checksums for any records. Animations and links name a shape by the number given here. */
const checks = (id: number): string => `${HEAD}<a:downRevStg xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" shapeCheckSum="" textCheckSum="" shapeId="${id}" fHybridRaster="0" ver="1"/>`;

const within = (id: number, first: number, last: number): boolean => id >= first && id <= last;
/** Text box, outline, fill and line, and settings without a look: links between shapes, names, wrapping and flags. */
const expressible = (id: number): boolean =>
	id === PROP.rotation || within(id, 127, 139) || id === PROP.textFlags || within(id, 320, 383) || within(id, PROP.fillType, PROP.fillFlags) || within(id, PROP.lineColor, PROP.lineFlags) || within(id, 768, 959);
/** Shadow, with its switch in the last property. */
const [SHADOW, SHADOW_FLAGS] = [512, 575];
const [ANCHORS, FLOWS] = [['t', 'ctr', 'b', 't', 'ctr', 'b'], ['horz', 'eaVert', 'vert270', 'vert', 'horz', 'horz']];
const TEXT_WRAP = 133;

function frameXml(chain: readonly PptNode[]): XmlElement {
	const value = (id: number, fallback: number): number => (inheritedProp(chain, id) ?? fallback) | 0;
	const anchor = value(PROP.textAnchor, 0);
	const fits = (value(PROP.textFlags, 0) & 0x20002) === 0x20002;
	return drawing('a:bodyPr', {
		vert: FLOWS[value(PROP.textFlow, 0)] ?? 'horz',
		wrap: value(TEXT_WRAP, 0) === 2 ? 'none' : 'square',
		lIns: value(PROP.marginLeft, 91440), tIns: value(PROP.marginTop, 45720), rIns: value(PROP.marginRight, 91440), bIns: value(PROP.marginBottom, 45720),
		anchor: ANCHORS[anchor] ?? 't',
		anchorCtr: anchor >= 3 && anchor <= 5 ? 1 : 0,
	}, [element(fits ? 'a:spAutoFit' : 'a:noAutofit')]);
}
const textOf = (shape: PptNode): string => {
	const box = childOf(shape, OA.ClientTextbox);
	const header = box?.children && childOf(box, RT.TextHeaderAtom);
	return box && header ? new TextBody(box, header).text : '';
};

/** Give a shape a copy that says the same as its records. Refuses what a copy made here would lose. */
export function addCopy(session: EditSession, found: FoundShape, lineage: (found: FoundShape) => ReturnType<Lineage>): void {
	const { shape } = found;
	const flags = shapeFlags(shape);
	const type = childOf(shape, OA.FSP)!.instance;
	if (flags & (FSP.group | FSP.connector | FSP.ole | FSP.background | FSP.patriarch) || type === PICTURE_FRAME) refuse('Only a plain shape can get an OOXML copy');
	const data = childOf(shape, OA.ClientData);
	if (data?.children && childOf(data, RT.OEPlaceholderAtom)) refuse('A placeholder cannot get an OOXML copy');
	const shadow = ((getProp(shape, SHADOW_FLAGS) ?? 0) & 0x20002) === 0x20002;
	for (const id of propertyTexts(shape).keys()) if (!expressible(id) && (shadow || !within(id, SHADOW, SHADOW_FLAGS))) refuse(`An OOXML copy made here cannot express property ${id}`);
	const { chain } = lineage(found);
	const frame = placementOf(found)?.frame ?? refuse('PPT shape has no decoded anchor');
	const emu = (value: number): number => Math.round(value * 1587.5);
	const look = readLine(chain);
	const body = element('p:txBody', {}, [frameXml(chain), drawing('a:lstStyle'), drawing('a:p')]);
	const root = element('p:sp', { 'xmlns:p': PRESENTATION }, [
		element('p:nvSpPr', {}, [element('p:cNvPr', { id: shapeIdOf(shape), name: getTextProp(shape, PROP.name) ?? '', descr: getTextProp(shape, PROP.description) }), element('p:cNvSpPr'), element('p:nvPr')]),
		element('p:spPr', {}, [drawing('a:xfrm', {}, [element('a:off', { x: emu(frame.x), y: emu(frame.y) }), element('a:ext', { cx: emu(frame.width), cy: emu(frame.height) })]), geometryXml(shape, frame)]),
		body,
	]);
	const text = textOf(shape);
	if (text && !/[\0-\x08\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) writeTextXml(body, text);
	const encode = (source: string): Uint8Array => new TextEncoder().encode(source);
	const package_ = new ZipPackage();
	for (const [name, source] of [['[Content_Types].xml', TYPES], ['_rels/.rels', ROOTS], ['drs/shapexml.xml', writeXml({ before: HEAD, root, after: '' })], ['drs/downrev.xml', checks(shapeIdOf(shape))]] as const) package_.set(name, encode(source));
	guarded(() => {
		const copy = new ShapeCopy(package_.serialize());
		copy.setOrientation(rotationOf(shape), (flags & FSP.flipH) !== 0, (flags & FSP.flipV) !== 0);
		copy.setFill(fillChange(session, found, lineage));
		copy.setLine(look.visible ? { color: look.color ?? refuse('OOXML copy cannot follow a computed colour'), opacity: look.opacity, widthPoints: look.widthPoints, dash: look.dash, ...(look.start ? { start: look.start } : {}), ...(look.end ? { end: look.end } : {}) } : { visible: false });
		copy.store(shape, true);
	});
}
/**
 * Give a shape a copy when its new fill needs one. Without it a round gradient would be
 * another one, while a pattern still looks right, so only the first has to succeed.
 */
export function copyFill(session: EditSession, found: FoundShape, { gradient, pattern }: PptFillChange, lineage: (found: FoundShape) => ReturnType<Lineage>): void {
	const round = gradient?.shape === 'circle';
	if (!session.updateMirrors || !(round || pattern) || [found.shape, ...found.groups].some(hasMirror)) return;
	try {
		addCopy(session, found, lineage);
	} catch (error) {
		if (round || !(error instanceof PptEditRefusal)) throw error;
	}
}
/** A fill of the records, with the name of a round gradient where the copy has one. */
export function roundFill(session: EditSession, shape: PptNode, fill: PptFillFormat): PptFillFormat {
	if (!session.updateMirrors || fill.gradient?.shape !== 'rectangular' || !hasMirror(shape)) return fill;
	const copy = copyOf(shape);
	return copy?.kind === 'shape' && isRound(copy) ? Object.freeze({ ...fill, gradient: Object.freeze({ ...fill.gradient, shape: 'circle' as const }) }) : fill;
}
