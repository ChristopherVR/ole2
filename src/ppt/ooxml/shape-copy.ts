/**
 * The OOXML copy of a shape (the metroBlob property): a package with the shape
 * as DrawingML and a checksum of the binary records it belongs to.
 *
 * PowerPoint 16 takes position, size, name, alternative text, text and most
 * links from the binary records and everything else from the copy, as long as
 * the checksum still fits. It accepts an empty checksum for any records.
 *
 * @module ppt/ooxml/shape-copy
 */

import { encodePicture } from '../edit/pictures.js';
import type { PptNode } from '../edit/record-node.js';
import type { PptFillChange, PptLineChange } from '../edit/shape-format.js';
import { getComplexProp, PROP, setComplexProp } from '../edit/shape-props.js';
import { FSP, fspOf, shapeFlags, type Rect } from '../edit/shape-tree.js';
import { refuse } from '../edit/text-body.js';
import type { PptLink, PptLinkTrigger, PptShowAction } from '../edit/links.js';
import { drawing, RELATIONSHIPS, SHAPE_ORDER, writeFillXml, writeLineXml } from './drawing-xml.js';
import { placeGeometry } from './geometry-xml.js';
import { readTextXml, writeTextXml } from './text-xml.js';
import type { PptCrop } from '../edit/shape-insert.js';
import { attribute, child, element, elements, parseXml, placeChild, removeChildren, setAttribute, writeXml, XmlError, type XmlDocument, type XmlElement } from './xml.js';
import { ZipError, ZipPackage } from './zip.js';

/** What the OOXML copy of a shape holds. `checksum` belongs to a part of a larger shape that has the copy. */
export type PptOoxmlKind = 'shape' | 'connector' | 'picture' | 'group' | 'table' | 'smartArt' | 'chart' | 'graphicFrame' | 'checksum' | 'other';
export interface PptOoxmlCopy {
	readonly kind: PptOoxmlKind;
	/** Name of the part with the shape, such as 'drs/shapexml.xml'. */
	readonly part?: string;
	/** Namespace of what a graphic frame holds. */
	readonly contentUri?: string;
	readonly parts: readonly string[];
	/** The whole package: a ZIP file. */
	readonly data: Uint8Array;
}

/** Shape type of a picture. */
export const PICTURE_FRAME = 75;
const DOWN_REVISION = '/relationships/downRev';
const PACKAGE_RELATIONSHIPS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const EMU_PER_UNIT = 1587.5;
const JUMPS: Readonly<Record<PptShowAction, string>> = { nextSlide: 'nextslide', previousSlide: 'previousslide', firstSlide: 'firstslide', lastSlide: 'lastslide', lastSlideViewed: 'lastslideviewed', endShow: 'endshow' };
const CONTENT: Readonly<Record<string, PptOoxmlKind>> = { table: 'table', diagram: 'smartArt', chart: 'chart' };
const MIME: Readonly<Record<string, string>> = { png: 'image/png', jpg: 'image/jpeg', bmp: 'image/bmp', emf: 'image/x-emf', wmf: 'image/x-wmf' };

const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

/** Refusals of the edit model instead of package errors. */
export function guarded<T>(read: () => T): T {
	try {
		return read();
	} catch (error) {
		if (error instanceof ZipError || error instanceof XmlError) refuse(`OOXML copy cannot be read: ${error.message}`);
		throw error;
	}
}

/** Elements around the shape: Excel says in them where it stands. */
const WRAPPERS = /:(?:anchor|object|twoCellAnchor|oneCellAnchor|absoluteAnchor|relSizeAnchor|absSizeAnchor)$/;
const WRAPPED = /:(?:sp|cxnSp|pic|grpSp|graphicFrame)$/;
/** The element of the shape itself. */
function shapeElement(root: XmlElement): XmlElement {
	let node = root;
	for (let depth = 0; depth < 3 && WRAPPERS.test(node.name); depth++) {
		const next = elements(node).find((item) => WRAPPED.test(item.name) || WRAPPERS.test(item.name));
		if (!next) break;
		node = next;
	}
	return node;
}
const prefixOf = ({ name }: XmlElement): string => name.slice(0, name.indexOf(':') + 1);

function kindOf(root: XmlElement): { kind: PptOoxmlKind; uri?: string } {
	const prefix = prefixOf(root);
	if (child(root, `${prefix}nvSpPr`)) return { kind: 'shape' };
	if (child(root, `${prefix}nvCxnSpPr`)) return { kind: 'connector' };
	if (child(root, `${prefix}nvPicPr`)) return { kind: 'picture' };
	if (child(root, `${prefix}nvGrpSpPr`)) return { kind: 'group' };
	const data = child(child(root, 'a:graphic'), 'a:graphicData');
	const uri = data && attribute(data, 'uri');
	if (!uri) return { kind: 'other' };
	return { kind: CONTENT[uri.slice(uri.lastIndexOf('/') + 1)] ?? 'graphicFrame', uri };
}

export class ShapeCopy {
	readonly kind: PptOoxmlKind;
	readonly uri: string | undefined;
	readonly part: string | undefined;
	readonly #package: ZipPackage;
	readonly #xml: XmlDocument | undefined;
	readonly #shape: XmlElement | undefined;
	/** Prefix of the elements that stand for the shape: `p:` in a presentation. */
	readonly #prefix: string = 'p:';
	readonly #downRevision: string | undefined;

	constructor(bytes: Uint8Array) {
		this.#package = new ZipPackage(bytes);
		const targets = elements(this.#relationships('_rels/.rels').root).map((item) => ({ type: attribute(item, 'Type') ?? '', target: (attribute(item, 'Target') ?? '').replace(/^\//, '') }));
		this.#downRevision = targets.find((item) => item.type.endsWith(DOWN_REVISION))?.target;
		this.part = targets.find((item) => !item.type.endsWith(DOWN_REVISION))?.target;
		if (!this.part) {
			this.kind = 'checksum';
			return;
		}
		this.#xml = this.#read(this.part);
		this.#shape = shapeElement(this.#xml.root);
		this.#prefix = prefixOf(this.#shape);
		const { kind, uri } = kindOf(this.#shape);
		this.kind = kind;
		this.uri = uri;
	}
	#read(name: string): XmlDocument {
		return parseXml(decode(this.#package.read(name) ?? refuse(`OOXML copy has no part ${name}`)));
	}
	#relationships(name: string): XmlDocument {
		return this.#package.has(name) ? this.#read(name) : { before: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n', root: element('Relationships', { xmlns: PACKAGE_RELATIONSHIPS }), after: '' };
	}
	get parts(): string[] {
		return this.#package.names;
	}
	get root(): XmlElement {
		return this.#shape ?? refuse('OOXML copy holds no shape');
	}
	/** The whole part of the shape. */
	get document(): XmlDocument {
		return this.#xml ?? refuse('OOXML copy holds no shape');
	}
	/** A part of the shape by its local name. */
	section(name: string): XmlElement | undefined {
		return child(this.root, this.#prefix + name);
	}
	/** Non-visual properties: name, alternative text and links. */
	get identity(): XmlElement {
		const holder = elements(this.root).find((item) => item.name.startsWith(`${this.#prefix}nv`));
		return child(holder, `${this.#prefix}cNvPr`) ?? refuse('OOXML copy has no shape properties');
	}
	get properties(): XmlElement {
		return this.section('spPr') ?? refuse('OOXML copy has no shape properties');
	}
	get style(): XmlElement | undefined {
		return this.section('style');
	}
	get line(): XmlElement | undefined {
		return child(this.properties, 'a:ln');
	}

	/** Move and scale the frame like the binary anchor, whose units are 1/576 inch. */
	moveFrame(from: Rect, to: Rect): void {
		const frame = this.#frame();
		const off = child(frame, 'a:off');
		const ext = child(frame, 'a:ext');
		// A placeholder can take its place from the layout; the anchor alone decides then.
		if (!off || !ext) return;
		for (const [at, size, start, extent] of [['x', 'cx', 'x', 'width'], ['y', 'cy', 'y', 'height']] as const) {
			const scale = from[extent] ? to[extent] / from[extent] : 1;
			const position = to[start] * EMU_PER_UNIT + (Number(attribute(off, at)) - from[start] * EMU_PER_UNIT) * scale;
			setAttribute(off, at, Math.round(position));
			setAttribute(ext, size, Math.max(0, Math.round(Number(attribute(ext, size)) * scale)));
		}
	}
	/** Unrotated frame in master units; undefined for a placeholder that takes it from the layout. */
	get place(): Rect | undefined {
		const frame = this.#frame();
		const [off, ext] = [child(frame, 'a:off'), child(frame, 'a:ext')];
		const value = (node: XmlElement, name: string): number => Number(attribute(node, name)) / EMU_PER_UNIT;
		return off && ext && { x: value(off, 'x'), y: value(off, 'y'), width: value(ext, 'cx'), height: value(ext, 'cy') };
	}
	/** Distances of the picture's sides from those of the shape, as shares of its size. */
	get pictureFrame(): { left: number; top: number; right: number; bottom: number } | undefined {
		const offsets = this.#downRevision && this.#package.has(this.#downRevision) ? child(this.#read(this.#downRevision).root, 'a:preciseEffectOffsets') : undefined;
		if (!offsets) return undefined;
		const side = (name: string): number => {
			const node = child(offsets, name);
			const value = node ? Number(attribute(node, 'n')) / Number(attribute(node, 'd')) : 0;
			return Number.isFinite(value) ? value : 0;
		};
		return { left: side('a:l'), top: side('a:t'), right: side('a:r'), bottom: side('a:b') };
	}
	/**
	 * State how far the frame of the picture that stands in lies from the shape itself, as shares
	 * of its size. PowerPoint computes the place of the shape from the binary frame with them.
	 */
	setPictureFrame(frame: Rect): void {
		const { place } = this;
		if (!place || !this.#downRevision) return;
		const revision = this.#read(this.#downRevision);
		removeChildren(revision.root, ['a:preciseEffectOffsets']);
		const side = (name: string, distance: number, size: number): XmlElement => element(name, { n: Math.round(distance * EMU_PER_UNIT), d: Math.max(1, Math.round(size * EMU_PER_UNIT)) });
		revision.root.children.push(element('a:preciseEffectOffsets', {}, [
			side('a:l', frame.x - place.x, place.width),
			side('a:t', frame.y - place.y, place.height),
			side('a:r', frame.x + frame.width - place.x - place.width, place.width),
			side('a:b', frame.y + frame.height - place.y - place.height, place.height),
		]));
		this.#package.set(this.#downRevision, encode(writeXml(revision)));
	}
	#frame(): XmlElement | undefined {
		return this.section('xfrm') ?? child(this.section('spPr') ?? this.section('grpSpPr'), 'a:xfrm');
	}
	get orientation(): { rotation: number; flipH: boolean; flipV: boolean } {
		const frame = this.#frame();
		const on = (name: string): boolean => ['1', 'true'].includes((frame && attribute(frame, name)) ?? '');
		return { rotation: Number((frame && attribute(frame, 'rot')) ?? 0) / 60000, flipH: on('flipH'), flipV: on('flipV') };
	}
	/** `angle` in clockwise degrees. */
	setOrientation(angle: number, flipHorizontal: boolean, flipVertical: boolean): void {
		let frame = this.#frame();
		if (!frame) {
			frame = drawing('a:xfrm');
			placeChild(this.properties, frame, SHAPE_ORDER);
		}
		setAttribute(frame, 'rot', Math.round(angle * 60000) || undefined);
		setAttribute(frame, 'flipH', flipHorizontal ? 1 : undefined);
		setAttribute(frame, 'flipV', flipVertical ? 1 : undefined);
	}
	/** Width and height in EMU; undefined for a placeholder that takes them from the layout. */
	get size(): { width: number; height: number } | undefined {
		const extent = child(this.#frame(), 'a:ext');
		return extent && { width: Number(attribute(extent, 'cx')), height: Number(attribute(extent, 'cy')) };
	}
	setGeometry(geometry: XmlElement): void {
		placeGeometry(this.properties, geometry);
	}
	setFill(change: PptFillChange): void {
		const picture = change.picture ? this.addPicture(change.picture.data) : undefined;
		writeFillXml(this.properties, this.style, change, picture);
	}
	setLine(change: PptLineChange): void {
		const line = this.line ?? drawing('a:ln');
		writeLineXml(line, this.style, change);
		placeChild(this.properties, line, SHAPE_ORDER);
	}
	/** Show another image in the copy of a picture. */
	setPicture(data: Uint8Array): void {
		const image = child(this.section('blipFill'), 'a:blip') ?? refuse('OOXML copy is not a picture');
		image.children = [];
		setAttribute(image, 'r:link', undefined);
		setAttribute(image, 'xmlns:r', RELATIONSHIPS);
		setAttribute(image, 'r:embed', this.addPicture(data));
	}
	/** Fractions of the image cut from each side; undefined for other copies than pictures. */
	get crop(): PptCrop | undefined {
		const image = this.section('blipFill');
		if (!image) return undefined;
		const area = child(image, 'a:srcRect');
		const side = (name: string): number => Number((area && attribute(area, name)) ?? 0) / 100000;
		return { left: side('l'), top: side('t'), right: side('r'), bottom: side('b') };
	}
	setCrop(crop: PptCrop): void {
		const image = this.section('blipFill') ?? refuse('OOXML copy is not a picture');
		const side = (value: number): number | undefined => Math.round(value * 100000) || undefined;
		placeChild(image, drawing('a:srcRect', { l: side(crop.left), t: side(crop.top), r: side(crop.right), b: side(crop.bottom) }), ['a:blip', 'a:srcRect', 'a:tile', 'a:stretch']);
	}
	/** Text that only the copy holds; undefined for shapes without text. */
	get text(): string | undefined {
		const body = this.section('txBody');
		return body && readTextXml(body);
	}
	setText(text: string): void {
		writeTextXml(this.section('txBody') ?? refuse('OOXML copy has no text body'), text);
	}
	setLink(link: PptLink | undefined, trigger: PptLinkTrigger): void {
		const { identity } = this;
		const name = trigger === 'click' ? 'a:hlinkClick' : 'a:hlinkHover';
		identity.children = identity.children.filter((item) => typeof item === 'string' || item.name !== name);
		if (!link) return;
		const common = { 'xmlns:r': RELATIONSHIPS, tooltip: link.tooltip };
		let node: XmlElement;
		if (link.type === 'url') node = drawing(name, { ...common, 'r:id': this.#relate('hyperlink', link.url, true) });
		else if (link.type === 'action') node = drawing(name, { ...common, 'r:id': '', action: `ppaction://hlinkshowjump?jump=${JUMPS[link.action]}` });
		else return refuse('An OOXML copy can take only links to web addresses and show actions');
		placeChild(identity, node, ['a:hlinkClick', 'a:hlinkHover', 'a:extLst']);
	}

	#relate(type: string, target: string, external: boolean, own?: string): string {
		const slash = this.part!.lastIndexOf('/');
		const name = `${this.part!.slice(0, slash + 1)}_rels/${this.part!.slice(slash + 1)}.rels`;
		const list = this.#relationships(name);
		const used = new Set(elements(list.root).map((item) => attribute(item, 'Id')));
		let next = 1;
		while (used.has(`rId${next}`)) next++;
		const id = own ?? `rId${next}`;
		list.root.children.push(element('Relationship', { Id: id, Type: type.includes(':') ? type : `${RELATIONSHIPS}/${type}`, Target: target, TargetMode: external ? 'External' : undefined }));
		this.#package.set(name, encode(writeXml(list)));
		return id;
	}
	/** Name of the part that another one leads to, by its relationship or the end of its type. */
	related(wanted: { readonly id?: string; readonly type?: string }, from = this.part!): string | undefined {
		const slash = from.lastIndexOf('/');
		const folder = from.slice(0, slash + 1);
		const item = elements(this.#relationships(`${folder}_rels/${from.slice(slash + 1)}.rels`).root).find(
			(entry) => attribute(entry, 'TargetMode') !== 'External' && (wanted.id === undefined ? attribute(entry, 'Type')?.endsWith(`/${wanted.type}`) : attribute(entry, 'Id') === wanted.id),
		);
		const target = item && attribute(item, 'Target');
		if (!target) return undefined;
		const steps = (target.startsWith('/') ? target : folder + target).split('/').filter(Boolean);
		return steps.reduce<string[]>((done, step) => (step === '..' ? done.slice(0, -1) : [...done, step]), []).join('/');
	}
	/** Address outside the package that the shape leads to. */
	target(id: string): string | undefined {
		const slash = this.part!.lastIndexOf('/');
		const item = elements(this.#relationships(`${this.part!.slice(0, slash + 1)}_rels/${this.part!.slice(slash + 1)}.rels`).root).find((entry) => attribute(entry, 'Id') === id && attribute(entry, 'TargetMode') === 'External');
		return item && attribute(item, 'Target');
	}
	/** Bytes of an image that a part shows, by its relationship. */
	image(id: string, from = this.part!): Uint8Array | undefined {
		const name = this.related({ id }, from);
		return name === undefined ? undefined : this.#package.read(name);
	}
	/** Another part of the package as XML. */
	open(name: string): XmlDocument {
		return this.#read(name);
	}
	/** Put a changed part back into the package; {@link store} writes it to the shape. */
	replace(name: string, xml: XmlDocument): void {
		this.#package.set(name, encode(writeXml(xml)));
	}
	/** Add a part that the shape leads to. `relation` is the whole type of the relationship. Returns the name of the part. */
	addPart({ id, relation, contentType, name, xml }: { /** Of the relationship; not one like 'rId7'. */ id: string; relation: string; contentType: string; /** Without its number and extension, such as 'drs/diagrams/layout'. */ name: string; xml: XmlDocument }): string {
		let index = 1;
		while (this.#package.has(`${name}${index}.xml`)) index++;
		const part = `${name}${index}.xml`;
		const types = this.#read('[Content_Types].xml');
		types.root.children.push(element('Override', { PartName: `/${part}`, ContentType: contentType }));
		this.#package.set('[Content_Types].xml', encode(writeXml(types)));
		this.replace(part, xml);
		const folder = this.part!.slice(0, this.part!.lastIndexOf('/') + 1);
		this.#relate(relation, folder && part.startsWith(folder) ? part.slice(folder.length) : `/${part}`, false, id);
		return part;
	}
	/** Take a part and what leads to it out of the package. */
	dropPart(name: string): void {
		const slash = this.part!.lastIndexOf('/');
		const list = `${this.part!.slice(0, slash + 1)}_rels/${this.part!.slice(slash + 1)}.rels`;
		const relations = this.#relationships(list);
		relations.root.children = relations.root.children.filter((item) => typeof item === 'string' || attribute(item, 'TargetMode') === 'External' || this.related({ id: attribute(item, 'Id') ?? '' }) !== name);
		this.#package.set(list, encode(writeXml(relations)));
		const types = this.#read('[Content_Types].xml');
		types.root.children = types.root.children.filter((item) => typeof item === 'string' || attribute(item, 'PartName')?.toLowerCase() !== `/${name}`.toLowerCase());
		this.#package.set('[Content_Types].xml', encode(writeXml(types)));
		this.#package.set(name, null);
	}
	/** Add an image and return its relationship. */
	addPicture(data: Uint8Array): string {
		const { extension: format } = encodePicture(data);
		const extension = format === 'dib' ? 'bmp' : format;
		let index = 1;
		while (this.#package.names.some((name) => name.startsWith(`drs/media/image${index}.`))) index++;
		this.#package.set(`drs/media/image${index}.${extension}`, new Uint8Array(data));
		const types = this.#read('[Content_Types].xml');
		if (!elements(types.root).some((item) => item.name === 'Default' && attribute(item, 'Extension')?.toLowerCase() === extension))
			types.root.children.unshift(element('Default', { Extension: extension, ContentType: MIME[extension] ?? refuse('OOXML copy cannot hold this picture') }));
		this.#package.set('[Content_Types].xml', encode(writeXml(types)));
		return this.#relate('image', `${this.part!.startsWith('drs/') ? '' : '/drs/'}media/image${index}.${extension}`, false);
	}

	/**
	 * Write the copy back to its shape. An edit of records that the checksum
	 * covers needs `release`, or PowerPoint drops the copy. `change` edits the part with the checksums, and may still change the shape.
	 */
	store(shape: PptNode, release: boolean, change?: (checks: XmlElement) => void): void {
		setComplexProp(shape, PROP.metroBlob, this.serialize(release, change));
	}
	serialize(release: boolean, change?: (checks: XmlElement) => void): Uint8Array {
		if (release && this.#downRevision) {
			const checks = this.#read(this.#downRevision);
			for (const name of ['shapeCheckSum', 'textCheckSum']) setAttribute(checks.root, name, '');
			change?.(checks.root);
			this.#package.set(this.#downRevision, encode(writeXml(checks)));
		}
		if (this.#xml) this.#package.set(this.part!, encode(writeXml(this.#xml)));
		return this.#package.serialize();
	}
}

/** The copy of a shape, or undefined when it has none. */
export function copyOf(shape: PptNode): ShapeCopy | undefined {
	const bytes = getComplexProp(shape, PROP.metroBlob);
	return bytes && guarded(() => new ShapeCopy(bytes));
}
/**
 * Whether the binary shape is only a stand-in: a picture of the shape, or a
 * group of a picture and a text box. Its look is in the copy alone.
 */
export const isStandIn = (shape: PptNode, copy: ShapeCopy | undefined): boolean =>
	copy !== undefined && ['shape', 'connector', 'picture'].includes(copy.kind) && ((shapeFlags(shape) & FSP.group) !== 0 || fspOf(shape).instance === PICTURE_FRAME);
export function describeCopy(shape: PptNode): PptOoxmlCopy | undefined {
	const bytes = getComplexProp(shape, PROP.metroBlob);
	if (!bytes) return undefined;
	const { kind, part, uri, parts } = guarded(() => new ShapeCopy(bytes));
	return Object.freeze({ kind, ...(part ? { part } : {}), ...(uri ? { contentUri: uri } : {}), parts: Object.freeze(parts), data: bytes.slice() });
}
