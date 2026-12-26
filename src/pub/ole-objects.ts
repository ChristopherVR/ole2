/**
 * Embedded files and links behind a preview picture. The shape owns an object
 * that names a storage of the file by number.
 *
 * @module pub/ole-objects
 */

import { buildOle2 } from '../ole2-parser-write.js';
import { drawObjectPicture } from '../object-picture/index.js';
import { addStoredPicture } from '../ppt/edit/pictures.js';
import { checkMediaPath, newStorage, open, storedFile, streamOf, withFile, type PptObjectFile } from '../ppt/edit/objects.js';
import { LINK_CLASS, readLinkPath, writeLinkPath } from '../ppt/edit/ole-links.js';
import { PROP } from '../ppt/edit/shape-props.js';
import { PO } from './contents.js';
import { baseFields, entryOf, extent, insertShape, nextHandle, putObjects, TYPE } from './edit-shapes.js';
import { FT, longField, numberOf, viewOf } from './fields.js';
import type { Rect } from './geometry.js';
import { objectReference, referenceField, type Reference } from './object-reference.js';
import { readObjectStorage, storageNumbers, withObjectStorage } from './object-storage.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

const LINK = '\u0001Ole';
const COMP_OBJ = '\u0001CompObj';
const OLE_SHAPE = 0x10;
const PICTURE_ID = 267;
const PACKAGE_CLASS = Uint8Array.of(0x0c, 0, 3, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46);

export type PubObjectFile = PptObjectFile;
export interface PubEmbeddedObject {
	readonly kind: 'embedded' | 'linked';
	/** Program that opens the object, such as `Package` or `Excel.Sheet.8`. */
	readonly progId?: string;
	/** File that a linked object shows. */
	readonly path?: string;
	/** The embedded file; undefined for links and storages that cannot be read. */
	readonly file?: PubObjectFile;
}
const referenceOf = (session: PubSession, shape: number): Reference | undefined => {
	const handle = numberOf(session.fields(shape), SHAPE.ole);
	return handle === undefined ? undefined : objectReference(session, handle);
};

/** Name of the program in a CompObj stream ([MS-OLEDS] 2.3.8). */
function progIdOf(stream: Uint8Array | undefined): string | undefined {
	if (!stream || stream.length < 32) return undefined;
	const view = viewOf(stream);
	let at = 28;
	const size = (): number | undefined => {
		if (at + 4 > stream.length) return undefined;
		const value = view.getUint32(at, true);
		at += 4;
		return value;
	};
	const type = size();
	if (type === undefined || type > stream.length - at) return undefined;
	at += type;
	const format = size();
	if (format === undefined) return undefined;
	at += format >= 0xfffffffe ? 4 : Math.min(format, stream.length);
	const length = size();
	if (!length || length > 256 || length > stream.length - at) return undefined;
	return Array.from(stream.subarray(at, at + length), (code) => String.fromCharCode(code)).join('').replace(/\0.*$/s, '') || undefined;
}
export function readOleObject(session: PubSession, shape: number): PubEmbeddedObject | undefined {
	const reference = referenceOf(session, shape);
	if (!reference) return undefined;
	const kind = reference.linked ? 'linked' : 'embedded';
	const storage = readObjectStorage(session.nodes, reference.number);
	const content = storage && open(storage);
	if (!content) return Object.freeze({ kind });
	const progId = progIdOf(streamOf(content, COMP_OBJ));
	const link = reference.linked ? streamOf(content, LINK) : undefined;
	const path = link && readLinkPath(link);
	return Object.freeze({
		kind,
		...(progId ? { progId } : {}),
		...(path ? { path } : {}),
		...(reference.linked ? {} : { file: storedFile(storage) }),
	});
}
function storageOf(session: PubSession, shape: number): { reference: Reference; storage: Uint8Array } {
	const reference = referenceOf(session, shape) ?? refusePub('The shape has no embedded object');
	return { reference, storage: readObjectStorage(session.nodes, reference.number) ?? refusePub('The storage of the object is missing') };
}
/** Put another file in an object, stored the same way as the old one. */
export function replaceObjectFile(session: PubSession, shape: number, data: Uint8Array, name: string | undefined): void {
	const { reference, storage } = storageOf(session, shape);
	if (reference.linked) refusePub('A linked object has no embedded file; change its path');
	if (!(data instanceof Uint8Array) || !data.length) refusePub('Replacement must be a nonempty file');
	session.nodes = withObjectStorage(session.nodes, reference.number, withFile(storage, new Uint8Array(data), name));
}
export function setObjectPath(session: PubSession, shape: number, path: string): void {
	const { reference, storage } = storageOf(session, shape);
	const content = open(storage);
	const stream = content && streamOf(content, LINK);
	if (!reference.linked || !content || !stream) refusePub('Only a linked object has a path');
	content.stream([LINK]).bytes = writeLinkPath(checkMediaPath(path), { stream });
	session.nodes = withObjectStorage(session.nodes, reference.number, content.serialize());
}
/** The next number no storage or shape uses. */
function freeNumber(session: PubSession): number {
	const used = [...session.contents.objects.keys()].flatMap((handle) => objectReference(session, handle)?.number ?? []);
	return [...used, ...storageNumbers(session.nodes)].reduce((next, number) => Math.max(next, number + 1), 0);
}
export interface NewOleObject {
	/** The file to embed. */
	readonly data?: Uint8Array;
	/** File to link to instead. */
	readonly path?: string;
	/** Name of an embedded file that is stored as a package. */
	readonly fileName?: string;
	/** Image that is shown on the page. Drawn with `drawObjectPicture` when left out. */
	readonly preview?: Uint8Array;
}
export function addOleObject(session: PubSession, page: number, frame: Rect, options: NewOleObject): number {
	const { data, path, fileName } = options;
	if ((data === undefined) === (path === undefined)) refusePub('An object is either linked with a path or embedded with its data');
	const drawn = (): Uint8Array => options.preview ?? drawObjectPicture({ data, path, fileName }, { width: frame.width / 12700, height: frame.height / 12700 });
	if (path !== undefined) {
		if (fileName !== undefined) refusePub('Only an embedded file has a file name');
		const stream = writeLinkPath(checkMediaPath(path), { clsid: PACKAGE_CLASS, automatic: false });
		return addStorage(session, page, frame, new Uint8Array(buildOle2(new Map([[LINK, stream]]), LINK_CLASS)), true, drawn());
	}
	if (!(data instanceof Uint8Array) || !data.length) refusePub('An embedded object must be a nonempty file');
	return addStorage(session, page, frame, newStorage(new Uint8Array(data), fileName === undefined ? {} : { fileName }).storage, false, drawn());
}
/** A shape for a storage that is already in the form of a compound file. */
export function addStorage(session: PubSession, page: number, frame: Rect, storage: Uint8Array, linked: boolean, preview: Uint8Array | undefined): number {
	const number = freeNumber(session);
	const picture = preview === undefined ? undefined : addStoredPicture(session.store, preview);
	const handle = insertShape(session, page, {
		type: TYPE.picture,
		object: PO.shape,
		frame,
		flags: OLE_SHAPE,
		properties: [
			[PROP.protection, 0x800080],
			...(picture === undefined ? [] : [[PROP.pictureIndex, picture] as const]),
			[PICTURE_ID, number + 1],
			[383, 0x100000],
			[PROP.fillFlags, 0x100000],
			[PROP.lineFlags, 0x80000],
			[831, 0x100010],
		],
		fields: [...baseFields(259), longField(SHAPE.orientation, 0), longField(SHAPE.ole, nextHandle(session, 1), FT.own), ...extent(frame), longField(0xb7, 0)],
	});
	putObjects(session, [{ handle: nextHandle(session), entry: entryOf(PO.ole, handle, 258, 1), fields: [referenceField({ number, linked })] }]);
	session.nodes = withObjectStorage(session.nodes, number, storage);
	return handle;
}
/** Give the copy of an object a storage of its own. */
export function copyObjectStorage(session: PubSession, handle: number): void {
	const reference = objectReference(session, handle);
	const storage = reference && readObjectStorage(session.nodes, reference.number);
	if (!reference || !storage) return;
	const number = freeNumber(session);
	const object = session.object(handle);
	putObjects(session, [{ handle, entry: object.entry, fields: [referenceField({ ...reference, number })] }]);
	session.nodes = withObjectStorage(session.nodes, number, storage);
}
