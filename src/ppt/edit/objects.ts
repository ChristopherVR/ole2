/**
 * Embedded and linked objects, sounds and movies ([MS-PPT] 2.10). A shape
 * names its object by identifier; the document describes it, and an embedded
 * one keeps its file in a persist object of its own.
 *
 * @module ppt/edit/objects
 */

import { CfbDocument } from '../../cfb-document.js';
import { DocInflateError, inflateZlib } from '../../doc-inflate.js';
import { Ole2ParseError } from '../../ole2-parser-types.js';
import { buildOle2 } from '../../ole2-parser-write.js';
import { UnsupportedOle2EditError } from '../../ole2-document-base.js';
import { drawObjectPicture } from '../../object-picture/index.js';
import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { buildOle10Native, buildPackageStorage } from '../writer/ole-writer.js';
import { changeControl, controlClass, controlType, drawControl, isControlType, newControl, readControl, type PptControl, type PptControlChange } from './form-controls.js';
import { externalObjects, insertClientRecord, clientData, newExternalId } from './links.js';
import { LINK_CLASS, readLinkPath, writeLinkPath } from './ole-links.js';
import { LIST_MASTERS, LIST_NOTES, LIST_SLIDES, listEntries } from './outline.js';
import { addStoredPicture } from './pictures.js';
import { atom, childOf, childrenOf, cloneNode, container, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { insertShape } from './shape-insert.js';
import { getProp, PROP, setProps } from './shape-props.js';
import type { Rect } from './shape-tree.js';
import { refuse } from './text-body.js';

const TYPES = {
	embedded: RT.ExternalOleEmbed,
	linked: 0x0fce,
	control: 0x0fee,
	movie: 0x1006,
	mciMovie: 0x1007,
	midi: 0x100d,
	cdAudio: 0x100e,
	sound: 0x100f,
	linkedSound: 0x1010,
} as const;
export type PptObjectKind = keyof typeof TYPES;
const RT_LINK = 0x0fd1;
const RT_CONTROL = 0x0ffb;
const RT_VIDEO = 0x1005;
const RT_SOUND_ATOM = 0x1013;
const RT_SOUND = 0x07e6;
const RT_VBA_INFO = 0x0400;
const RT_SOUND_DATA = 0x07e7;
/** Shape property that repeats the object identifier. */
const PICTURE_ID = 267;
const OLE_SHAPE = 0x10;
const PICTURE_FRAME = 75;
const HOST_CONTROL = 201;
const MAX_STORAGE = 256 * 1024 * 1024;
const NATIVE = '\u0001Ole10Native';
const PACKAGE = 'Package';

const isCompound = (bytes: Uint8Array): boolean => bytes.length >= 512 && viewOf(bytes).getUint32(0) === 0xd0cf11e0;
const isZip = (bytes: Uint8Array): boolean => bytes.length > 4 && viewOf(bytes).getUint32(0) === 0x504b0304;
const isWave = (bytes: Uint8Array): boolean =>
	bytes.length >= 44 && viewOf(bytes).getUint32(0) === 0x52494646 && viewOf(bytes).getUint32(8) === 0x57415645;

export function objectRef(shape: PptNode): PptNode | undefined {
	const client = childOf(shape, OA.ClientData);
	const node = client && childOf(client, RT.ExternalObjectRefAtom);
	return node?.data?.length === 4 ? node : undefined;
}
export const refId = (shape: PptNode): number | undefined => {
	const node = objectRef(shape);
	return node && viewOf(node.data!).getUint32(0, true);
};
/** Record inside an object's container that holds its identifier. */
function identity(object: PptNode): { node: PptNode; at: number } | undefined {
	for (const { node } of walk(object)) {
		if (node.type === RT.ExternalOleObjectAtom && node.data?.length === 24) return { node, at: 8 };
		if (node.type === RT.ExternalMediaAtom && node.data?.length === 8) return { node, at: 0 };
	}
	return undefined;
}
export const kindOf = (object: PptNode): PptObjectKind | undefined => (Object.keys(TYPES) as PptObjectKind[]).find((kind) => TYPES[kind] === object.type);
function findObject(document: PptNode, id: number): PptNode | undefined {
	const list = childOf(document, RT.ExternalObjectList);
	return list?.children?.find((node) => {
		const own = kindOf(node) && identity(node);
		return own && viewOf(own.node.data!).getUint32(own.at, true) === id;
	});
}
export const objectOf = (document: PptNode, shape: PptNode): PptNode | undefined => {
	const id = refId(shape);
	return id === undefined ? undefined : findObject(document, id);
};
const oleAtom = (object: PptNode): PptNode | undefined => {
	const node = childOf(object, RT.ExternalOleObjectAtom);
	return node?.data?.length === 24 ? node : undefined;
};
const text = (node: PptNode | undefined): string | undefined => {
	if (!node?.data) return undefined;
	const view = viewOf(node.data);
	let value = '';
	for (let at = 0; at + 1 < node.data.length; at += 2) value += String.fromCharCode(view.getUint16(at, true));
	return value;
};
const pathNode = (object: PptNode): PptNode | undefined => {
	const kind = kindOf(object);
	if (kind === 'movie' || kind === 'mciMovie') {
		const video = childOf(object, RT_VIDEO);
		return video && childOf(video, RT.CString);
	}
	return kind === 'midi' || kind === 'linkedSound' ? childOf(object, RT.CString) : undefined;
};

export interface ObjectInfo {
	kind: PptObjectKind;
	progId?: string;
	typeName?: string;
	showAsIcon: boolean;
	path?: string;
}
/** Class and name of the application of an OLE object. */
export function describeClass(object: PptNode): { kind: PptObjectKind; progId?: string; typeName?: string } {
	const [progId, typeName] = oleAtom(object) ? [text(childOf(object, RT.CString, 2)), text(childOf(object, RT.CString, 3))] : [];
	return { kind: kindOf(object)!, ...(progId ? { progId } : {}), ...(typeName ? { typeName } : {}) };
}
export function describeObject(session: EditSession, object: PptNode): ObjectInfo {
	const ole = oleAtom(object);
	const link = linkStream(session, object)?.stream;
	const path = link ? readLinkPath(link) : text(pathNode(object));
	return {
		...describeClass(object),
		showAsIcon: ole !== undefined && viewOf(ole.data!).getUint32(0, true) === 4,
		...(path === undefined ? {} : { path }),
	};
}
const LINK = '\u0001Ole';
function linkStream(session: EditSession, object: PptNode): { file: CfbDocument; stream: Uint8Array } | undefined {
	const storage = kindOf(object) === 'linked' ? readStorage(session, object) : undefined;
	const file = storage && open(storage);
	const stream = file && streamOf(file, LINK);
	return stream && { file, stream };
}
export const checkMediaPath = (path: string): string =>
	typeof path !== 'string' || !path || path.length > 1024 || /[\0-\x1f]/.test(path) ? refuse('File path must be a nonempty string without control characters') : path;
export function setObjectPath(session: EditSession, shape: PptNode, path: string): void {
	const object = objectOf(session.editDocument(), shape);
	const link = object && linkStream(session, object);
	if (link) {
		link.file.stream([LINK]).bytes = writeLinkPath(checkMediaPath(path), link);
		writeStorage(session, object, link.file.serialize());
		return;
	}
	const node = object && pathNode(object);
	if (!node) refuse('Object is not linked to a file');
	node.data = new ByteWriter().utf16(checkMediaPath(path)).toBytes();
}

/** Persist object that keeps an embedded object's file. */
function storageId(session: EditSession, object: PptNode): number | undefined {
	const ole = oleAtom(object);
	const id = ole && viewOf(ole.data!).getUint32(16, true);
	return id && session.has(id) && session.read(id).type === RT.ExternalOleObjectStg ? id : undefined;
}
export function readStorage(session: EditSession, object: PptNode): Uint8Array | undefined {
	const id = storageId(session, object);
	return id === undefined ? undefined : storedBytes(session.read(id));
}
/** Compound file in a persist object, which can be compressed. */
export function storedBytes(node: PptNode): Uint8Array | undefined {
	if (!node.data) return undefined;
	if (node.instance !== 1) return new Uint8Array(node.data);
	if (node.data.length < 6) return undefined;
	const size = viewOf(node.data).getUint32(0, true);
	if (size > MAX_STORAGE) refuse('Embedded object exceeds the supported size');
	// PowerPoint flushes this data without closing it.
	try {
		const data = inflateZlib(node.data.subarray(4), size, true);
		if (data.length === size) return data;
	} catch (error) {
		if (!(error instanceof DocInflateError)) throw error;
	}
	return refuse('Embedded object is damaged');
}
export function open(storage: Uint8Array): CfbDocument | undefined {
	if (!isCompound(storage)) return undefined;
	try {
		return new CfbDocument(storage);
	} catch (error) {
		if (error instanceof Ole2ParseError || error instanceof UnsupportedOle2EditError) return undefined;
		throw error;
	}
}
export const streamOf = (file: CfbDocument, name: string): Uint8Array | undefined => {
	const entry = file.root.children.find((item) => item.name === name);
	return entry && 'bytes' in entry ? entry.bytes : undefined;
};
interface NativeFile {
	name: string;
	data: Uint8Array;
}
/** File inside an Ole10Native stream, which the Windows packager writes. */
function readNative(stream: Uint8Array): NativeFile | undefined {
	const view = viewOf(stream);
	let at = 6;
	const strings: string[] = [];
	for (let i = 0; i < 2; i++) {
		const end = stream.indexOf(0, at);
		if (end < 0) return undefined;
		strings.push(Array.from(stream.subarray(at, end), (code) => String.fromCharCode(code)).join(''));
		at = end + 1;
	}
	if (at + 8 > stream.length) return undefined;
	at += 8 + view.getUint32(at + 4, true);
	if (at + 4 > stream.length) return undefined;
	const size = view.getUint32(at, true);
	at += 4;
	if (size > stream.length - at) return undefined;
	const data = new Uint8Array(stream.subarray(at, at + size));
	at += size;
	// Unicode copies of the path, the name and the file name may follow.
	const wide: string[] = [];
	while (wide.length < 3 && at + 4 <= stream.length) {
		const length = view.getUint32(at, true);
		at += 4;
		if (length * 2 > stream.length - at) break;
		wide.push(Array.from({ length }, (_, i) => String.fromCharCode(view.getUint16(at + i * 2, true))).join(''));
		at += length * 2;
	}
	return { name: wide[1] ?? strings[0]!, data };
}

export interface PptObjectFile {
	/** 'compound' for a binary Office file or another application's storage, 'zip' for OOXML, 'wave' for sound, 'file' for anything else. */
	readonly type: 'compound' | 'zip' | 'wave' | 'file';
	readonly name?: string;
	readonly data: Uint8Array;
}
const typeOf = (data: Uint8Array): PptObjectFile['type'] => (isCompound(data) ? 'compound' : isZip(data) ? 'zip' : isWave(data) ? 'wave' : 'file');

function soundOf(document: PptNode, object: PptNode): { list: PptNode; sound: PptNode; id: number } | undefined {
	const data = childOf(object, RT_SOUND_ATOM)?.data;
	const id = data && data.length >= 8 ? viewOf(data).getUint32(0, true) : undefined;
	const list = childOf(document, RT.SoundCollection);
	const sound = list?.children?.find((node) => node.type === RT_SOUND && Number(text(childOf(node, RT.CString, 2))) === id);
	return list && sound && id !== undefined ? { list, sound, id } : undefined;
}
/** The embedded file of an object; undefined for links and unreadable storage. */
export function readObjectFile(session: EditSession, object: PptNode): PptObjectFile | undefined {
	if (kindOf(object) === 'sound') {
		const sound = soundOf(session.document, object)?.sound;
		const data = sound && childOf(sound, RT_SOUND_DATA)?.data;
		const name = sound && text(childOf(sound, RT.CString, 0));
		return data && Object.freeze({ type: typeOf(data), ...(name ? { name } : {}), data: new Uint8Array(data) });
	}
	const storage = kindOf(object) === 'linked' ? undefined : readStorage(session, object);
	return storage && storedFile(storage);
}
/** The file inside the storage of an embedded object, in any format. */
export function storedFile(storage: Uint8Array): PptObjectFile {
	const file = open(storage);
	const packed = file && streamOf(file, PACKAGE);
	if (packed) return Object.freeze({ type: typeOf(packed), data: packed });
	const native = file && streamOf(file, NATIVE);
	const inner = native && readNative(native);
	if (inner) return Object.freeze({ type: typeOf(inner.data), name: inner.name, data: inner.data });
	return Object.freeze({ type: typeOf(storage), data: storage });
}

const rootEntry = (file: Uint8Array): number => {
	const view = viewOf(file);
	const size = 1 << view.getUint16(30, true);
	return (view.getUint32(48, true) + 1) * size;
};
/** Give a storage the class of the object it replaces, so the same application opens it. */
function withClass(storage: Uint8Array, clsid: Uint8Array): Uint8Array {
	const result = new Uint8Array(storage);
	const at = rootEntry(result) + 80;
	if (at + 16 > result.length) refuse('Replacement has no readable root storage');
	result.set(clsid, at);
	return result;
}
export function writeStorage(session: EditSession, object: PptNode, storage: Uint8Array): void {
	const id = storageId(session, object) ?? refuse('Object has no embedded file');
	const node = session.edit(id, 'Object');
	node.instance = 0;
	node.data = storage;
}
const waveLength = (data: Uint8Array): number => {
	const view = viewOf(data);
	let rate = 0;
	for (let at = 12; at + 8 <= data.length; ) {
		const id = view.getUint32(at);
		const size = view.getUint32(at + 4, true);
		if (id === 0x666d7420 && size >= 16 && at + 20 <= data.length) rate = view.getUint32(at + 16, true);
		if (id === 0x64617461 && rate) return Math.min(0x7fffffff, Math.round((Math.min(size, data.length - at - 8) / rate) * 1000));
		at += 8 + size + (size & 1);
	}
	return refuse('Sound must be a WAV file');
};
export const checkName = (name: string): string =>
	typeof name !== 'string' || !name || name.length > 255 || /[\0-\x1f]/.test(name) ? refuse('File name must be 1 to 255 characters without control characters') : name;

/** Replace the embedded file, keeping the kind of storage the object uses. */
export function replaceObjectFile(session: EditSession, shape: PptNode, data: Uint8Array, name: string | undefined): void {
	if (!(data instanceof Uint8Array) || !data.length) refuse('Replacement must be a nonempty file');
	const bytes = new Uint8Array(data);
	const document = session.editDocument();
	const object = objectOf(document, shape) ?? refuse('Shape has no object');
	if (name !== undefined) checkName(name);
	if (kindOf(object) === 'sound') {
		const { list, sound, id } = soundOf(document, object) ?? refuse('Object has no embedded file');
		if (!isWave(bytes)) refuse('Sound must be a WAV file');
		const length = waveLength(bytes);
		const shared = soundUsers(session, id) > 1;
		const target = shared ? cloneNode(sound) : sound;
		const own = shared ? newSoundId(list) : id;
		childOf(target, RT_SOUND_DATA)!.data = bytes;
		if (name !== undefined) setText(target, 0, name);
		if (shared) {
			setText(target, 2, String(own));
			list.children!.push(target);
		}
		patched(childOf(object, RT_SOUND_ATOM)!, (view) => {
			view.setUint32(0, own, true);
			view.setUint32(4, length, true);
		});
		return;
	}
	const old = readStorage(session, object) ?? refuse('Object has no embedded file');
	writeStorage(session, object, withFile(old, bytes, name));
}
/** The storage of an embedded object with another file in it, stored the same way. */
export function withFile(old: Uint8Array, bytes: Uint8Array, name: string | undefined): Uint8Array {
	if (name !== undefined) checkName(name);
	const file = open(old);
	if (file && streamOf(file, PACKAGE)) {
		if (name !== undefined) refuse('This kind of object has no file name');
		if (!isZip(bytes)) refuse('Object needs an OOXML file');
		file.stream([PACKAGE]).bytes = bytes;
		return file.serialize();
	}
	const native = file && streamOf(file, NATIVE);
	if (file && native) {
		const next = name ?? readNative(native)?.name ?? 'file';
		file.stream([NATIVE]).bytes = buildOle10Native(next, next, bytes);
		return file.serialize();
	}
	if (name !== undefined) refuse('This kind of object has no file name');
	if (!file) {
		return bytes;
	}
	const next = open(bytes) ?? refuse('Object needs a binary compound file');
	const main = file.root.children.map((item) => item.name).filter((item) => !/^[\u0001\u0005]/.test(item));
	if (!next.root.children.some((item) => main.includes(item.name))) refuse('Object needs a file of the same application');
	// Class and link bookkeeping belong to the object, not to the file.
	for (const stream of ['\u0001Ole', '\u0001CompObj']) {
		const own = streamOf(file, stream);
		if (!own) continue;
		if (streamOf(next, stream)) next.stream([stream]).bytes = own;
		else next.createStream([stream], own);
	}
	const clsid = file.root.entry.clsid;
	return clsid.some((byte) => byte) ? withClass(next.serialize(), clsid) : next.serialize();
}
function setText(owner: PptNode, instance: number, value: string): void {
	const node = atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance);
	const old = childOf(owner, RT.CString, instance);
	if (old) owner.children![owner.children!.indexOf(old)] = node;
	else owner.children!.unshift(node);
}
/** Sounds of the presentation; the list comes after the environment record. */
function soundList(document: PptNode): PptNode {
	const existing = childOf(document, RT.SoundCollection);
	if (existing) return existing;
	const list = container(RT.SoundCollection, [atom(RT.SoundCollectionAtom, new Uint8Array(4))], 5);
	const children = document.children!;
	const at = Math.max(...[RT.DocumentAtom, RT.ExternalObjectList, RT.Environment].map((type) => children.findIndex((node) => node.type === type)));
	children.splice(at + 1, 0, list);
	return list;
}
/** Store a WAV file and give its identifier. */
export function addSoundData(session: EditSession, data: Uint8Array, name: string): { id: number; length: number } {
	if (!(data instanceof Uint8Array) || !isWave(data)) refuse('Sound must be a WAV file');
	const bytes = new Uint8Array(data);
	const length = waveLength(bytes);
	const list = soundList(session.editDocument());
	const id = newSoundId(list);
	const string = (instance: number, value: string): PptNode => atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance);
	list.children!.push(container(RT_SOUND, [string(0, checkName(name)), string(1, '.WAV'), string(2, String(id)), atom(RT_SOUND_DATA, bytes)]));
	return { id, length };
}
/** An embedded sound by its identifier. */
export function readSound(document: PptNode, id: number): { name: string; data: Uint8Array } | undefined {
	const sound = childOf(document, RT.SoundCollection)?.children?.find((node) => node.type === RT_SOUND && Number(text(childOf(node, RT.CString, 2))) === id);
	const data = sound && childOf(sound, RT_SOUND_DATA)?.data;
	return data && { name: text(childOf(sound, RT.CString, 0)) ?? '', data: new Uint8Array(data) };
}
/** Drop a sound that nothing plays any more. */
export function releaseSound(session: EditSession, id: number): void {
	const list = childOf(session.document, RT.SoundCollection);
	if (!id || !list || soundUsers(session, id)) return;
	const own = childOf(session.editDocument(), RT.SoundCollection)!;
	own.children = own.children!.filter((node) => node.type !== RT_SOUND || Number(text(childOf(node, RT.CString, 2))) !== id);
}
function newSoundId(list: PptNode): number {
	const seed = childOf(list, RT.SoundCollectionAtom);
	const ids = childrenOf(list, RT_SOUND).map((node) => Number(text(childOf(node, RT.CString, 2))) || 0);
	const id = Math.max(seed?.data?.length === 4 ? viewOf(seed.data).getUint32(0, true) : 0, ...ids) + 1;
	if (seed?.data?.length === 4) patched(seed, (view) => view.setUint32(0, id, true));
	return id;
}

/** Every sheet of the presentation that can hold shapes. */
function sheetIds(session: EditSession): number[] {
	const document = session.document;
	const listed = [LIST_SLIDES, LIST_MASTERS, LIST_NOTES].flatMap((kind) => listEntries(document, kind)).map((entry) => entry.persistId);
	const data = childOf(document, RT.DocumentAtom)?.data;
	const special = data && data.length >= 32 ? [24, 28].map((at) => viewOf(data).getUint32(at, true)) : [];
	return [...new Set([...listed, ...special])].filter((id) => id && session.has(id));
}
/** Places that play a sound: objects, actions, transitions, builds and time nodes. */
function soundUsers(session: EditSession, id: number): number {
	let count = 0;
	const roots = [session.document, ...sheetIds(session).map((sheet) => session.read(sheet))];
	for (const root of roots)
		for (const { node } of walk(root)) {
			const size = node.data?.length ?? 0;
			const at =
				node.type === RT_SOUND_ATOM && size >= 8
					? 0
					: node.type === RT.InteractiveInfoAtom && size >= 16
						? 0
						: node.type === 0x03f9 && size >= 16
							? 4
							: node.type === 0x0ff1 && size >= 28
								? 8
								: undefined;
			if (at !== undefined && viewOf(node.data!).getUint32(at, true) === id) count++;
			// A time node may refer to sounds inside its unparsed tag; keep them then.
			if (node.type === RT.BinaryTagDataBlob && size > 64 && hasSoundTarget(node.data!, id)) count++;
		}
	return count;
}
/** Look for a sound target ([MS-PPT] 2.8.44) in an animation tag. */
function hasSoundTarget(data: Uint8Array, id: number): boolean {
	const view = viewOf(data);
	for (let at = 0; at + 28 <= data.length; at++)
		if (view.getUint16(at + 2, true) === 0x2afb && view.getUint32(at + 4, true) === 20 && view.getUint32(at + 12, true) === 2 && view.getUint32(at + 16, true) === id) return true;
	return false;
}
/** Object files left in earlier saves that neither an object nor the macro project uses. */
export function unusedStorages(session: EditSession): number[] {
	const used = new Set<number>();
	for (const { node } of walk(session.document)) {
		if (node.type === RT.ExternalOleObjectAtom && node.data?.length === 24) used.add(viewOf(node.data).getUint32(16, true));
		if (node.type === RT_VBA_INFO && (node.data?.length ?? 0) >= 4) used.add(viewOf(node.data!).getUint32(0, true));
	}
	return [...session.pkg.directory.keys()].filter((id) => !used.has(id) && session.pkg.object(id).type === RT.ExternalOleObjectStg);
}
/** Drop the objects of removed shapes that nothing else shows. */
export function releaseObjects(session: EditSession, removed: Iterable<PptNode>): void {
	const ids = new Set([...removed].flatMap((shape) => refId(shape) ?? []));
	if (!ids.size) return;
	for (const sheet of sheetIds(session))
		for (const { node } of walk(session.read(sheet)))
			if (node.type === RT.ExternalObjectRefAtom && node.data?.length === 4) ids.delete(viewOf(node.data).getUint32(0, true));
	const document = session.editDocument();
	for (const id of ids) {
		const object = findObject(document, id);
		if (!object) continue;
		const list = childOf(document, RT.ExternalObjectList)!;
		const storage = storageId(session, object);
		const sound = soundOf(document, object);
		list.children = list.children!.filter((node) => node !== object);
		if (storage !== undefined) session.remove(storage);
		if (sound && !soundUsers(session, sound.id)) sound.list.children = sound.list.children!.filter((node) => node !== sound.sound);
	}
}
/** Give shapes copied to the slide `slideId` objects of their own. */
export function copyObjects(session: EditSession, shapes: Iterable<PptNode>, slideId: number): void {
	const document = session.editDocument();
	const copies = new Map<number, number>();
	for (const shape of shapes) {
		const ref = objectRef(shape);
		if (!ref) continue;
		const old = viewOf(ref.data!).getUint32(0, true);
		let id = copies.get(old);
		if (id === undefined) {
			const source = findObject(document, old) ?? refuse('Slide has an object the presentation does not describe');
			const copy = cloneNode(source);
			const storage = storageId(session, source);
			const kind = kindOf(source);
			if ((kind === 'control' || kind === 'embedded') && storage === undefined) refuse('Slide has an object without its data');
			// Controls, and links in some files, name the slide they are on.
			for (const node of copy.children!)
				if (node.data && ((node.type === RT_CONTROL && node.data.length === 4) || (node.type === RT_LINK && node.data.length === 12 && viewOf(node.data).getUint32(0, true))))
					patched(node, (view) => view.setUint32(0, slideId, true));
			const next = newExternalId(document);
			id = next;
			const own = identity(copy)!;
			patched(own.node, (view) => view.setUint32(own.at, next, true));
			if (storage !== undefined) {
				const stored = session.create(cloneNode(session.read(storage)));
				patched(oleAtom(copy)!, (view) => view.setUint32(16, stored, true));
			}
			externalObjects(document).children!.push(copy);
			copies.set(old, id);
		}
		const value = id;
		patched(ref, (view) => view.setUint32(0, value, true));
		if (getProp(shape, PICTURE_ID) === old) setProps(shape, new Map([[PICTURE_ID, value]]));
	}
}

const guid = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../g)!, (byte) => Number.parseInt(byte, 16));
/** Classes of the Office files that can be embedded as they are. */
const OFFICE = [
	{ part: 'xl/workbook', progId: 'Excel.Sheet.12', name: 'Microsoft Excel Worksheet', clsid: guid('3008020000000000c000000000000046') },
	{ part: 'word/document', progId: 'Word.Document.12', name: 'Microsoft Word Document', clsid: guid('9b4c75f4f564404b8af4679732ac0607') },
	{ part: 'ppt/presentation', progId: 'PowerPoint.Show.12', name: 'Microsoft PowerPoint Presentation', clsid: guid('f4554fcf878f474d80bb5808164bb3f8') },
	{ part: 'Workbook', progId: 'Excel.Sheet.8', name: 'Microsoft Excel 97-2003 Worksheet', clsid: guid('2008020000000000c000000000000046') },
	{ part: 'WordDocument', progId: 'Word.Document.8', name: 'Microsoft Word 97 - 2003 Document', clsid: guid('0609020000000000c000000000000046') },
	{ part: 'PowerPoint Document', progId: 'PowerPoint.Show.8', name: 'Microsoft PowerPoint 97-2003 Presentation', clsid: guid('108d81649b4fcf1186ea00aa00b929e8') },
] as const;
const CHART = { progId: 'Excel.Chart.8', name: 'Microsoft Excel Chart', clsid: guid('2108020000000000c000000000000046') };
function hasText(bytes: Uint8Array, value: string): boolean {
	const codes = Array.from(value, (char) => char.charCodeAt(0));
	for (let at = bytes.indexOf(codes[0]!); at >= 0; at = bytes.indexOf(codes[0]!, at + 1)) if (codes.every((code, i) => bytes[at + i] === code)) return true;
	return false;
}
/** Class information stream of a storage ([MS-OLEDS] 2.3.8). */
function compObj(clsid: Uint8Array, name: string, progId: string): Uint8Array {
	const w = new ByteWriter().bytes(guid('0100feff030a0000ffffffff')).bytes(clsid);
	const ansi = (value: string): void => {
		w.u32(value.length + 1).bytes(Uint8Array.from(`${value}\0`, (char) => char.charCodeAt(0)));
	};
	ansi(name);
	w.u32(0);
	ansi(progId);
	return w.u32(0x71b239f4).u32(0).u32(0).u32(0).toBytes();
}

/** Classes by the extension of a linked file; everything else is a package. */
const EXTENSIONS: Readonly<Record<string, (typeof OFFICE)[number]['progId']>> = {
	xlsx: 'Excel.Sheet.12',
	docx: 'Word.Document.12',
	pptx: 'PowerPoint.Show.12',
	xls: 'Excel.Sheet.8',
	doc: 'Word.Document.8',
	ppt: 'PowerPoint.Show.8',
};
const PACKAGE_CLASS = guid('0c00030000000000c000000000000046');

export interface NewObject {
	/** The file to embed, or nothing for a link. */
	data: Uint8Array | undefined;
	/** File to link to, and whether PowerPoint refreshes the picture when it opens the presentation. */
	path: string | undefined;
	autoUpdate: boolean;
	name: string | undefined;
	fileName: string | undefined;
	/** Show a binary workbook as a chart object. */
	chart: boolean;
	/** Drawn from the file when missing. */
	preview: Uint8Array | undefined;
	icon: boolean;
	bounds: Rect;
}
/** Storage and names of a new embedded object. A file no Office application opens itself becomes a package. */
export function newStorage(
	data: Uint8Array,
	options: { fileName?: string | undefined; chart?: boolean },
): { storage: Uint8Array; menu: string; progId: string; name: string } {
	const compound = open(data);
	const known = OFFICE.find(({ part }) => (compound ? compound.root.children.some((item) => item.name === part) : isZip(data) && hasText(data, part)));
	let storage: Uint8Array;
	if (options.chart && known?.progId !== 'Excel.Sheet.8') refuse('A chart object needs a binary Excel workbook');
	if (known && options.fileName === undefined) {
		const { progId, name, clsid } = options.chart ? CHART : known;
		if (compound) {
			if (!compound.root.children.some((item) => item.name === '\u0001CompObj') || options.chart) {
				if (streamOf(compound, '\u0001CompObj')) compound.delete(['\u0001CompObj']);
				compound.createStream(['\u0001CompObj'], compObj(clsid, name, progId));
			}
			storage = withClass(compound.serialize(), clsid);
		} else
			storage = new Uint8Array(
				buildOle2(
					new Map([
						[PACKAGE, data],
						['\u0001CompObj', compObj(clsid, name, progId)],
					]),
					clsid,
				),
			);
		return { storage, menu: options.chart ? 'Chart' : name.replace(/^Microsoft \w+ /, ''), progId, name };
	}
	const file = checkName(options.fileName ?? 'file.bin');
	return { storage: buildPackageStorage(file, file, data), menu: 'Packager Shell Object', progId: PACKAGE, name: PACKAGE };
}
export function addObject(session: EditSession, sheetId: number, input: NewObject): number {
	const { width, height } = input.bounds;
	const options = { ...input, preview: input.preview ?? drawObjectPicture(input, { width: width / 8, height: height / 8 }) };
	if (options.path !== undefined) {
		if (options.data !== undefined || options.fileName !== undefined || options.chart) refuse('An object is either linked with a path or embedded with its data');
		const path = checkMediaPath(options.path);
		const known = OFFICE.find(({ progId }) => progId === EXTENSIONS[/\.(\w+)$/.exec(path)?.[1]?.toLowerCase() ?? '']);
		const { progId, name, clsid } = known ?? { progId: PACKAGE, name: PACKAGE, clsid: PACKAGE_CLASS };
		const storage = new Uint8Array(buildOle2(new Map([[LINK, writeLinkPath(path, { clsid, automatic: options.autoUpdate })]]), LINK_CLASS));
		return showObject(session, sheetId, options, storage, 'linked', { menu: known ? name.replace(/^Microsoft \w+ /, '') : 'Packager Shell Object', progId, name });
	}
	if (!(options.data instanceof Uint8Array) || !options.data.length) refuse('Embedded object needs a nonempty file');
	const { storage, ...labels } = newStorage(new Uint8Array(options.data), options);
	return showObject(session, sheetId, options, storage, 'embedded', labels);
}
interface Labels {
	menu: string;
	progId: string;
	name: string;
}
/** What the new object is to the presentation; the first record of its container depends on it. */
function objectHeader(session: EditSession, sheetId: number, kind: 'embedded' | 'linked' | 'control', autoUpdate = false): PptNode {
	if (kind === 'embedded') return atom(RT.ExternalOleEmbedAtom, new ByteWriter().u32(0).u8(1).u8(0).u8(0).u8(0).toBytes());
	if (kind === 'linked') return atom(RT_LINK, new ByteWriter().u32(0).u32(autoUpdate ? 1 : 3).u32(0).toBytes());
	const slide = listEntries(session.document, LIST_SLIDES).find((entry) => entry.persistId === sheetId) ?? refuse('Controls can only be added to slides');
	return atom(RT_CONTROL, new ByteWriter().u32(slide.id).toBytes());
}
const OBJECT_TYPE = { embedded: 0, linked: 1, control: 2 } as const;
type Shown = Pick<NewObject, 'icon' | 'bounds' | 'name'> & { preview: Uint8Array } & Partial<Pick<NewObject, 'chart' | 'autoUpdate'>>;
function showObject(session: EditSession, sheetId: number, options: Shown, storage: Uint8Array, kind: 'embedded' | 'linked' | 'control', labels: Labels): number {
	const document = session.editDocument();
	const stored = session.create(atom(RT.ExternalOleObjectStg, storage));
	const id = newExternalId(document);
	const string = (instance: number, value: string): PptNode => atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance);
	externalObjects(document).children!.push(
		container(TYPES[kind], [
			objectHeader(session, sheetId, kind, options.autoUpdate),
			atom(
				RT.ExternalOleObjectAtom,
				new ByteWriter()
					.u32(options.icon ? 4 : 1)
					.u32(OBJECT_TYPE[kind])
					.u32(id)
					.u32(options.chart ? 14 : labels.progId.startsWith('Excel') ? 3 : labels.progId.startsWith('Word') ? 2 : 0)
					.u32(stored)
					.u32(0)
					.toBytes(),
				0,
				1,
			),
			string(1, labels.menu),
			string(2, labels.progId),
			string(3, labels.name),
		]),
	);
	const picture = addStoredPicture(session, options.preview);
	const { id: shapeId, shape } = insertShape(session, sheetId, {
		type: kind === 'control' ? HOST_CONTROL : PICTURE_FRAME,
		flags: OLE_SHAPE,
		bounds: options.bounds,
		name: options.name ?? 'Object ',
		props: [
			[PROP.protection, 0x00800080],
			[PROP.pictureIndex, picture],
			[PICTURE_ID, id],
			[PROP.pictureFlags, 0x60000],
			[PROP.fillFlags, 0x100000],
			[PROP.lineFlags, 0x80000],
		],
	});
	insertClientRecord(clientData(shape), atom(RT.ExternalObjectRefAtom, new ByteWriter().u32(id).toBytes()));
	return shapeId;
}

const CONTENTS = 'contents';
function controlOf(session: EditSession, object: PptNode): { type: PptControl['type']; file: CfbDocument; data: Uint8Array } | undefined {
	const type = kindOf(object) === 'control' ? controlType(describeClass(object).progId) : undefined;
	const storage = type && readStorage(session, object);
	const file = storage && open(storage);
	const data = file && streamOf(file, CONTENTS);
	return type && file && data && { type, file, data };
}
/** State of a control of Microsoft Forms; undefined for other objects. */
export function readFormControl(session: EditSession, object: PptNode): PptControl | undefined {
	const found = controlOf(session, object);
	return found && readControl(found.type, found.data);
}
/** Change a control and give the new state. */
export function editFormControl(session: EditSession, shape: PptNode, change: PptControlChange): PptControl {
	const object = objectOf(session.editDocument(), shape);
	const { type, file, data } = (object && controlOf(session, object)) ?? refuse('Shape is not a control of Microsoft Forms');
	const next = changeControl(type, data, change);
	file.stream([CONTENTS]).bytes = next;
	writeStorage(session, object!, file.serialize());
	return readControl(type, next);
}
export function addFormControl(session: EditSession, sheetId: number, type: string, change: PptControlChange, options: { bounds: Rect; name: string | undefined; preview: Uint8Array | undefined }): number {
	if (!isControlType(type)) refuse(`Unknown control type ${String(type)}`);
	const { width, height } = options.bounds;
	const { name, clsid } = controlClass(type);
	const label = `Microsoft Forms 2.0 ${name}`;
	const progId = `Forms.${name}.1`;
	const data = newControl(type, width, height, change);
	const storage = new Uint8Array(
		buildOle2(
			new Map([
				['\u0001CompObj', compObj(guid(clsid), label, progId)],
				[CONTENTS, data],
			]),
			guid(clsid),
		),
	);
	const preview = options.preview ?? drawControl(readControl(type, data), width / 8, height / 8);
	return showObject(session, sheetId, { ...options, name: options.name ?? `${name} `, preview, icon: false }, storage, 'control', { menu: name, progId, name: label });
}

/** Streams of a control by name, as the control itself wrote them. Bytes alone are its stream `Contents`. */
export type PptControlStreams = Uint8Array | Readonly<Record<string, Uint8Array>>;
export interface PptControlState {
	/** Class identifier with braces, such as `{6BF52A52-394A-11D3-B153-00C04F79FAA6}`. */
	readonly classId: string;
	readonly streams: Readonly<Record<string, Uint8Array>>;
}
const MAX_STREAMS = 64;
const CLASS_ID = /^\{?([\da-f]{8})-([\da-f]{4})-([\da-f]{4})-([\da-f]{4})-([\da-f]{12})\}?$/i;
const swap = (hex: string): string => hex.match(/../g)!.reverse().join('');
function classBytes(classId: string): string {
	const [, a, b, c, d, e] = (typeof classId === 'string' && CLASS_ID.exec(classId)) || refuse('Class identifier of a control must look like {6BF52A52-394A-11D3-B153-00C04F79FAA6}');
	return `${swap(a!)}${swap(b!)}${swap(c!)}${d}${e}`.toLowerCase();
}
function classText(clsid: Uint8Array): string {
	const hex = Array.from(clsid, (byte) => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
	return `{${swap(hex.slice(0, 8))}-${swap(hex.slice(8, 12))}-${swap(hex.slice(12, 16))}-${hex.slice(16, 20)}-${hex.slice(20)}}`;
}
/** Streams to store. Names follow the rules of compound files; the class information is not up to the caller. */
function checkStreams(state: PptControlStreams): Map<string, Uint8Array> {
	if (state === null || typeof state !== 'object') refuse('State of a control must be bytes or named streams');
	const entries = state instanceof Uint8Array ? [['Contents', state] as const] : Object.entries(state);
	if (!entries.length || entries.length > MAX_STREAMS) refuse(`A control needs 1 to ${MAX_STREAMS} streams`);
	const names = new Set<string>();
	let total = 0;
	for (const [name, bytes] of entries) {
		if (!name || name.length > 31 || /[/\\:!\0]/.test(name)) refuse('Stream name of a control must be 1 to 31 characters without / \\ : !');
		if (!(bytes instanceof Uint8Array)) refuse(`Stream ${name} of a control must be bytes`);
		if (names.has(name.toUpperCase()) || name.toUpperCase() === '\u0001COMPOBJ') refuse(`Stream ${name} of a control is given twice or written by the library`);
		names.add(name.toUpperCase());
		total += bytes.length;
	}
	if (total > MAX_STORAGE) refuse('State of a control exceeds the supported size');
	return new Map(entries.map(([name, bytes]) => [name, new Uint8Array(bytes)]));
}
function controlFile(session: EditSession, object: PptNode): CfbDocument | undefined {
	const storage = kindOf(object) === 'control' ? readStorage(session, object) : undefined;
	return storage && open(storage);
}
/** What any control stores, whatever library it is from; undefined for other objects. */
export function readControlState(session: EditSession, object: PptNode): PptControlState | undefined {
	const file = controlFile(session, object);
	if (!file) return undefined;
	const streams = file.root.children.flatMap((item) => ('bytes' in item && item.name !== '\u0001CompObj' ? [[item.name, new Uint8Array(item.bytes)] as const] : []));
	return Object.freeze({ classId: classText(file.root.entry.clsid), streams: Object.freeze(Object.fromEntries(streams)) });
}
/** Replace streams of a control of another library; streams that are not named stay. */
export function writeControlState(session: EditSession, shape: PptNode, state: PptControlStreams): void {
	const streams = checkStreams(state);
	const object = objectOf(session.editDocument(), shape);
	const file = (object && controlFile(session, object)) ?? refuse('Shape is not a control');
	if (controlType(describeClass(object!).progId)) refuse('Use setControl for a control of Microsoft Forms');
	for (const [name, bytes] of streams) {
		const old = file.root.children.find((item) => item.name.toUpperCase() === name.toUpperCase());
		if (old && !('bytes' in old)) refuse(`${name} is a storage of the control, not a stream`);
		if (old) file.stream([old.name]).bytes = bytes;
		else file.createStream([name], bytes);
	}
	writeStorage(session, object!, file.serialize());
}
export interface OtherControl {
	classId: string;
	progId: string;
	typeName: string | undefined;
	state: PptControlStreams;
	bounds: Rect;
	name: string | undefined;
	preview: Uint8Array;
}
/** Add a control of any library from the state that the control wrote. */
export function addOtherControl(session: EditSession, sheetId: number, control: OtherControl): number {
	const { progId, typeName = progId, state, ...shown } = control;
	const classHex = classBytes(control.classId);
	if (typeof progId !== 'string' || !/^[A-Za-z][\w.]{0,38}$/.test(progId)) refuse('Program identifier of a control must be like WMPlayer.OCX.7, with at most 39 characters');
	if (controlType(progId) || controlType(undefined, classHex)) refuse('Use a control type for a control of Microsoft Forms');
	if (typeof typeName !== 'string' || !/^[ -~]{1,255}$/.test(typeName)) refuse('Type name of a control must be 1 to 255 ASCII characters');
	if (!(shown.preview instanceof Uint8Array)) refuse('A control of another library needs a preview picture');
	const clsid = guid(classHex);
	const storage = new Uint8Array(buildOle2(new Map([...checkStreams(state), ['\u0001CompObj', compObj(clsid, typeName, progId)]]), clsid));
	return showObject(session, sheetId, { ...shown, name: shown.name ?? 'Control ', icon: false }, storage, 'control', { menu: typeName, progId, name: typeName });
}
