/**
 * ActiveX controls of other libraries than Microsoft Forms. Each writes its
 * state in a form of its own, so the caller passes the streams that such a
 * control wrote, and a picture of it. The storage is as Word 16 writes one: the
 * streams of the control, its name and the object information.
 *
 * @module doc-edit-other-controls
 */
import { checkName, freeName, INFO, OCX_NAME } from './doc-edit-controls.js';
import { refuse } from './doc-edit-error.js';
import { embedStorage, putStorage, setPreview } from './doc-edit-objects.js';
import type { EditOutcome } from './doc-edit-ops.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import type { DocOleObject } from './doc-objects-types.js';
import { isPool, poolNodes } from './doc-ole-storage.js';
import { listCompoundFile } from './ole2-tree-write.js';
import type { CompoundFileNode } from './ole2-tree-write.js';
import { controlType } from './ppt/edit/form-controls.js';

/** Streams of a control by name, as the control itself wrote them. Bytes alone are its stream `Contents`. */
export type DocControlStreams = Uint8Array | Readonly<Record<string, Uint8Array>>;
export interface DocControlState {
	/** Class identifier with braces, such as `{6BF52A52-394A-11D3-B153-00C04F79FAA6}`. */
	readonly classId: string;
	readonly streams: Readonly<Record<string, Uint8Array>>;
}
export interface DocOtherControlOptions extends DocNewPictureOptions {
	readonly classId: string;
	/** Such as `WMPlayer.OCX.7`. */
	readonly progId: string;
	readonly state: DocControlStreams;
	/** Picture shown until Word draws the control. */
	readonly preview: Uint8Array;
	/** Name by which macros know the control. */
	readonly name?: string | undefined;
}

const MAX_STREAMS = 64, MAX_STATE = 64 * 1024 * 1024;
const CLASS_ID = /^\{?([\da-f]{8})-([\da-f]{4})-([\da-f]{4})-([\da-f]{4})-([\da-f]{12})\}?$/iu;
const swap = (hex: string): string => hex.match(/../gu)!.reverse().join('');

/** Class identifier as hexadecimal digits in stored order. */
function classHex(classId: unknown): string {
	const [, a, b, c, d, e] = (typeof classId === 'string' && CLASS_ID.exec(classId)) || refuse('invalid-class-id');
	return `${swap(a!)}${swap(b!)}${swap(c!)}${d}${e}`.toLowerCase();
}
const hexOf = (bytes: Uint8Array): string => Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
function classText(clsid: Uint8Array): string {
	const h = hexOf(clsid).toUpperCase();
	return `{${swap(h.slice(0, 8))}-${swap(h.slice(8, 12))}-${swap(h.slice(12, 16))}-${h.slice(16, 20)}-${h.slice(20)}}`;
}

/** Streams of the storage that are Word's: class, information, name and pictures. */
const OWN = new Set(['\u0001COMPOBJ', '\u0003OBJINFO', '\u0003OCXNAME', '\u0003PRINT', '\u0003EPRINT', '\u0003META', '\u0003PIC', '\u0003LINKINFO']);

function checkStreams(state: DocControlStreams): CompoundFileNode[] {
	if (state === null || typeof state !== 'object') return refuse('invalid-control-state');
	const entries = state instanceof Uint8Array ? [['Contents', state] as const] : Object.entries(state);
	const names = new Set<string>();
	let total = 0;
	for (const [name, data] of entries) {
		const key = name.toUpperCase();
		if (!name || name.length > 31 || /[/\\:!\0]/u.test(name) || !(data instanceof Uint8Array) || names.has(key) || OWN.has(key)) refuse('invalid-control-state');
		names.add(key);
		total += data.length;
	}
	if (!entries.length || entries.length > MAX_STREAMS || total > MAX_STATE) refuse('invalid-control-state');
	return entries.map(([name, data]) => ({ path: [name], data: data.slice() }));
}

function stored(document: Uint8Array, object: DocOleObject): { clsid: Uint8Array; nodes: CompoundFileNode[] } | undefined {
	const { nodes } = listCompoundFile(document);
	const clsid = nodes.find((n) => n.path.length === 2 && isPool(n) && n.path[1] === object.storageName)?.clsid;
	const own = poolNodes(nodes, object.storageName);
	// The name of a control is what sets its storage apart from that of an embedded object.
	return clsid && !object.linked && own.some((n) => n.path[0]!.toUpperCase() === OCX_NAME) ? { clsid, nodes: own } : undefined;
}

/** What a control stores, whatever library it is from; undefined for other objects. */
export function readControlState(document: Uint8Array, object: DocOleObject): DocControlState | undefined {
	const found = stored(document, object);
	if (!found) return undefined;
	const streams = found.nodes.flatMap((n) => (n.path.length === 1 && n.data && !OWN.has(n.path[0]!.toUpperCase()) ? [[n.path[0]!, n.data.slice()] as const] : []));
	return Object.freeze({ classId: classText(found.clsid), streams: Object.freeze(Object.fromEntries(streams)) });
}

export function insertOtherControl(src: EditSource, at: number, options: DocOtherControlOptions): EditOutcome {
	const { classId, progId, state, preview, name, ...size } = options;
	const id = classHex(classId);
	if (typeof progId !== 'string' || !/^[A-Za-z][\w.]{0,38}$/u.test(progId)) refuse('invalid-prog-id');
	if (controlType(progId) || controlType(undefined, id)) refuse('forms-control');
	if (!(preview instanceof Uint8Array)) refuse('control-needs-preview');
	const title = name === undefined ? freeName(src, progId.split('.')[0]!.replace(/\W/gu, '')) : checkName(name);
	const label = new Uint8Array(title.length * 2 + 2);
	for (let i = 0; i < title.length; i++) label.set([title.charCodeAt(i) & 255, title.charCodeAt(i) >> 8], i * 2);
	const storage = {
		clsid: Uint8Array.from(id.match(/../gu)!, (b) => Number.parseInt(b, 16)),
		nodes: [{ path: ['\u0003ObjInfo'], data: INFO }, { path: ['\u0003OCXNAME'], data: label }, ...checkStreams(state)],
	};
	return embedStorage(src, at, storage, { text: ` CONTROL ${progId} \\s `, type: 0x57 }, preview, size);
}

/** Replace streams of a control of another library; streams that are not named stay. */
export function writeControlState(src: EditSource, object: DocOleObject, state: DocControlStreams, preview: Uint8Array | undefined): EditOutcome {
	const found = stored(src.base, object) ?? refuse('not-a-control');
	if (controlType(object.progId, hexOf(found.clsid)) || controlType(undefined, hexOf(found.clsid))) refuse('forms-control');
	const next = checkStreams(state);
	const nodes = [...found.nodes];
	for (const stream of next) {
		const key = stream.path[0]!.toUpperCase();
		const old = nodes.findIndex((n) => n.path.length === 1 && n.path[0]!.toUpperCase() === key);
		if (old >= 0 && !nodes[old]!.data) refuse('invalid-control-state');
		if (old < 0) nodes.push(stream);
		else nodes[old] = { ...nodes[old]!, data: stream.data! };
	}
	const base = putStorage(src, object.storageName, { clsid: found.clsid, nodes });
	return chain(src, [
		(s) => ({ bytes: writeEdit({ ...s, base }, { tables: new Map() }), text: s.ctx.text, moves: [], base }),
		...(preview ? [(s: EditSource) => setPreview(s, s.objects.oleObjects.find((o) => o.storageName === object.storageName) ?? refuse('stale-object'), preview, {})] : []),
	]);
}
