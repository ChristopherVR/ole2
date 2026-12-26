/**
 * Embed, replace and delete OLE objects. An object is an EMBED field whose
 * separator names a storage below `ObjectPool` and whose result is a preview
 * picture ([MS-DOC] 2.1.4, sprmCFOle2, sprmCPicLocation).
 *
 * @module doc-edit-objects
 */
import { MAX_SIDE, pictureFile } from './doc-edit-art.js';
import { refuse } from './doc-edit-error.js';
import { removeField, wrapField } from './doc-edit-fields.js';
import { integer } from './doc-edit-format.js';
import { replaceText } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { chosenSize, newRecord, replacePicture } from './doc-edit-pictures.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import { DataStore, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { changeGraph, createGraph } from './doc-graph.js';
import type { DocGraphChange, DocNewGraph } from './doc-graph.js';
import { graphPreview } from './doc-graph-preview.js';
import type { DocField, DocOleObject } from './doc-objects-types.js';
import { graphFile, graphStream, isPool, objectStorage } from './doc-ole-storage.js';
import type { DocObjectSource, ObjectStorage } from './doc-ole-storage.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
import type { CompoundFileNode } from './ole2-tree-write.js';
import { encodePngParts } from './utils/png-encoder.js';

export interface DocNewObjectOptions extends DocObjectSource, DocNewPictureOptions {
	/** Picture shown in the text: PNG, JPEG, GIF, TIFF, BMP, EMF or placeable WMF. An empty frame when left out; Word draws the content when the object is next opened. */
	preview?: Uint8Array | undefined;
}

/** Field type of EMBED ([MS-DOC] 2.9.90). */
const EMBED = 0x3a;
/** First storage name to try when the document has none; any positive number will do. */
const FIRST_NAME = 0x6000_0000;

const idOf = (name: string | undefined): number => (/^_\d{1,10}$/u.test(name ?? '') ? Number(name!.slice(1)) : 0);

/** Rewrite the storages of the container. */
function withNodes(src: EditSource, change: (nodes: CompoundFileNode[]) => CompoundFileNode[]): Uint8Array {
	const { nodes, options } = listCompoundFile(src.base, { strict: true });
	return buildCompoundFile(change(nodes), options);
}

const stored = (name: string, storage: ObjectStorage): CompoundFileNode[] => [
	{ path: ['ObjectPool', name], clsid: storage.clsid }, ...storage.nodes.map((n) => ({ ...n, path: ['ObjectPool', name, ...n.path] })),
];

export function putStorage(src: EditSource, name: string, storage: ObjectStorage): Uint8Array {
	return withNodes(src, (nodes) => {
		const kept = nodes.filter((n) => !(isPool(n) && n.path[1] === name));
		const pool = kept.find(isPool)?.path[0];
		const added = stored(name, storage).map((n) => (pool ? { ...n, path: [pool, ...n.path.slice(1)] } : n));
		return [...kept, ...(pool ? [] : [{ path: ['ObjectPool'] }]), ...added];
	});
}

/** The bytes and base of a document without storages no object uses any more. */
export function dropStorages(bytes: Uint8Array, base: Uint8Array, names: ReadonlySet<string>): { bytes: Uint8Array; base: Uint8Array } {
	const strip = (file: Uint8Array) => {
		const { nodes, options } = listCompoundFile(file, { strict: true });
		return buildCompoundFile(nodes.filter((n) => !(isPool(n) && names.has(n.path[1] ?? ''))), options);
	};
	return { bytes: strip(bytes), base: strip(base) };
}

/** A white box with a grey edge, 1.5 by 1 inch. */
function emptyFrame(): Uint8Array {
	const [w, h] = [144, 96];
	const row = w / 8;
	// One bit per pixel, 0 for grey; each row starts with its filter byte.
	const pixels = new Uint8Array((row + 1) * h).fill(255);
	for (let y = 0; y < h; y++) {
		const at = y * (row + 1);
		pixels[at] = 0;
		if (!y || y === h - 1) pixels.fill(0, at, at + row + 1);
		pixels[at + 1]! &= 0x7f;
		pixels[at + row]! &= 0xfe;
	}
	return encodePngParts(Uint8Array.of(0, 0, 0, w, 0, 0, 0, h, 1, 3, 0, 0, 0), Uint8Array.of(128, 128, 128, 255, 255, 255), pixels);
}

/** Embed a file at a position. */
export function insertObject(src: EditSource, at: number, options: DocNewObjectOptions): EditOutcome {
	const storage = objectStorage(options);
	return embedStorage(src, at, storage, { text: ` EMBED ${storage.progId} `, type: EMBED }, options.preview ?? emptyFrame(), options);
}

/** Put a storage in the pool and its field, shown by a picture, at a position. */
export function embedStorage(src: EditSource, at: number, storage: ObjectStorage, code: { text: string; type: number }, preview: Uint8Array, options: DocNewPictureOptions): EditOutcome {
	const file = pictureFile(preview);
	const [width, height] = chosenSize(file, options);
	const { nodes } = listCompoundFile(src.base, { strict: true });
	const used = nodes.filter((n) => isPool(n) && n.path.length === 2).map((n) => idOf(n.path[1]));
	const id = used.reduce((a, b) => Math.max(a, b), FIRST_NAME) + 1;
	if (id > 0x7fffffff) refuse('resource-limit');
	const store = new DataStore(src.ctx.data);
	const picture = store.add(newRecord(file, width, height, options.alt));
	const base = putStorage(src, `_${id}`, storage);
	const outcome = wrapField({ ...src, base }, at, at, { ...code, object: { id, picture, store } }, '', {});
	return { ...outcome, base, items: { oleObjects: 1 } };
}

/** Size of a chart Word inserts, in twips. */
const GRAPH_SIZE = [4200, 2760] as const;

export interface DocNewGraphOptions extends DocNewGraph, Pick<DocNewPictureOptions, 'widthTwips' | 'heightTwips' | 'alt'> {
	/** Picture of the chart; drawn from the data when left out. */
	preview?: Uint8Array | undefined;
}

/** Embed a new Microsoft Graph chart. */
export function insertGraph(src: EditSource, at: number, options: DocNewGraphOptions): EditOutcome {
	const { widthTwips = GRAPH_SIZE[0], heightTwips = GRAPH_SIZE[1], preview, alt } = options ?? refuse('invalid-chart');
	const stream = createGraph(options, integer(widthTwips, 1, MAX_SIDE), integer(heightTwips, 1, MAX_SIDE));
	return insertObject(src, at, { data: graphFile(stream), widthTwips, heightTwips, preview: preview ?? graphPreview(stream, widthTwips, heightTwips), alt });
}

/** Change the data of a Microsoft Graph chart and draw its picture again. A chart that cannot be drawn keeps the picture it has. */
export function setGraph(src: EditSource, object: DocOleObject, change: DocGraphChange): EditOutcome {
	const stream = graphStream(src.bytes, object) ?? refuse('not-a-chart');
	const changed = changeGraph(stream, change ?? refuse('invalid-chart'));
	const { preview } = object;
	return replaceObject(src, object, { data: graphFile(changed), preview: preview && graphPreview(changed, preview.widthTwips, preview.heightTwips) });
}

const fieldOf = (src: EditSource, object: DocOleObject): DocField | undefined => src.fields.find((f) => f.cpSeparator === object.cp);

/** Embed another file in place of the current one. */
export function replaceObject(src: EditSource, object: DocOleObject, options: DocNewObjectOptions): EditOutcome {
	const field = fieldOf(src, object);
	if (object.linked) refuse('linked-object');
	if (!field || !/^\s*EMBED\b/iu.test(field.instruction)) return refuse('unsupported-object');
	const storage = objectStorage(options);
	const base = putStorage(src, object.storageName, storage);
	const code = /^(\s*EMBED\s+)(\S+)(.*)$/isu.exec(src.ctx.text.slice(field.cpBegin + 1, field.cpSeparator));
	const own = (s: EditSource) => s.objects.oleObjects.find((o) => o.storageName === object.storageName) ?? refuse('stale-object');
	return chain(src, [
		(s) => ({ bytes: writeEdit({ ...s, base }, { tables: new Map() }), text: s.ctx.text, moves: [], base }),
		...(options.preview || options.widthTwips !== undefined || options.heightTwips !== undefined || options.alt !== undefined ? [(s: EditSource) => setPreview(s, own(s), options.preview, options)] : []),
		...(code && code[2] !== storage.progId ? [(s: EditSource) => {
			const start = field.cpBegin + 1 + code[1]!.length;
			return replaceText(s, start, start + code[2]!.length, storage.progId);
		}] : []),
	]);
}

/** Show another picture for the object, or resize the one it has. */
export function setPreview(src: EditSource, object: DocOleObject, bytes: Uint8Array | undefined, options: DocNewPictureOptions): EditOutcome {
	const { preview } = object;
	if (!preview) return refuse('object-without-preview');
	const image = bytes ?? preview.blip?.data ?? refuse('object-without-preview');
	return replacePicture(src, preview, image, options);
}

/** Delete an object with its field; `DocEditor.apply` drops the storage. */
export function removeObject(src: EditSource, object: DocOleObject): EditOutcome {
	const field = fieldOf(src, object);
	return field ? removeField(src, field) : replaceText(src, object.cp, object.preview ? object.preview.cp + 1 : object.cp + 1, '');
}
