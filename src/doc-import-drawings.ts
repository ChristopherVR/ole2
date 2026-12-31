/**
 * Floating shapes, pictures, groups and text boxes that come along with text of
 * another document. They get new numbers in the drawing of this one; their
 * pictures join its picture store and their texts its text box story.
 *
 * @module doc-import-drawings
 */
import { emptyBox, FTXBXS_SIZE, HOSTS, insertBoxTexts, readPlc, setTextId, SPA_SIZE, spidOf, textIdOf } from './doc-edit-boxes.js';
import type { BoxText, Host } from './doc-edit-boxes.js';
import { DrawingEditor, DRAWINGS } from './doc-edit-drawing.js';
import type { ArtNode } from './doc-edit-drawing.js';
import { refuse } from './doc-edit-error.js';
import { concatBytes } from './doc-edit-prl.js';
import { shiftAnchors } from './doc-edit-shapes.js';
import { tailOffset, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import type { Companion, Place, Step } from './doc-import-notes.js';
import type { TextImport } from './doc-import-text.js';
import { ART, readArtRecord } from './doc-officeart.js';
import type { DocStoryId } from './doc-story.js';

const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
/** Property tables of a shape. */
const TABLES: ReadonlySet<number> = new Set([ART.fopt, ART.secondaryFopt, ART.tertiaryFopt]);
/** The shape after this one: the next of linked boxes. */
const NEXT_SHAPE = 0x8a;

/** Places where a shape names a stored picture, or another shape. */
function* operands(node: ArtNode): Generator<{ readonly view: DataView; readonly at: number; readonly id: number; readonly blip: boolean }> {
	if (TABLES.has(node.type)) {
		const v = view(node.data);
		for (let i = 0; i < node.inst && i * 6 + 6 <= node.data.length; i++) {
			const opid = v.getUint16(i * 6, true);
			// fBid without fComplex: the value is an index into the picture store.
			if (!(opid & 0x8000)) yield { view: v, at: i * 6 + 2, id: opid & 0x3fff, blip: (opid & 0x4000) !== 0 };
		}
	}
	for (const child of node.children ?? []) yield* operands(child);
}

const shapesOf = (node: ArtNode): ArtNode[] => [...(node.type === ART.spContainer ? [node] : []), ...(node.children ?? []).flatMap(shapesOf)];

/** The entry of the picture store without its picture, and the picture. */
function storedPicture(other: EditSource, node: ArtNode | undefined): { entry: Uint8Array; blip: Uint8Array } {
	if (node?.type !== ART.fbse || node.data.length < 36) return skip('unsupported-content');
	const { word } = other.ctx, v = view(node.data), inside = 36 + node.data[33]!;
	const own = readArtRecord(node.data, inside, node.data.length);
	const at = v.getUint32(28, true), size = v.getUint32(20, true), stored = own ? undefined : size && at !== 0xffffffff ? readArtRecord(word, at, word.length) : undefined;
	const blip = own ? node.data.slice(own.start, own.end) : stored ? word.slice(stored.start, stored.end) : skip('unsupported-content');
	const entry = node.data.slice(0, 36);
	entry[33] = 0;
	view(entry).setUint32(20, blip.length, true);
	view(entry).setUint32(24, 0, true);
	return { entry, blip };
}

/** Drawings anchored in `[start, end)` of the other document, for the main text or the headers of this one. */
export function importDrawings(from: TextImport, story: 'main' | 'headers', start: number, end: number, place: Place, target: 'main' | 'headers'): Companion | undefined {
	const { other } = from, theirs = HOSTS[story]!, base = other.ctx.extents[story].start;
	const anchors = readPlc(other, theirs.anchors, SPA_SIZE);
	const inside = anchors.data.map((data, i) => ({ cp: anchors.cps[i]! + base, data })).filter((x) => x.cp >= start && x.cp < end);
	if (!inside.length) return undefined;
	const source = new DrawingEditor(other), host = HOSTS[target]!;
	const shapes = inside.map(({ cp, data }) => {
		const { node, parent } = source.find(view(data).getUint32(0, true)) ?? skip('unsupported-content');
		return { cp, data, node, layer: parent.children!.indexOf(node) };
	});
	const all = shapes.flatMap((x) => shapesOf(x.node));
	const texts = readTexts(from, theirs, all, source);
	const pictures = new Map<number, ReturnType<typeof storedPicture>>();
	for (const { node } of shapes) for (const o of operands(node)) {
		const index = o.view.getUint32(o.at, true);
		if (o.blip && index && !pictures.has(index)) pictures.set(index, storedPicture(other, source.store[index - 1]));
	}
	/** Filled while the steps run: numbers of the pictures and shapes here, and the drawing with them. */
	const places = new Map<number, number>();
	let drawing: DrawingEditor | undefined, numbers = new Map<number, number>();
	const adopt: Step = (s) => {
		drawing = new DrawingEditor(s);
		numbers = new Map();
		const first = Math.max(1, readPlc(s, host.texts, FTXBXS_SIZE).data.length);
		for (const { node } of [...shapes].sort((a, b) => a.layer - b.layer)) {
			const copy = structuredClone(node);
			for (const [was, is] of drawing.adopt(host.label, copy)) numbers.set(was, is);
			for (const sp of shapesOf(copy)) {
				const text = textIdOf(sp), at = texts.findIndex((t) => (t.only === undefined ? t.story === text >>> 16 : t.only === text));
				if (!text) continue;
				if (texts[at]?.only === undefined) setTextId(sp, (first + at) * 0x10000 + (text & 0xffff));
				else setTextId(sp, (first + at) * 0x10000, null);
			}
			for (const o of operands(copy)) {
				const value = o.view.getUint32(o.at, true);
				if (!o.blip || !value) continue;
				const to = places.get(value) ?? refuse('invalid-drawing');
				o.view.setUint32(o.at, to, true);
				drawing.countReference(to, 1);
			}
		}
		for (const sp of drawing.shapes(host.label)) for (const o of operands(sp)) {
			// Only shapes that came along name others by their old numbers.
			if (o.id === NEXT_SHAPE && [...numbers.values()].includes(spidOf(sp))) o.view.setUint32(o.at, numbers.get(o.view.getUint32(o.at, true)) ?? 0, true);
		}
		if (!texts.length) return { bytes: s.bytes, text: s.ctx.text, moves: [] };
		return insertBoxTexts(s, host, texts.map(({ entry, spid, block, fieldMarks }) => {
			const own = entry.slice();
			view(own).setUint32(14, numbers.get(spid) ?? refuse('invalid-drawing'), true);
			return { entry: own, block, fieldMarks };
		}));
	};
	const offset = target === 'main' ? 0 : -1;
	const local = (s: EditSource, at: number) => at + offset * s.ctx.extents[target].start;
	return {
		items: { shapes: shapes.length, textboxes: texts.length, pictures: texts.reduce((n, x) => n + x.pictures, 0) },
		before: () => [...(pictures.size ? [(s: EditSource) => storePictures(s, pictures, places)] : []), adopt],
		references: () => new Map([[host.anchors, shapes.map(({ cp, data }) => {
			const own = data.slice();
			view(own).setUint32(0, numbers.get(view(data).getUint32(0, true)) ?? refuse('invalid-drawing'), true);
			return { offset: place(cp), data: own };
		})]]),
		tables(s, at) {
			const index = readPlc(s, host.anchors, SPA_SIZE).cps.slice(0, -1).filter((cp) => cp < local(s, at)).length;
			const own = drawing ?? refuse('invalid-drawing'), added = new Set(numbers.values());
			shiftAnchors(own, host, index, shapes.length, (sp) => !added.has(spidOf(sp)));
			shapes.forEach(({ node }, i) => {
				const is = numbers.get(spidOf(shapesOf(node)[0]!));
				const anchor = own.shapes(host.label).find((sp) => spidOf(sp) === is)?.children?.find((c) => c.type === ART.clientAnchor);
				if (anchor?.data.length === 4) view(anchor.data).setInt32(0, index + i, true);
			});
			return new Map([[DRAWINGS, own.bytes()]]);
		},
	};
}

interface ImportedBox extends BoxText {
	/** Number of the text in the other document, from 1, and the first shape that shows it. */
	readonly story: number;
	readonly spid: number;
	readonly pictures: number;
	/** Text id of the one box this text is for, when others of its chain stay behind. */
	readonly only?: number;
}

/** The texts the shapes show. When some of several linked boxes stay behind, the others are empty and stand alone, as in Word. */
function readTexts(from: TextImport, host: Host, shapes: readonly ArtNode[], source: DrawingEditor): ImportedBox[] {
	const { other } = from, texts = readPlc(other, host.texts, FTXBXS_SIZE), base = other.ctx.extents[host.story as DocStoryId].start;
	const wanted = new Set(shapes.map((sp) => textIdOf(sp) >>> 16).filter((story) => story)), numbers = new Set(shapes.map(spidOf));
	const parted = new Set(source.shapes(host.label).filter((sp) => !numbers.has(spidOf(sp))).map((sp) => textIdOf(sp) >>> 16));
	return [...wanted].flatMap((story): ImportedBox[] => {
		const entry = texts.data[story - 1], [start, end] = [texts.cps[story - 1], texts.cps[story]];
		const none: ReadonlySet<number> = new Set();
		if (parted.has(story) && end !== undefined) {
			// Nothing is left of the text but its last mark.
			const left = other.ctx.text.slice(base + end - 2, base + end) === '\r\r' ? from.story(base + end - 2, base + end, { known: none, dropped: none }) : undefined;
			return shapes.filter((sp) => textIdOf(sp) >>> 16 === story).map((sp) => ({ story, spid: spidOf(sp), pictures: 0, only: textIdOf(sp), ...emptyBox(spidOf(sp)), ...left }));
		}
		const first = shapes.find((sp) => textIdOf(sp) === story * 0x10000);
		if (!entry || story >= texts.data.length || start === undefined || end === undefined || !first) return skip('unsupported-content');
		return [{ story, spid: spidOf(first), entry, ...from.story(base + start, base + end, { known: none, dropped: none }) }];
	});
}

/** Put pictures in the store that all shapes share; those it holds already are used again. */
function storePictures(s: EditSource, pictures: ReadonlyMap<number, { readonly entry: Uint8Array; readonly blip: Uint8Array }>, places: Map<number, number>) {
	const drawing = new DrawingEditor(s), tail: Uint8Array[] = [];
	const uid = (entry: Uint8Array) => entry.subarray(2, 18).join();
	let at = tailOffset(s.ctx);
	for (const [index, { entry, blip }] of pictures) {
		const known = drawing.store.findIndex((x) => x.type === ART.fbse && x.data.length >= 36 && uid(x.data) === uid(entry));
		if (known >= 0) { places.set(index, known + 1); continue; }
		const own = entry.slice(), head = new Uint8Array(8);
		view(own).setUint32(28, at, true);
		view(head).setUint16(0, (own[0]! << 4) | 2, true);
		view(head).setUint16(2, ART.fbse, true);
		view(head).setUint32(4, own.length, true);
		places.set(index, drawing.addToStore(concatBytes([head, own])));
		tail.push(blip);
		at += blip.length;
	}
	return { bytes: writeEdit(s, { ...(tail.length ? { tail: concatBytes(tail) } : {}), tables: new Map([[DRAWINGS, drawing.bytes()]]), hasPictures: true }), text: s.ctx.text, moves: [] };
}
