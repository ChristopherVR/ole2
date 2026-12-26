/**
 * Adding, copying, moving and deleting slides, and creating notes pages.
 *
 * @module ppt/edit/slide-structure
 */

import { PptParseError } from '../record-stream.js';
import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { allShapes, forgetDrawing, newShapeId, renumberDrawing } from './drawing-ids.js';
import { rehashed } from './animations.js';
import { releaseLinks } from './links.js';
import { copyObjects, releaseObjects } from './objects.js';
import {
	entryOf,
	entryRecords,
	insertEntry,
	LIST_MASTERS,
	LIST_NOTES,
	LIST_SLIDES,
	listEntries,
	persistAtom,
	removeEntry,
	type ListEntry,
} from './outline.js';
import { releasePictures, retainPictures } from './pictures.js';
import { copyOutlineProps, dropOutlineProps, PPT10, readTag, writeTag } from './prog-tags.js';
import { atom, childOf, childrenOf, cloneNode, container, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getProp, PROP, setProps } from './shape-props.js';
import { connectorRules, shapeReferences } from './shape-structure.js';
import { addPlaceholders, isLayout, layoutBytes, type PptSlideLayout } from './slide-layouts.js';
import { drawingOf, FSP, patriarchOf, shapesOf, writeAnchor, type Rect } from './shape-tree.js';
import { encodeText, refuse } from './text-body.js';
import { copySlideModule, removeSlideModule } from './vba.js';

const RT_NAMED_SHOWS = 0x0410;
const RT_NAMED_SHOW_SLIDES = 0x0412;
const RT_ANIMATION_COPY = 0x2b0b;
const RT_ANIMATION_COPY_HASH = 0x2b0d;
const MASTER_ATOM = 12;
const NOTES_REF = 16;
const FIRST_SLIDE_ID = 256;
const PLACEHOLDER_SLIDE_IMAGE = 0x0b;
const PLACEHOLDER_NOTES_BODY = 0x0c;

export function slideAtom(slide: PptNode): PptNode {
	const node = childOf(slide, RT.SlideAtom);
	if (node?.data?.length !== 24) throw new PptParseError('Invalid SlideAtom');
	return node;
}
export const masterIdOf = (slide: PptNode): number => viewOf(slideAtom(slide).data!).getUint32(MASTER_ATOM, true);
export const notesIdOf = (slide: PptNode): number => viewOf(slideAtom(slide).data!).getUint32(NOTES_REF, true);

function nextId(document: PptNode, kind: number): number {
	const id = listEntries(document, kind).reduce((max, entry) => Math.max(max, entry.id + 1), FIRST_SLIDE_ID);
	if (id >= 0x80000000) refuse('Presentation has no free slide identifiers');
	return id;
}

export function moveSlide(session: EditSession, persistId: number, index: number): void {
	const document = session.editDocument();
	const entries = listEntries(document, LIST_SLIDES);
	if (!Number.isInteger(index) || index < 0 || index >= entries.length) refuse('Slide position is out of range');
	const entry = entryOf(document, LIST_SLIDES, persistId);
	const from = entries.findIndex((item) => item.persistId === persistId);
	if (from === index) return;
	const rest = entries.filter((item) => item.persistId !== persistId);
	const after = rest[index - 1];
	const records = entryRecords(entry);
	entry.list.children = entry.list.children!.filter((node) => !records.includes(node));
	insertEntry(document, LIST_SLIDES, records, after);
}

export function deleteSlide(session: EditSession, persistId: number): void {
	const document = session.editDocument();
	const entry = entryOf(document, LIST_SLIDES, persistId);
	const slide = session.read(persistId);
	const notesId = notesIdOf(slide);
	const notes = notesId ? listEntries(document, LIST_NOTES).filter((item) => item.id === notesId) : [];
	for (const item of notes) dropSheet(session, document, item);
	dropSheet(session, document, entry);
	dropOutlineProps(document, (slideId, index) => (slideId === entry.id ? undefined : index));
	const shows = childOf(document, RT_NAMED_SHOWS);
	for (const show of shows?.children ?? [])
		for (const list of childrenOf(show, RT_NAMED_SHOW_SLIDES)) {
			const view = viewOf(list.data ?? new Uint8Array());
			const w = new ByteWriter();
			for (let at = 0; at + 4 <= view.byteLength; at += 4)
				if (view.getUint32(at, true) !== entry.id) w.u32(view.getUint32(at, true));
			list.data = w.toBytes();
		}
	const left = listEntries(document, LIST_SLIDES);
	const last = viewOf(session.pkg.stream).getUint32(session.pkg.editOffset + 8, true);
	if (last === entry.id) session.lastSlideId = left[0]?.id ?? 0;
	removeSlideModule(session, entry.id);
}
export function dropSheet(session: EditSession, document: PptNode, entry: ListEntry): void {
	const sheet = session.read(entry.persistId);
	releasePictures(document, allShapes(drawingOf(sheet)));
	forgetDrawing(document, sheet);
	removeEntry(document, entry);
	// PowerPoint rejects a list that is there but empty.
	if (!childOf(entry.list, RT.SlidePersistAtom)) document.children = document.children!.filter((node) => node !== entry.list);
	session.remove(entry.persistId);
	releaseObjects(session, allShapes(drawingOf(sheet)));
	releaseLinks(session, [sheet]);
}

/** Copy a sheet's tree, for the slide `slideId`, with identifiers of its own. */
export function cloneSheet(session: EditSession, document: PptNode, source: PptNode, slideId: number): PptNode {
	const copy = cloneNode(source);
	copyObjects(session, allShapes(drawingOf(copy)), slideId);
	const ids = renumberDrawing(document, copy);
	const moved = (node: PptNode, at: number): void => {
		const next = ids.get(viewOf(node.data!).getUint32(at, true));
		if (next !== undefined) patched(node, (view) => view.setUint32(at, next, true));
	};
	for (const rule of connectorRules(copy)) for (const at of [4, 8, 12]) moved(rule, at);
	for (const shape of allShapes(drawingOf(copy))) {
		const linked = getProp(shape, PROP.nextShape);
		const next = linked === undefined ? undefined : ids.get(linked);
		if (next !== undefined) setProps(shape, new Map([[PROP.nextShape, next]]));
	}
	const records = readTag(copy, PPT10);
	if (records) {
		for (const { node, at } of shapeReferences(records)) moved(node, at);
		// The OOXML copy of the animations names the original shapes; without it
		// PowerPoint uses the binary records.
		writeTag(
			copy,
			PPT10,
			rehashed(
				copy,
				records.filter((node) => node.type !== RT_ANIMATION_COPY && node.type !== RT_ANIMATION_COPY_HASH),
			),
		);
	}
	retainPictures(document, allShapes(drawingOf(copy)));
	return copy;
}

export function duplicateSlide(session: EditSession, persistId: number, index: number | undefined): number {
	const document = session.editDocument();
	const source = entryOf(document, LIST_SLIDES, persistId);
	const slide = session.read(persistId);
	const id = nextId(document, LIST_SLIDES);
	const copy = cloneSheet(session, document, slide, id);
	const copyId = session.create(copy);
	const records = entryRecords(source).map(cloneNode);
	patched(records[0]!, (view) => {
		view.setUint32(0, copyId, true);
		view.setUint32(12, id, true);
	});
	insertEntry(document, LIST_SLIDES, records, source);
	copyOutlineProps(document, source.id, id);
	copySlideModule(session, source.id, id);
	const notesId = notesIdOf(slide);
	const notes = listEntries(document, LIST_NOTES).find((entry) => notesId && entry.id === notesId);
	let newNotes = 0;
	if (notes) {
		const page = cloneSheet(session, document, session.read(notes.persistId), id);
		const pageId = session.create(page);
		newNotes = nextId(document, LIST_NOTES);
		patched(childOf(page, RT.NotesAtom)!, (view) => view.setUint32(0, id, true));
		insertEntry(document, LIST_NOTES, [persistAtom(pageId, newNotes, 0)], listEntries(document, LIST_NOTES).pop());
	}
	patched(slideAtom(copy), (view) => view.setUint32(NOTES_REF, newNotes, true));
	if (index !== undefined) moveSlide(session, copyId, index);
	return copyId;
}

const SMALL_DRAWING = (id: number): PptNode =>
	container(RT.Drawing, [
		container(OA.DgContainer, [
			atom(OA.Dg, new ByteWriter().u32(1).u32(0).toBytes(), id),
			container(OA.SpgrContainer, [
				container(OA.SpContainer, [
					atom(OA.FSPGR, new Uint8Array(16), 0, 1),
					atom(OA.FSP, new ByteWriter().u32(1).u32(FSP.group | FSP.patriarch).toBytes(), 0, 2),
				]),
			]),
		]),
	]);
function schemeOf(sheet: PptNode | undefined): PptNode {
	const scheme = sheet?.children?.find((node) => node.type === RT.ColorSchemeAtom && node.instance === 1);
	if (!scheme) throw new PptParseError('Sheet has no colour scheme');
	return cloneNode(scheme);
}

/** Master for a layout: title slides use the title master that belongs to a main master, others the main master. */
function masterFor(session: EditSession, masterId: number, layout: PptSlideLayout): number {
	const masters = listEntries(session.document, LIST_MASTERS).map(({ id, persistId }) => ({ id, sheet: session.read(persistId) }));
	const own = masters.find((master) => master.id === masterId);
	const main = own && own.sheet.type !== RT.MainMaster ? masterIdOf(own.sheet) : masterId;
	const title = layout === 'title' ? masters.find((master) => master.sheet.type !== RT.MainMaster && masterIdOf(master.sheet) === main) : undefined;
	return title?.id ?? (masters.some((master) => master.id === main) ? main : masterId);
}
/** Add a slide that follows a master, with the empty placeholders of its layout. */
export function addSlide(session: EditSession, wanted: { masterId: number; exact: boolean; layout: PptSlideLayout }, index: number | undefined): number {
	const { layout } = wanted;
	if (!isLayout(layout)) refuse('Unknown slide layout');
	const masterId = wanted.exact ? wanted.masterId : masterFor(session, wanted.masterId, layout);
	const document = session.editDocument();
	const master = listEntries(document, LIST_MASTERS).find((entry) => entry.id === masterId);
	if (!master) refuse('Master is not part of the presentation');
	const slides = listEntries(document, LIST_SLIDES);
	const slide = container(RT.Slide, [
		atom(
			RT.SlideAtom,
			new ByteWriter()
				.bytes(layoutBytes(layout))
				.u32(masterId)
				.u32(0)
				.u16(7) // follow the master's objects, scheme and background
				.u16(0)
				.toBytes(),
			0,
			2,
		),
		SMALL_DRAWING(0),
		schemeOf(session.read(master.persistId)),
	]);
	renumberDrawing(document, slide);
	addPlaceholders(document, slide, session.read(master.persistId), layout, readSlideSize(document));
	const persistId = session.create(slide);
	const id = nextId(document, LIST_SLIDES);
	insertEntry(document, LIST_SLIDES, [persistAtom(persistId, id, 0)], slides[slides.length - 1]);
	if (index !== undefined) moveSlide(session, persistId, index);
	return persistId;
}

/** Create the notes page of a slide with a slide image and a text placeholder. */
export function createNotes(session: EditSession, slidePersistId: number, text: string): number {
	const document = session.editDocument();
	const entry = entryOf(document, LIST_SLIDES, slidePersistId);
	const slide = session.edit(slidePersistId, 'Slide');
	if (notesIdOf(slide)) refuse('Slide already has notes');
	const documentAtom = childOf(document, RT.DocumentAtom);
	if ((documentAtom?.data?.length ?? 0) < 28) throw new PptParseError('Invalid DocumentAtom');
	const view = viewOf(documentAtom!.data!);
	const width = view.getInt32(8, true);
	const height = view.getInt32(12, true);
	const masterRef = view.getUint32(24, true);
	const master = masterRef ? session.read(masterRef) : undefined;
	const page = container(RT.Notes, [
		atom(RT.NotesAtom, new ByteWriter().u32(entry.id).u16(7).u16(0).toBytes(), 0, 1),
		SMALL_DRAWING(0),
		schemeOf(master ?? slide),
	]);
	renumberDrawing(document, page);
	const placeholder = (kind: number, position: number, fallback: Rect, text?: string): void => {
		// Placeholders on a notes page follow the ones on the notes master.
		const base = master && [...shapesOf(master)].find(({ shape }) => {
			const client = childOf(shape, OA.ClientData);
			const id = client && childOf(client, RT.OEPlaceholderAtom);
			return id?.data?.[4] === (kind === PLACEHOLDER_SLIDE_IMAGE ? 5 : 6);
		});
		const id = newShapeId(document, page);
		const shape = container(OA.SpContainer, [
			atom(
				OA.FSP,
				new ByteWriter().u32(id).u32(FSP.hasAnchor | (base ? FSP.hasMaster : FSP.hasType)).toBytes(),
				1,
				2,
			),
			container(OA.ClientData, [
				atom(RT.OEPlaceholderAtom, new ByteWriter().u32(position).u8(kind).u8(0).u16(0).toBytes()),
			]),
		]);
		setProps(
			shape,
			new Map([
				[127, kind === PLACEHOLDER_SLIDE_IMAGE ? 0x01800180 : 0x01000100],
				...(base
					? ([[PROP.masterShape, viewOf(childOf(base.shape, OA.FSP)!.data!).getUint32(0, true)]] as const)
					: ([
							[PROP.fillFlags, 0x100000],
							[PROP.lineFlags, kind === PLACEHOLDER_SLIDE_IMAGE ? 0x80008 : 0x80000],
						] as const)),
			]),
		);
		const own = base && childOf(base.shape, OA.ClientAnchor);
		if (own) shape.children!.splice(2, 0, cloneNode(own));
		else writeAnchor(shape, fallback, false);
		if (text !== undefined) {
			const wide = /[^\u0000-\u00ff]/u.test(text);
			shape.children!.push({
				...container(OA.ClientTextbox, [
					atom(RT.TextHeaderAtom, new ByteWriter().u32(2).toBytes()),
					...(text ? [atom(wide ? RT.TextCharsAtom : RT.TextBytesAtom, encodeText(text, wide))] : []),
				]),
				version: 0,
			});
		}
		patriarchOf(page).children!.push(shape);
	};
	const part = (x: number, y: number, w: number, h: number): Rect => ({
		x: Math.round(width * x),
		y: Math.round(height * y),
		width: Math.round(width * w),
		height: Math.round(height * h),
	});
	// PowerPoint keeps the slide image in the proportions of the slide.
	const image = part(0.1, 0.08, 0.8, 0.37);
	const ratio = view.getInt32(0, true) / Math.max(1, view.getInt32(4, true));
	const imageWidth = Math.max(1, Math.round(Math.min(image.width, image.height * ratio)));
	const imageHeight = Math.max(1, Math.round(imageWidth / ratio));
	placeholder(PLACEHOLDER_SLIDE_IMAGE, 0, {
		x: Math.round((width - imageWidth) / 2),
		y: image.y,
		width: imageWidth,
		height: imageHeight,
	});
	placeholder(PLACEHOLDER_NOTES_BODY, 1, part(0.1, 0.48, 0.8, 0.45), text);
	const persistId = session.create(page);
	const id = nextId(document, LIST_NOTES);
	insertEntry(document, LIST_NOTES, [persistAtom(persistId, id, 0)], listEntries(document, LIST_NOTES).pop());
	patched(slideAtom(slide), (data) => data.setUint32(NOTES_REF, id, true));
	return persistId;
}

const documentData = (document: PptNode): PptNode => {
	const node = childOf(document, RT.DocumentAtom);
	if (node?.data?.length !== 40) throw new PptParseError('Invalid DocumentAtom');
	return node;
};
export function readSlideSize(document: PptNode): { readonly width: number; readonly height: number } {
	const view = viewOf(documentData(document).data!);
	return Object.freeze({ width: view.getInt32(0, true), height: view.getInt32(4, true) });
}
export function setSlideSize(session: EditSession, width: number, height: number): void {
	checkSlideSize(width, height);
	const old = readSlideSize(session.document);
	if (old.width === width && old.height === height) return;
	patched(documentData(session.editDocument()), (view) => {
		view.setInt32(0, width, true);
		view.setInt32(4, height, true);
		view.setUint16(34, 6, true); // SS_Custom
	});
}
/** PowerPoint's own range is 1 to 56 inches. */
export function checkSlideSize(width: number, height: number): void {
	for (const size of [width, height]) if (!Number.isSafeInteger(size) || size < 576 || size > 32256) refuse('Slide size must be between 576 and 32256 master units');
}
