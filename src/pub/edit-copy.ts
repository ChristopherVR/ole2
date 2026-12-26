/**
 * Copies of whole pages: every object, drawing record and story that belongs
 * to a page gets a twin, and the twins refer to each other.
 *
 * @module pub/edit-copy
 */

import { newShapeId } from '../ppt/edit/drawing-ids.js';
import { retainPictures } from '../ppt/edit/pictures.js';
import { cloneNode } from '../ppt/edit/record-node.js';
import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { childHandles, objectOwner, objectType, PO, withChildren, type PubObject } from './contents.js';
import { decorationFields, decorations, drawingSheet, nextHandle, numberFrames, ownedObjects, putObjects, setFields, tableOf } from './edit-shapes.js';
import { copyStory } from './edit-text.js';
import { ART, BACKGROUND_DRAWING, clientFields, clientRecord, PAGE_DRAWING, type ArtNode } from './escher.js';
import { copyInlinePlaces, inlineShapesOf } from './inline-shapes.js';
import { copyObjectStorage } from './ole-objects.js';
import { childrenOf, FT, joinBytes, longField, numberOf, structField, u32, viewOf, withField, type PubField } from './fields.js';
import type { PubSession } from './session.js';
import { copyTextFit } from './text-fit.js';
import { BAR_SET, SHAPE } from './shape-fields.js';

type Twins = ReadonlyMap<number, number>;

/** Object numbers inside the copied set become those of the twins. */
const pointed = (fields: readonly PubField[], twins: Twins): PubField[] =>
	fields.map((field) => {
		if (field.fields) return { ...field, fields: pointed(field.fields, twins) };
		if (field.type !== FT.link && field.type !== FT.own) return field;
		const twin = twins.get(viewOf(field.data!).getUint32(0, true));
		return twin === undefined ? field : longField(field.id, twin, field.type);
	});
const shapesIn = (node: ArtNode): ArtNode[] =>
	node.type === ART.shape ? [node] : (node.children ?? []).filter((child) => child.type === ART.shape || child.type === ART.shapes).flatMap(shapesIn);
/** Copy a drawing record with everything in it and point it at the twins. */
function copyRecord(session: PubSession, drawing: number, unit: ArtNode, twins: Twins, stories: Twins): ArtNode {
	const copy = cloneNode(unit);
	const sheet = drawingSheet(session, drawing);
	for (const shape of shapesIn(copy)) {
		shape.children = shape.children!.map((node) => {
			if (node.type === ART.data) return clientRecord(ART.data, pointed(clientFields(node), twins));
			if (node.type !== ART.textbox) return node;
			const story = numberOf(clientFields(node), 1) ?? 0;
			return clientRecord(ART.textbox, withField(clientFields(node), 1, longField(1, stories.get(story) ?? story)));
		});
		const info = shape.children.find((node) => node.type === ART.info)!;
		info.data = joinBytes([u32(newShapeId(session.store.document, sheet)), info.data!.subarray(4)]);
		const story = getProp(shape, PROP.textId);
		if (story !== undefined && stories.has(story)) setProps(shape, new Map([[PROP.textId, stories.get(story)]]));
		if (getProp(shape, PROP.nextShape) !== undefined) setProps(shape, new Map([[PROP.nextShape, undefined]]));
	}
	retainPictures(session.store.document, shapesIn(copy));
	return copy;
}

/** Copy a page with its shapes, texts and background. The copy is not yet in the list of pages. */
export const copyPage = (session: PubSession, page: number): number => copyPages(session, [page])[0]!;
/** Copy pages together, so that text that runs over them stays one text. */
export function copyPages(session: PubSession, pages: readonly number[]): number[] {
	const units = pages.flatMap((page) => session.shapesOf(page).map((shape) => shape.unit));
	const twins = copyObjects(session, pages, units, pages.flatMap((page) => session.backgroundOf(page) ?? []));
	return pages.map((page) => twins.get(page)!);
}
/** Copy shapes of a page in front of it. */
export function copyShapes(session: PubSession, page: number, shapes: readonly number[]): number[] {
	const twins = copyObjects(session, shapes, shapes.map((shape) => session.shape(shape).unit), []);
	const copies = shapes.map((shape) => twins.get(shape)!);
	setFields(session, page, (fields) => withChildren(fields, [...childHandles(fields), ...copies]));
	return copies;
}
function copyObjects(session: PubSession, roots: readonly number[], units: readonly ArtNode[], backgrounds: readonly ArtNode[]): Twins {
	const owned = roots.flatMap((root) => ownedObjects(session, root));
	const inline = inlineShapesOf(session, owned);
	const handles = [...owned, ...inline.flatMap((shape) => ownedObjects(session, shape))];
	const twins = new Map(handles.map((handle, i) => [handle, nextHandle(session, i)]));
	const stories = new Map<number, number>();
	for (const handle of handles) {
		const story = numberOf(session.object(handle).fields, SHAPE.story);
		if (story === undefined || stories.has(story)) continue;
		const copy = copyStory(session.quill, session.storyIndex(story));
		session.quill = copy.quill;
		stories.set(story, copy.id);
		copyTextFit(session, story, copy.id);
	}
	putObjects(
		session,
		handles.map((handle): PubObject => {
			const old = session.object(handle);
			const fields = pointed(session.fields(handle), twins);
			const story = stories.get(numberOf(fields, SHAPE.story) ?? -1);
			return {
				handle: twins.get(handle)!,
				entry: pointed(old.entry, twins),
				fields: story === undefined ? fields : withField(fields, SHAPE.story, longField(SHAPE.story, story)),
			};
		}),
	);
	for (const unit of [...units, ...inline.map((shape) => session.shape(shape).unit)]) session.canvas.children!.push(copyRecord(session, PAGE_DRAWING, unit, twins, stories));
	for (const background of backgrounds) session.canvasOf(BACKGROUND_DRAWING).children!.push(copyRecord(session, BACKGROUND_DRAWING, background, twins, stories));
	copyDecorations(session, twins);
	joinBarSets(session, twins);
	for (const twin of twins.values()) copyObjectStorage(session, twin);
	session.shapesChanged();
	if (inline.length) {
		const hidden = objectOwner(session.object(inline[0]!))!;
		setFields(session, hidden, (fields) => withChildren(fields, [...childHandles(fields), ...inline.map((shape) => twins.get(shape)!)]));
		for (const [from, to] of stories) copyInlinePlaces(session, from, to, twins);
	}
	// A chain that went on to other pages is as long as its copied part.
	for (const story of stories.values()) numberFrames(session, session.framesOf(story));
	return twins;
}
/** The copy of a navigation bar belongs to the same set, so that Publisher changes both. */
function joinBarSets(session: PubSession, twins: Twins): void {
	for (const object of session.contents.objects.values()) {
		if (objectType(object) !== PO.navigationSet) continue;
		for (const { id, fields } of object.fields ?? []) {
			const bars = childrenOf(fields, BAR_SET.bars);
			const added = bars.flatMap((bar) => twins.get(numberOf([bar], bar.id)!) ?? []);
			if (!added.length) continue;
			const all = [...bars, ...added].map((bar, i) => longField(i, typeof bar === 'number' ? bar : numberOf([bar], bar.id)!, FT.link));
			setFields(session, object.handle, (sets) => withField(sets, id, structField(id, withField(withField(fields!, BAR_SET.count, longField(BAR_SET.count, all.length)), BAR_SET.bars, structField(BAR_SET.bars, all)))));
		}
	}
}
/** Cell fills and borders are drawn by records of their own that name the table. */
function copyDecorations(session: PubSession, twins: Twins): void {
	if (![...twins.keys()].some((handle) => numberOf(session.object(handle).fields, SHAPE.cells) !== undefined)) return;
	const { list, add } = decorations(session);
	for (const node of list) {
		const table = twins.get(tableOf(node)!);
		if (table === undefined) continue;
		const copy = cloneNode(node);
		copy.children = copy.children!.map((child) => (child.type === ART.anchor ? clientRecord(ART.anchor, pointed(decorationFields(node), twins)) : child));
		add(copy);
		retainPictures(session.store.document, [copy]);
	}
}
