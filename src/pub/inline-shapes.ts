/**
 * Shapes that stand in a text like a character. Their objects belong to a hidden
 * page, and a list ties the number of each one to its story and its shape.
 *
 * @module pub/inline-shapes
 */

import { getProp, setProps } from '../ppt/edit/shape-props.js';
import { isGroupObject, objectOwner, objectType, PO } from './contents.js';
import { deleteShape, editChildren, entryOf, nextHandle, putObjects, reowned, setFields, unlist } from './edit-shapes.js';
import { formatRuns, replaceStoryText } from './edit-text.js';
import { childrenOf, FT, longField, numberOf, structField, trueField, withField } from './fields.js';
import { frameOf, pageTurn, setFrame, setTurn, turnedBox, type Rect } from './geometry.js';
import { ANCHOR, anchorRun, readAnchors, writeAnchors } from './inline-anchors.js';
import { withoutLayout } from './layout.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { readTertiary, setTertiary } from './shape-look.js';

/** Field of the text object that owns the list, and the fields of the list and its entries. */
const TEXT_LIST = 5;
const LIST = { count: 1, entries: 2, id: 1, story: 2, shape: 3 } as const;
/** Bits of the property group 0x7f: the shape stands in a text. */
const FLAGS = 0x7f;
const IN_TEXT = { main: 0x00010001, more: 0x00020002, moreOfTable: 0x00020000 } as const;
const ALIGNMENT = 0x38f;
const ALIGNMENTS = { left: 1, right: 3 } as const;
/** Room that Publisher leaves around such a shape, and around a table. */
const AROUND = { shape: 48768, table: 36576 } as const;

/** Where a shape in a text stands: between the characters, or at a side with the text running around it. */
export type PubInlineAlignment = 'inline' | 'left' | 'right';
export interface PubInlinePlace {
	readonly storyId: number;
	/** Position in the story; the text has the character U+FFFC there. */
	readonly position: number;
	readonly alignment: PubInlineAlignment;
}

interface Entry {
	readonly id: number;
	readonly story: number;
	readonly shape: number;
}
const textObject = (session: PubSession): number => {
	for (const object of session.contents.objects.values()) if (objectType(object) === PO.text) return object.handle;
	return refusePub('The publication has no list of texts');
};
const listOf = (session: PubSession): number | undefined => numberOf(session.fields(textObject(session)), TEXT_LIST);
export function inlineEntries(session: PubSession): readonly Entry[] {
	const list = [...session.contents.objects.values()].find((object) => objectType(object) === PO.inlineShapes);
	return childrenOf(list?.fields, LIST.entries).map(({ fields }) => ({ id: numberOf(fields, LIST.id) ?? 0, story: numberOf(fields, LIST.story) ?? 0, shape: numberOf(fields, LIST.shape) ?? 0 }));
}
function setEntries(session: PubSession, entries: readonly Entry[]): void {
	let list = listOf(session);
	if (list === undefined) {
		const [handle, owner] = [nextHandle(session), textObject(session)];
		putObjects(session, [{ handle, entry: entryOf(PO.inlineShapes, owner, 258, 1, true), fields: [] }]);
		setFields(session, owner, (fields) => withField(fields, TEXT_LIST, longField(TEXT_LIST, handle, FT.own)));
		list = handle;
	}
	const fields = entries.map(({ id, story, shape }) => structField(0, [longField(LIST.id, id), longField(LIST.story, story), longField(LIST.shape, shape, FT.link)]));
	setFields(session, list, () => (fields.length ? [longField(LIST.count, fields.length), { id: LIST.entries, type: FT.array, fields }] : []));
}
const hiddenPage = (session: PubSession): number => session.pages.filter((page) => page.kind === 'other')[3]?.handle ?? refusePub('The publication has no page for shapes in texts');

export function readInlinePlace(session: PubSession, handle: number): PubInlinePlace | undefined {
	const id = numberOf(session.fields(handle), SHAPE.inline);
	const entry = id === undefined ? undefined : inlineEntries(session).find((item) => item.shape === handle);
	if (!entry) return undefined;
	const index = session.quill.stories.findIndex((story) => story.id === entry.story);
	const anchor = index < 0 ? undefined : readAnchors(session.quill, index).find((item) => item.id === id);
	if (!anchor) return undefined;
	const side = readTertiary(session.shape(handle).shape, ALIGNMENT);
	return Object.freeze({ storyId: entry.story, position: anchor.at, alignment: side === ALIGNMENTS.left ? 'left' : side === ALIGNMENTS.right ? 'right' : 'inline' });
}
export function setInlineAlignment(session: PubSession, handle: number, alignment: PubInlineAlignment): void {
	if (!readInlinePlace(session, handle)) refusePub('The shape does not stand in a text');
	if (alignment !== 'inline' && !Object.hasOwn(ALIGNMENTS, alignment)) refusePub('A shape in a text stands inline, left or right');
	setTertiary(session.shape(handle).shape, new Map([[ALIGNMENT, alignment === 'inline' ? undefined : ALIGNMENTS[alignment]]]));
	session.quill = withoutLayout(session.quill);
}

/** Shapes that stand in the texts of some objects, with the ones in their texts. */
export function inlineShapesOf(session: PubSession, handles: readonly number[]): readonly number[] {
	const found = new Set<number>();
	const entries = inlineEntries(session);
	const visit = (list: readonly number[]): void => {
		const stories = new Set(list.map((handle) => numberOf(session.fields(handle), SHAPE.story)));
		const next = entries.filter((entry) => stories.has(entry.story) && !found.has(entry.shape) && !list.includes(entry.shape)).map((entry) => entry.shape);
		next.forEach((handle) => found.add(handle));
		if (next.length) visit(next);
	};
	if (entries.length) visit(handles);
	return [...found];
}
/** Copy the places of shapes in a story to its copy. */
export function copyInlinePlaces(session: PubSession, from: number, to: number, twins: ReadonlyMap<number, number>): void {
	const [entries, target] = [inlineEntries(session), session.storyIndex(to)];
	const anchors = readAnchors(session.quill, session.storyIndex(from)).flatMap(({ at, id }) => {
		const twin = twins.get(entries.find((entry) => entry.id === id)?.shape ?? 0);
		if (twin === undefined) return [];
		const next = nextInlineId(session);
		enlist(session, twin, to, next);
		return [{ at, id: next }];
	});
	if (anchors.length) session.quill = writeAnchors(session.quill, target, anchors);
}

/** Give a shape object the number of its place in a text, on the hidden page. */
export function enlist(session: PubSession, handle: number, story: number, id: number): void {
	setEntries(session, [...inlineEntries(session), { id, story, shape: handle }]);
	setFields(session, handle, (fields) => withField(fields, SHAPE.inline, longField(SHAPE.inline, id)));
}
export const nextInlineId = (session: PubSession): number => Math.max(0, ...inlineEntries(session).map((entry) => entry.id)) + 1;

export function moveIntoText(session: PubSession, handle: number, story: number, at: number): void {
	const object = session.object(handle);
	const owner = objectOwner(object)!;
	const page = session.pages.find((item) => item.handle === owner);
	const isTable = objectType(object) === PO.table;
	if (isGroupObject(object)) refusePub('A group cannot stand in a text: Publisher does not allow it');
	if ((objectType(object) !== PO.shape && !isTable) || !page) refusePub('Only a shape, text box, table, picture or line of its own can stand in a text');
	if (numberOf(object.fields, SHAPE.inline) !== undefined) refusePub('The shape already stands in a text');
	const index = session.storyIndex(story);
	const frames = session.framesOf(story);
	if (numberOf(object.fields, SHAPE.story) !== undefined && session.framesOf(numberOf(object.fields, SHAPE.story)!).length > 1) refusePub('A linked text box cannot stand in a text');
	if (frames.includes(handle)) refusePub('A shape cannot stand in its own text');
	const inside = inlineShapesOf(session, [handle]);
	if (frames.some((frame) => inside.includes(frame))) refusePub('A shape cannot stand in a text that it holds itself');
	const { start, end } = session.quill.stories[index]!;
	if (!Number.isInteger(at) || at < 0 || at >= end - start) refusePub('Text position is outside the text');
	const found = session.shape(handle);
	const frame = frameOf(session, found) ?? refusePub('The shape has no position');
	const id = nextInlineId(session);
	session.quill = replaceStoryText(session.quill, index, { start: at, end: at }, ANCHOR);
	session.quill = writeAnchors({ ...session.quill, characters: formatRuns(session.quill.characters, start + at, start + at + 1, anchorRun) }, index, [...readAnchors(session.quill, index), { at, id }]);
	unlist(session, new Set([handle]));
	const hidden = hiddenPage(session);
	editChildren(session, owner, (list) => list.filter((child) => child !== handle));
	editChildren(session, hidden, (list) => [...list, handle]);
	putObjects(session, [reowned(session.object(handle), hidden)]);
	setFields(session, handle, (fields) => withField(withField(fields, SHAPE.wrap, undefined), SHAPE.placed, trueField(SHAPE.placed)));
	enlist(session, handle, story, id);
	const { shape } = found;
	setProps(shape, new Map([[FLAGS, (getProp(shape, FLAGS) ?? 0) | IN_TEXT.main]]));
	setTertiary(shape, new Map([[FLAGS, (readTertiary(shape, FLAGS) ?? 0) | (isTable ? IN_TEXT.moreOfTable : IN_TEXT.more)]]));
	session.shapesChanged();
	const around = isTable ? AROUND.table : AROUND.shape;
	setFrame(session, session.shape(handle), { ...frame, x: around, y: around });
}

/** Take the mark of a shape out of its text and the shape out of the list. */
export function leaveText(session: PubSession, handle: number): Entry | undefined {
	const entry = inlineEntries(session).find((item) => item.shape === handle);
	if (!entry) return undefined;
	setEntries(session, inlineEntries(session).filter((item) => item !== entry && item.shape !== handle));
	const index = session.quill.stories.findIndex((story) => story.id === entry.story);
	const anchor = index < 0 ? undefined : readAnchors(session.quill, index).find((item) => item.id === entry.id);
	if (anchor) session.quill = replaceStoryText(session.quill, index, { start: anchor.at, end: anchor.at + 1 }, '');
	return entry;
}
export function moveOutOfText(session: PubSession, handle: number, place: { readonly x: number; readonly y: number } | undefined): void {
	const story = inlineEntries(session).find((item) => item.shape === handle)?.story;
	if (story === undefined) refusePub('The shape does not stand in a text');
	let holder = session.framesOf(story)[0];
	// The text can belong to a shape that stands in a text too.
	const entries = inlineEntries(session);
	for (let depth = 0; ; depth++) {
		const above = entries.find((item) => item.shape === holder);
		if (!above) break;
		if (depth > entries.length) refusePub('The list of shapes in texts is damaged');
		holder = session.framesOf(above.story)[0];
	}
	if (holder === undefined) refusePub('The text of the shape is not shown');
	const outer = session.shape(holder);
	const box = turnedBox(frameOf(session, outer) ?? refusePub('The text has no position'), pageTurn(session, outer).angle);
	while (!session.pages.some((page) => page.handle === holder)) holder = objectOwner(session.object(holder!)) ?? refusePub('The text is on no page');
	const found = session.shape(handle);
	const [frame, turn] = [frameOf(session, found)!, pageTurn(session, found)];
	const next: Rect = { ...frame, ...(place ?? { x: box.x, y: box.y }) };
	leaveText(session, handle);
	const { shape } = found;
	editChildren(session, objectOwner(session.object(handle))!, (list) => list.filter((child) => child !== handle));
	editChildren(session, holder, (list) => [...list, handle]);
	putObjects(session, [reowned(session.object(handle), holder)]);
	setFields(session, handle, (fields) => withField(withField(fields, SHAPE.inline, undefined), SHAPE.placed, undefined));
	setProps(shape, new Map([[FLAGS, (getProp(shape, FLAGS) ?? 0) & ~1]]));
	setTertiary(shape, new Map([[FLAGS, (readTertiary(shape, FLAGS) ?? 0) & ~2], [ALIGNMENT, undefined]]));
	// In front of the page, as its place in the list says.
	const units = found.parent.children!;
	units.push(...units.splice(units.indexOf(found.unit), 1));
	session.shapesChanged();
	setFrame(session, session.shape(handle), next);
	setTurn(session, session.shape(handle), turn);
}

/** Delete the shapes whose character in a text is gone. */
export function tidyInlineShapes(session: PubSession): void {
	if (!inlineEntries(session).length) return;
	for (let round = 0; ; round++) {
		const present = new Set(session.quill.stories.flatMap((_, index) => readAnchors(session.quill, index).map((anchor) => anchor.id)));
		const gone = inlineEntries(session).filter((entry) => !present.has(entry.id));
		if (!gone.length) return;
		if (round > 64) refusePub('The list of shapes in texts is damaged');
		for (const { shape } of gone) {
			leaveText(session, shape);
			deleteShape(session, shape);
		}
	}
}
