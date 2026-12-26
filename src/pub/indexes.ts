/**
 * Two lists Publisher keeps beside the shapes and stories: which frames show a
 * story, and which stories exist. Publisher refuses a file in which either list
 * disagrees with the rest, so both are derived again before writing.
 *
 * @module pub/indexes
 */

import { editObjects, objectType, PO, withFields, type PubContents, type PubObject } from './contents.js';
import {
	childrenOf,
	encodeFields,
	FT,
	longField,
	numberOf,
	sameBytes,
	structField,
	withField,
	wordField,
	type PubField,
} from './fields.js';
import { SHAPE } from './shape-fields.js';

const STORY_ID = 1;
/** Number of linked frames, when there is more than one. */
const FRAME_COUNT = 2;
const IS_TABLE = 3;
const LAYOUT_ID = 7;
/** A float every publication stores twice for a story whose text was never fitted. */
const UNFITTED = new Uint8Array([0x7c, 0x96, 0x18, 0xcb]);
const FRAMES: ReadonlySet<number> = new Set([PO.shape, PO.line]);

const objectOf = (contents: PubContents, type: number): PubObject | undefined =>
	[...contents.objects.values()].find((object) => objectType(object) === type);

function writeList(contents: PubContents, object: PubObject, items: readonly PubField[]): PubContents {
	const old = object.fields ?? [];
	const listed = items.length ? [longField(1, items.length), { id: 2, type: FT.array, fields: items }] : [];
	const fields = [...listed, ...old.filter((field) => field.id > 2)];
	if (sameBytes(encodeFields(fields), encodeFields(old))) return contents;
	const entry = withField(object.entry, 0x0b, fields.length ? wordField(0x0b, 1) : undefined);
	return editObjects(contents, (objects) => objects.set(object.handle, { ...withFields(object, fields), entry }));
}

/** Text frames other than tables, by story and place in the chain. */
function indexFrames(contents: PubContents): PubContents {
	const index = objectOf(contents, PO.frameIndex);
	if (!index) return contents;
	const frames = [...contents.objects.values()]
		.flatMap((object) => {
			const story = FRAMES.has(objectType(object)) ? numberOf(object.fields, SHAPE.story) : undefined;
			return story === undefined ? [] : [{ story, order: numberOf(object.fields, SHAPE.order) ?? 0, handle: object.handle }];
		})
		.sort((a, b) => a.story - b.story || a.order - b.order);
	return writeList(
		contents,
		index,
		frames.map(({ story, order, handle }) =>
			structField(0, [longField(1, story), ...(order ? [longField(2, order)] : []), longField(3, handle, FT.link)]),
		),
	);
}

/** Every story of the text stream; `lastLayout` is the highest layout id used so far. */
function indexStories(contents: PubContents, stories: readonly number[], lastLayout: number): PubContents {
	const index = objectOf(contents, PO.storyIndex);
	if (!index) return contents;
	const tables = new Set<number>();
	for (const object of contents.objects.values())
		if (objectType(object) === PO.table) tables.add(numberOf(object.fields, SHAPE.story) ?? 0);
	const counts = new Map<number, number>();
	for (const object of contents.objects.values()) {
		const story = FRAMES.has(objectType(object)) ? numberOf(object.fields, SHAPE.story) : undefined;
		if (story !== undefined) counts.set(story, (counts.get(story) ?? 0) + 1);
	}
	const known = new Map(childrenOf(index.fields, 2).map((item) => [numberOf(item.fields, STORY_ID), item]));
	let last = [...known.values()].reduce((max, item) => Math.max(max, numberOf(item.fields, LAYOUT_ID) ?? 0), lastLayout);
	return writeList(
		contents,
		index,
		stories.map((id) => {
			const item =
				known.get(id) ??
				structField(0, [
					longField(STORY_ID, id),
					...(tables.has(id) ? [wordField(IS_TABLE, 0, FT.short)] : []),
					longField(LAYOUT_ID, ++last),
					{ id: 8, type: 0x58, data: UNFITTED },
					{ id: 9, type: 0x58, data: UNFITTED },
				]);
			const count = counts.get(id) ?? 1;
			const fields = withField(item.fields ?? [], FRAME_COUNT, count > 1 ? wordField(FRAME_COUNT, count) : undefined);
			// A copied text comes with its settings but without a layout.
			return { ...item, fields: numberOf(fields, LAYOUT_ID) === undefined ? withField(fields, LAYOUT_ID, longField(LAYOUT_ID, ++last)) : fields };
		}),
	);
}

export const syncIndexes = (contents: PubContents, stories: readonly number[], lastLayout: number): PubContents =>
	indexStories(indexFrames(contents), stories, lastLayout);

/** The layout id of each story that is shown, and the story it belongs to, by layout id. */
export function layoutIds(contents: PubContents): readonly { readonly layout: number; readonly story: number }[] {
	return childrenOf(objectOf(contents, PO.storyIndex)?.fields, 2)
		.map((item) => ({ layout: numberOf(item.fields, LAYOUT_ID) ?? 0, story: numberOf(item.fields, STORY_ID) ?? 0 }))
		.filter(({ layout }) => layout > 0)
		.sort((a, b) => a.layout - b.layout);
}
