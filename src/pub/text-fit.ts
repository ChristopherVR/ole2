/**
 * Text that changes its size to fit its frame. The setting is in the list of
 * stories, next to the size the text had before Publisher shrank it; the text
 * itself has the size that is shown.
 *
 * @module pub/text-fit
 */
import { objectType, PO, type PubObject } from './contents.js';
import { setFields } from './edit-shapes.js';
import { childrenOf, FT, longField, numberOf, structField, withField, wordField, type PubField } from './fields.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

export type PubTextFit = 'none' | 'bestFit' | 'shrink';
/** The entries of the list of stories. */
const LIST = 2;
const ITEM = { story: 1, whole: 4, fit: 5, sizeBefore: 8 } as const;
const STORED: Readonly<Record<PubTextFit, number>> = { none: 0, bestFit: 1, shrink: 3 };
/** Frames that show the text, when there is more than one. */
const FRAME_COUNT = 2;
/** Number of the entry in the layout summary. */
const LAYOUT_ID = 7;
const FLOAT = 0x58;
/** What Publisher stores for a text that never changed its size. */
const UNFITTED = new Uint8Array([0x7c, 0x96, 0x18, 0xcb]);

const listOf = (session: PubSession): PubObject | undefined => [...session.contents.objects.values()].find((object) => objectType(object) === PO.storyIndex);
const itemOf = (session: PubSession, story: number): PubField | undefined =>
	childrenOf(listOf(session)?.fields, LIST).find((item) => numberOf(item.fields, ITEM.story) === story);
function setItem(session: PubSession, story: number, change: (fields: readonly PubField[]) => readonly PubField[]): void {
	const list = listOf(session) ?? refusePub('The publication has no list of its texts');
	const isOwn = (item: PubField): boolean => numberOf(item.fields, ITEM.story) === story;
	// A text that is new in this edit is not in the list yet.
	const added = itemOf(session, story) ? [] : [structField(0, [longField(ITEM.story, story), ...[ITEM.sizeBefore, ITEM.sizeBefore + 1].map((id) => ({ id, type: FLOAT, data: UNFITTED }))])];
	setFields(session, list.handle, (fields) => {
		const items = [...childrenOf(fields, LIST), ...added].map((item) => (isOwn(item) ? { ...item, fields: change(item.fields ?? []) } : item));
		return withField(fields, LIST, { id: LIST, type: FT.array, fields: items });
	});
}

export function readTextFit(session: PubSession, story: number): PubTextFit {
	const value = numberOf(itemOf(session, story)?.fields, ITEM.fit);
	return value === STORED.bestFit ? 'bestFit' : value === STORED.shrink ? 'shrink' : 'none';
}
/** Size of shrunk text before Publisher changed it, or undefined. */
export function sizeBefore(session: PubSession, story: number): number | undefined {
	const data = itemOf(session, story)?.fields?.find((field) => field.id === ITEM.sizeBefore)?.data;
	const value = data?.length === 4 ? new DataView(data.buffer, data.byteOffset).getFloat32(0, true) : -1;
	return value > 0 ? value : undefined;
}
export function setSizeBefore(session: PubSession, story: number, size: number | undefined): void {
	const data = new Uint8Array(UNFITTED);
	if (size !== undefined) new DataView(data.buffer).setFloat32(0, size, true);
	setItem(session, story, (fields) => withField(fields, ITEM.sizeBefore, { id: ITEM.sizeBefore, type: FLOAT, data }));
}
/** Words of a new text can be divided at the end of a line. */
export const readHyphenation = (session: PubSession, story: number): boolean => !itemOf(session, story)?.fields?.some((field) => field.id === ITEM.whole);
export function setHyphenation(session: PubSession, story: number, value: boolean): void {
	if (typeof value !== 'boolean') refusePub('Hyphenation is true or false');
	setItem(session, story, (fields) => withField(fields, ITEM.whole, value ? undefined : { id: ITEM.whole, type: FT.none, data: new Uint8Array(0) }));
}
/** Give a text that was just copied the setting of the first one. */
export function copyTextFit(session: PubSession, story: number, copy: number): void {
	const item = itemOf(session, story);
	const list = listOf(session);
	if (!item?.fields || !list) return;
	// The number of frames and the layout belong to the first text; the mark of a table has to stay.
	const kept = item.fields.filter((field) => field.id > FRAME_COUNT && field.id !== LAYOUT_ID);
	setFields(session, list.handle, (fields) =>
		fields.map((field) => (field.id === LIST && field.fields ? { ...field, fields: [...field.fields, structField(0, [longField(ITEM.story, copy), ...kept])] } : field)),
	);
}
export function setTextFit(session: PubSession, story: number, fit: PubTextFit): void {
	if (!Object.hasOwn(STORED, fit)) refusePub('Text fits by "none", "bestFit" or "shrink"');
	if (readTextFit(session, story) === fit) return;
	if (fit !== 'none' && session.framesOf(story).length > 1) refusePub('Text in linked frames cannot change its size to fit');
	setItem(session, story, (fields) => withField(fields, ITEM.fit, fit === 'none' ? undefined : wordField(ITEM.fit, STORED[fit], FT.short)));
}
