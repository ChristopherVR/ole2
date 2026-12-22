/**
 * Files that Publisher saves as "Publisher 98" and "Publisher 2000": reading
 * them and replacing their text. The text stream is close to the current one,
 * but Contents holds fixed records: a type byte, two sizes, then values at
 * fixed places, found through the 10 byte entries of a directory.
 *
 * There is no published specification. The places were found by saving one
 * publication in every format, and only values matched that way are returned;
 * `notRead` names the rest.
 *
 * @module pub/publisher98
 */

import { UnsupportedOle2EditError } from '../ole2-document-base.js';
import { readCompoundFileStream } from '../ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from '../ole2-tree-write.js';
import { PptEditRefusal } from '../ppt/edit/text-body.js';
import { replaceStoryText } from './edit-text.js';
import { fieldOf, FT, parseFields, PubFormatError, textOf, viewOf } from './fields.js';
import { EMU, handles, need, Reader, readItems, readScheme, round, T } from './publisher98-shapes.js';
import { readStories } from './publisher98-text.js';
import type { Pub98Page, Pub98Publication, Pub98Story } from './publisher98-types.js';
import { encodeQuill, parseQuill, withChunk } from './quill.js';
import { refusePub } from './refusal.js';

export { PubFormatError } from './fields.js';
export type * from './publisher98-types.js';

const NOT_READ = Object.freeze([
	'lists', 'fill patterns', 'border art', 'text wrapping', 'cropping of pictures', 'shadows', 'adjusted forms', 'margin guides',
	'fields other than links',
]);
const TEXT_PATH = ['Quill', 'QuillSub', 'CONTENTS'] as const;
const LAYOUT = 'MCLD';
const INTERNAL_PAGES = 3;
/** Place of the mark on a page that hides its master page. */
const IGNORE_MASTER = 0x18;
/** Number of record types, which tells the versions apart. */
const VERSIONS: Readonly<Record<number, { name: '98' | '2000'; shift: number }>> = {
	0x59: { name: '98', shift: 0 },
	// Two more bytes in front of the colours.
	0x5e: { name: '2000', shift: 2 },
};

/**
 * Read a Publisher 98 or 2000 publication. Returns undefined for any other
 * file and throws `PubFormatError` for a damaged one.
 */
export function readPublisher98(bytes: Uint8Array): Pub98Publication | undefined {
	const contents = readCompoundFileStream(bytes, ['Contents']);
	const text = readCompoundFileStream(bytes, TEXT_PATH);
	if (!contents || !text || contents.length < 0x30 || contents[0] !== 0xe8 || contents[1] !== 0xac || contents[2] !== 0x22 || contents[3] !== 0) return undefined;
	const version = VERSIONS[viewOf(contents).getUint16(0x22, true)];
	if (!version) throw new PubFormatError('Unknown version of the Publisher Contents stream');
	const items = readItems(contents);
	const document = [...items.values()].find((item) => item.type === T.document);
	if (!document) throw new PubFormatError('Publisher document object is missing');
	need(document, 0x1c);
	const size = { width: document.view.getUint32(0x14, true) / EMU, height: document.view.getUint32(0x18, true) / EMU };
	if (!size.width || !size.height) throw new PubFormatError('Publisher page size is missing');
	const scheme = readScheme(items);
	const quill = parseQuill(text);
	const reader = new Reader(items, scheme, version.shift, quill, size);
	const listed = handles(document).map((id) => reader.item(id));
	if (listed.some((page) => page.type !== T.page)) throw new PubFormatError('Invalid Publisher page list');
	const names = new Map<number, string>();
	for (const item of items.values()) {
		if (item.type !== T.settings || item.data.length <= 0x10 || names.has(item.owner)) continue;
		const name = fieldOf(parseFields(item.data, 0x10), 1);
		if (name?.data) names.set(item.owner, textOf([{ ...name, type: FT.text }], 1) ?? '');
	}
	// Masters have layout guides; an extra page in front of them and the last three belong to Publisher.
	const guides = listed.map((page) => page.view.getUint16(4, true) !== 0);
	const firstMaster = guides.indexOf(true);
	const masters = listed.filter((_, i) => guides[i]).map((page) => page.id);
	const middle = size.width / 2;
	const pages = listed.map((page, i): Pub98Page => {
		const kind = guides[i] ? 'master' : i > firstMaster && i < listed.length - INTERNAL_PAGES ? 'page' : 'other';
		const name = names.get(page.id);
		// Two masters are the right and the left half of one spread, whose middle is the origin.
		const centre = kind === 'master' && masters.length === 2 ? (page.id === masters[0] ? 0 : size.width) : middle;
		const turn = masters.length === 2 ? (listed.slice(firstMaster + masters.length, i).length + 1) % 2 : 0;
		const master = kind === 'page' && masters.length <= 2 ? masters[turn] : undefined;
		need(page, IGNORE_MASTER + 2);
		const ignoreMaster = kind === 'page' && page.view.getUint16(IGNORE_MASTER, true) !== 0;
		return Object.freeze({ id: page.id, kind, ignoreMaster, ...(name ? { name } : {}), ...(master ? { masterId: master } : {}), shapes: Object.freeze(handles(page).map((id) => reader.shape(id, centre))) });
	});
	return Object.freeze({
		version: version.name,
		pageSize: Object.freeze({ width: round(size.width), height: round(size.height) }),
		colorScheme: Object.freeze(scheme),
		pages: Object.freeze(pages),
		stories: Object.freeze(readStories(quill, scheme)),
		notRead: NOT_READ,
	});
}

export interface Pub98TextEdit {
	readonly storyId: number;
	/** Replace this part of the text; both ends default to those of the story. */
	readonly start?: number;
	readonly end?: number;
	readonly text: string;
}
/**
 * Replace text of a Publisher 98 or 2000 file and return the new file. New
 * text looks like the text it replaces. Everything else is kept, including the
 * stored layout, which Publisher makes again when it opens the file.
 */
export function replacePublisher98Text(bytes: Uint8Array, edit: Pub98TextEdit): Uint8Array {
	try {
		if (!readPublisher98(bytes)) refusePub('The file is not a Publisher 98 or 2000 publication');
		const { nodes, options } = listCompoundFile(bytes);
		const stream = nodes.find((node) => node.path.join('/') === TEXT_PATH.join('/'));
		if (!stream?.data) return refusePub('The publication has no text');
		const quill = parseQuill(stream.data);
		const index = quill.stories.findIndex((story) => story.id === edit.storyId);
		const story = quill.stories[index] ?? refusePub('The publication has no story with this id');
		const range = { start: edit.start ?? 0, end: edit.end ?? story.end - story.start - 1 };
		const changed = replaceStoryText(quill, index, range, edit.text);
		const layout = quill.chunks.find((chunk) => chunk.name === LAYOUT);
		const data = encodeQuill(layout ? withChunk(changed, LAYOUT, layout.index, layout.data, layout.format) : changed);
		const result = buildCompoundFile(nodes.map((node) => (node === stream ? { ...node, data } : node)), options);
		const [before, after] = [bytes, result].map((file) => readPublisher98(file)!.stories);
		const others = (stories: readonly Pub98Story[]): string => JSON.stringify(stories.filter((item) => item.id !== edit.storyId));
		if (others(before!) !== others(after!)) throw new PubFormatError('The edit would change other text');
		return result;
	} catch (error) {
		if (error instanceof PptEditRefusal || error instanceof PubFormatError) throw new UnsupportedOle2EditError(error.message);
		throw error;
	}
}
