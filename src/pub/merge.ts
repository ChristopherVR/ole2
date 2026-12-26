/**
 * Merging a publication with records that the caller supplies: a copy of all
 * pages for each record, or for a catalogue as many copies of the merge area
 * as there are records.
 *
 * @module pub/merge
 */

import { encodePicture } from '../ppt/edit/pictures.js';
import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { writeCrop } from '../ppt/edit/shape-insert.js';
import { naturalSize } from '../legacy-excel-object-edit.js';
import { objectType, PO } from './contents.js';
import { copyShapes } from './edit-copy.js';
import { duplicatePages } from './edit-pages.js';
import { deleteShape, ownedObjects, replacePicture, setFields } from './edit-shapes.js';
import { removeStoryField } from './edit-fields.js';
import { editableText, formatRuns, replaceStoryText } from './edit-text.js';
import { numberOf, withField } from './fields.js';
import { frameOf, setFrame } from './geometry.js';
import { areaRepeat, mergeAreas, removeArea } from './merge-area.js';
import { selectRecords, type PubMergeSelectOptions } from './merge-select.js';
import { dropSource, mergeColumns, readMailMerge, tokenColumn, type PubMergeColumn } from './merge-source.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { readCellEnds, readTokens } from './tokens.js';

/** Values by the name of their column: text, or the bytes of a picture. Missing values leave the field empty. */
export type PubMergeRecord = Readonly<Record<string, string | Uint8Array | null | undefined>>;
export interface PubMergeOptions extends PubMergeSelectOptions {
	/** Take only the records that the filters of the publication let through, in its sort order. */
	readonly applyFilters?: boolean;
	/** Gives the bytes of a picture when the list holds its path, as in Publisher; undefined leaves it empty. */
	readonly picture?: (path: string) => Uint8Array | undefined;
}
const MAX_RECORDS = 10_000;
/** Shapes that a merged publication may have, to keep it one that Publisher can open. */
const MAX_COPIES = 50_000;

/** Values in the order of the columns. */
function valuesOf(record: PubMergeRecord, columns: readonly PubMergeColumn[], picture?: PubMergeOptions['picture']): (string | Uint8Array | undefined)[] {
	if (typeof record !== 'object' || record === null) refusePub('A merge record must be an object');
	const given = new Map(Object.entries(record).map(([name, value]) => [name.toLowerCase(), value]));
	return columns.map(({ name, type }) => {
		const stored = given.get(name.toLowerCase()) ?? undefined;
		const value = type === 'picture' && typeof stored === 'string' && stored && picture ? picture(stored) : stored;
		if (value === undefined || value === '') return undefined;
		if (type === 'picture' ? !(value instanceof Uint8Array) : typeof value !== 'string') refusePub(`The merge column ${name} needs ${type === 'picture' ? 'the bytes of a picture' : 'text'}`);
		return typeof value === 'string' ? editableText(value) : value;
	});
}

/** Fill in the fields of a story. */
function mergeStory(session: PubSession, storyId: number, values: readonly (string | Uint8Array | undefined)[], suppress: boolean): void {
	const index = session.storyIndex(storyId);
	const tokens = (readTokens(session.quill, index)?.tokens ?? []).filter((token) => tokenColumn(token) !== undefined);
	if (!tokens.length) return;
	const textAt = (column: number): string => (typeof values[column] === 'string' ? values[column] : '');
	const lines = new Set<number>();
	for (const token of [...tokens].reverse()) {
		const value = textAt(tokenColumn(token)!);
		session.quill = replaceStoryText(session.quill, index, { start: token.start, end: token.start + token.length }, value);
	}
	if (!suppress) return;
	// Paragraphs of which nothing but an empty field was left.
	let moved = 0;
	const { start: base } = session.quill.stories[index]!;
	for (const token of tokens) {
		const value = textAt(tokenColumn(token)!);
		const at = base + token.start + moved;
		moved += value.length - token.length;
		const { text } = session.quill;
		if (!value && text[at] === '\r' && (at === base || text[at - 1] === '\r')) lines.add(at - base);
	}
	for (const line of [...lines].sort((a, b) => b - a)) dropLine(session, index, line);
}
/** Take an empty paragraph out. The ones around it keep their look. */
function dropLine(session: PubSession, index: number, at: number): void {
	const { quill } = session;
	const { start, end } = quill.stories[index]!;
	const cells = readCellEnds(quill, index);
	if (start + at === end - 1 || cells?.includes(at)) return;
	const next = quill.paragraphs.find((run) => run.end > start + at + 1)!.fields;
	const changed = replaceStoryText(quill, index, { start: at, end: at + 1 }, '');
	const last = changed.text.indexOf('\r', start + at);
	session.quill = { ...changed, paragraphs: formatRuns(changed.paragraphs, last, last + 1, () => [...next]) };
}

/** Show a picture in a frame, cut at two sides so that it fills it. */
function showPicture(session: PubSession, handle: number, data: Uint8Array): void {
	const picture = encodePicture(data);
	const size = naturalSize(picture, data);
	replacePicture(session, session.shape(handle), data, 'picture');
	const { shape } = session.shape(handle);
	const frame = frameOf(session, session.shape(handle))!;
	const wanted = frame.width / frame.height;
	const own = size.width / size.height;
	const [across, along] = own > wanted ? [(1 - wanted / own) / 2, 0] : [0, (1 - own / wanted) / 2];
	setProps(shape, new Map([[PROP.pictureIndex, getProp(shape, PROP.pictureIndex)]]));
	writeCrop(shape, { left: across, right: across, top: along, bottom: along });
}

/** Fill in everything that some objects own. */
function fill(session: PubSession, roots: readonly number[], values: readonly (string | Uint8Array | undefined)[], suppress: boolean): void {
	const objects = roots.flatMap((root) => ownedObjects(session, root));
	const stories = new Set<number>();
	for (const handle of objects) {
		const object = session.object(handle);
		const story = numberOf(object.fields, SHAPE.story);
		if (story !== undefined) stories.add(story);
		const column = objectType(object) === PO.shape ? numberOf(object.fields, SHAPE.mergeColumn) : undefined;
		if (!column) continue;
		setFields(session, handle, (fields) => withField(fields, SHAPE.mergeColumn, undefined));
		const picture = values[column - 1];
		if (picture instanceof Uint8Array) showPicture(session, handle, picture);
	}
	for (const story of stories) mergeStory(session, story, values, suppress);
}

const pageHandles = (session: PubSession): number[] => session.pages.filter((page) => page.kind === 'page').map((page) => page.handle);

export function mergeRecords(session: PubSession, given: readonly PubMergeRecord[], options: PubMergeOptions = {}): void {
	const source = readMailMerge(session);
	if (!source) refusePub('The publication has no merge list');
	const records = options.applyFilters ? selectRecords(source, given, options) : given;
	if (options.applyFilters && !records.length) refusePub('The filters of the publication let no record through');
	if (!Array.isArray(records) || !records.length || records.length > MAX_RECORDS) refusePub(`Merging needs 1 to ${MAX_RECORDS} records`);
	const columns = mergeColumns(session);
	const rows = records.map((record) => valuesOf(record, columns, options.picture));
	const { suppressBlankLines } = source;
	const [area] = mergeAreas(session);
	const budget = (shapes: number): void => {
		if (shapes > MAX_COPIES) refusePub(`The merged publication would have more than ${MAX_COPIES} shapes`);
	};
	const pages = pageHandles(session);
	if (source.kind === 'catalog') {
		if (!area) refusePub('A catalogue needs a merge area');
		budget(records.length * session.shapesOf(area.handle).length);
		mergeCatalog(session, area.handle, rows, suppressBlankLines);
	} else {
		budget(records.length * pages.flatMap((page) => session.shapesOf(page)).length);
		const sets = rows.map((_row, i) => (i ? duplicatePages(session, pages, pageHandles(session).at(-1)!) : pages));
		sets.forEach((set, i) => fill(session, set, rows[i]!, suppressBlankLines));
	}
	// Fields beside the merge area keep the name of their column as text, as in Publisher.
	plainFields(session);
	dropSource(session);
}
function plainFields(session: PubSession): void {
	session.quill.stories.forEach((_story, index) => {
		for (const token of readTokens(session.quill, index)?.tokens ?? [])
			if (tokenColumn(token) !== undefined) session.quill = removeStoryField(session.quill, index, token.start, true);
	});
	for (const object of [...session.contents.objects.values()])
		if (objectType(object) === PO.shape && numberOf(object.fields, SHAPE.mergeColumn) !== undefined) setFields(session, object.handle, (fields) => withField(fields, SHAPE.mergeColumn, undefined));
}

function mergeCatalog(session: PubSession, area: number, rows: readonly (readonly (string | Uint8Array | undefined)[])[], suppress: boolean): void {
	const frame = frameOf(session, session.shape(area))!;
	const { columns, rows: lines } = areaRepeat(session, area);
	const page = [...session.pages].find((item) => session.shapesOf(item.handle).some((shape) => shape.handle === area))!.handle;
	const items = removeArea(session, area);
	const each = columns * lines;
	// Every page keeps the items at their first place until its own copies are made.
	const others = session.shapesOf(page).map((shape) => shape.handle);
	const places = items.map((item) => others.indexOf(item));
	const pages = [page];
	for (let i = each; i < rows.length; i += each) pages.push(...duplicatePages(session, [page], pages.at(-1)!));
	pages.forEach((target, number) => {
		const shapes = session.shapesOf(target).map((shape) => shape.handle);
		const first = places.map((place) => shapes[place]!);
		const own = rows.slice(number * each, (number + 1) * each);
		const sets = own.map((_row, i) => {
			const copies = copyShapes(session, target, first);
			copies.forEach((copy) => {
				const box = frameOf(session, session.shape(copy))!;
				setFrame(session, session.shape(copy), { ...box, x: box.x + (i % columns) * frame.width, y: box.y + Math.floor(i / columns) * frame.height });
			});
			return copies;
		});
		for (const shape of first) deleteShape(session, shape);
		sets.forEach((set, i) => fill(session, set, own[i]!, suppress));
	});
}
