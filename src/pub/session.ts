/**
 * The three streams of a publication, parsed together, and the shape and page
 * lists read from them. An edit changes one session and encodes it.
 *
 * @module pub/session
 */

import { RT } from '../ppt/record-types.js';
import type { EditSession } from '../ppt/edit/session.js';
import { container } from '../ppt/edit/record-node.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from '../ole2-tree-write.js';
import { childHandles, encodeContents, objectFields, objectOwner, objectType, parseContents, PO, type PubContents, type PubObject } from './contents.js';
import { ART, BACKGROUND_DRAWING, clientFields, encodeEscher, PAGE_DRAWING, parseEscher, stampClientRecords, type ArtNode, type PubEscher } from './escher.js';
import { childrenOf, fieldOf, isTrue, numberOf, PubFormatError, textOf, type PubField } from './fields.js';
import { decodeColor, readTextTables, type TextTables } from './text-format.js';
import { syncIndexes } from './indexes.js';
import { lastLayoutId, rebuildLayout } from './layout.js';
import { refusePub } from './refusal.js';
import { SHAPE } from './shape-fields.js';
import { encodeQuill, parseQuill, type PubQuill } from './quill.js';

const PATHS = {
	contents: 'Contents',
	escher: 'Escher/EscherStm',
	delay: 'Escher/EscherDelayStm',
	quill: 'Quill/QuillSub/CONTENTS',
} as const;

/** Fields of the objects in the Contents stream. */
export const DOC = { names: 0x18, web: 0x0c, bars: 0x3b, pages: 2, size: 0x12, scheme: 0x22, printing: 3, pageCount: 0x23, masterCount: 0x2d } as const;
export const PAGE = {
	count: 1, shapes: 2, guides: 3, centre: 5, place: 6, ignoreMaster: 7, web: 9, background: 0x0a, form: 0x0b, master: 0x0d,
	abbreviation: 0x0e, description: 0x0f, role: 0x10, scratchCentre: 0x11,
} as const;
/** What a page is; the halves of a two-page master have roles of their own. */
export const PAGE_ROLE = { left: 0, right: 1, master: 3, page: 5 } as const;
const INTERNAL_PAGES = 4;
export type PubPageKind = 'page' | 'master' | 'other';
export interface PageRecord {
	readonly handle: number;
	readonly fields: readonly PubField[];
	readonly kind: PubPageKind;
}
/** One shape of the page drawing with the groups around it, outermost first. */
export interface ShapeRecord {
	readonly handle: number;
	/** The shape record that carries properties; for a group, the group's own. */
	readonly shape: ArtNode;
	/** What the parent container holds: the shape, or the whole group. */
	readonly unit: ArtNode;
	readonly parent: ArtNode;
	readonly groups: readonly ArtNode[];
}

const childOf = (node: ArtNode, type: number): ArtNode | undefined => node.children?.find((child) => child.type === type);
export const isGroup = (unit: ArtNode): boolean => unit.type === ART.shapes;
/** Object number a shape record belongs to. */
export const handleOf = (shape: ArtNode): number | undefined => numberOf(clientFields(childOf(shape, ART.data)), 1);

const inReadingOrder = (frames: PubObject[]): number[] =>
	frames.sort((a, b) => (numberOf(a.fields, SHAPE.order) ?? 0) - (numberOf(b.fields, SHAPE.order) ?? 0)).map((object) => object.handle);

export class PubSession {
	contents: PubContents;
	quill: PubQuill;
	readonly escher: PubEscher;
	/** Picture data, in the order the picture store names it. */
	pictures: Uint8Array;
	readonly #opened: PubQuill;
	/** Every storage and stream of the file; the ones below `Objects` hold embedded files. */
	nodes: CompoundFileNode[];
	readonly #options: ReturnType<typeof listCompoundFile>['options'];
	#shapes: ReadonlyMap<number, ShapeRecord> | undefined;
	#pages: { contents: PubContents; pages: readonly PageRecord[] } | undefined;
	#tables: { quill: PubQuill; contents: PubContents; tables: TextTables } | undefined;

	constructor(bytes: Uint8Array) {
		const { nodes, options } = listCompoundFile(bytes);
		this.nodes = nodes;
		this.#options = options;
		const read = (path: string): Uint8Array => {
			const data = nodes.find((node) => node.path.join('/') === path)?.data;
			if (!data) throw new PubFormatError(`Publisher stream ${path} is missing`);
			return data;
		};
		this.contents = parseContents(read(PATHS.contents));
		this.quill = parseQuill(read(PATHS.quill));
		this.#opened = this.quill;
		this.escher = parseEscher(read(PATHS.escher));
		this.pictures = nodes.find((node) => node.path.join('/') === PATHS.delay)?.data ?? new Uint8Array();
	}

	/** The container with the changed streams; everything else is kept. */
	encode(): Uint8Array {
		const remembered = lastLayoutId(this.#opened);
		this.contents = syncIndexes(this.contents, this.quill.stories.map((story) => story.id), remembered);
		if (this.quill !== this.#opened) this.quill = rebuildLayout(this, remembered);
		stampClientRecords(this.escher);
		const next = new Map<string, Uint8Array>([
			[PATHS.contents, encodeContents(this.contents)],
			[PATHS.escher, encodeEscher(this.escher)],
			[PATHS.quill, encodeQuill(this.quill)],
		]);
		const { nodes } = this;
		const hasDelay = nodes.some((node) => node.path.join('/') === PATHS.delay);
		if (hasDelay || this.pictures.length) next.set(PATHS.delay, this.pictures);
		const kept = nodes.map((node) => {
			const data = next.get(node.path.join('/'));
			return data ? { ...node, data } : node;
		});
		if (!hasDelay && this.pictures.length) kept.push({ path: PATHS.delay.split('/'), data: this.pictures });
		return buildCompoundFile(kept, this.#options);
	}

	object(handle: number): PubObject {
		const object = this.contents.objects.get(handle);
		if (!object) throw new PubFormatError(`Publisher object ${handle} is missing`);
		return object;
	}
	fields(handle: number): readonly PubField[] {
		return objectFields(this.object(handle));
	}
	get document(): PubObject {
		for (const object of this.contents.objects.values()) if (objectType(object) === PO.document) return object;
		throw new PubFormatError('Publisher document object is missing');
	}
	get pageSize(): { width: number; height: number } {
		const size = childrenOf(objectFields(this.document), DOC.size);
		const width = numberOf(size, 1);
		const height = numberOf(size, 2);
		if (!width || !height) throw new PubFormatError('Publisher page size is missing');
		return { width, height };
	}
	/** Master pages, which have layout guides, come first, then the pages, then four pages Publisher uses itself. */
	get pages(): readonly PageRecord[] {
		if (this.#pages?.contents !== this.contents) this.#pages = { contents: this.contents, pages: this.#readPages() };
		return this.#pages.pages;
	}
	#readPages(): PageRecord[] {
		const pages = childHandles(objectFields(this.document), DOC.pages).map((handle) => {
			const fields = this.fields(handle);
			return { handle, fields, master: fieldOf(fields, PAGE.guides) !== undefined };
		});
		const own = new Set(pages.filter((page) => !page.master).slice(0, -INTERNAL_PAGES).map((page) => page.handle));
		return pages.map(({ handle, fields, master }) => ({
			handle,
			fields,
			kind: master ? 'master' : own.has(handle) ? 'page' : 'other',
		}));
	}
	page(handle: number): PageRecord {
		const page = this.pages.find((item) => item.handle === handle);
		if (!page) throw new PubFormatError(`Publisher page ${handle} is missing`);
		return page;
	}
	/** Check that a number names a page of the publication. */
	publicationPage(handle: number): PageRecord {
		const page = this.pages.find((item) => item.handle === handle && item.kind === 'page');
		return page ?? refusePub('The publication has no page with this id');
	}
	/** RRGGBB per slot; an empty slot is black. */
	get scheme(): readonly (string | undefined)[] {
		const handle = numberOf(objectFields(this.document), DOC.scheme);
		if (handle === undefined || !this.contents.objects.has(handle)) return [];
		return childrenOf(this.fields(handle), 2).map((slot) => decodeColor(numberOf(slot.fields, 1) ?? 0, [])?.rgb);
	}
	get tables(): TextTables {
		if (this.#tables?.quill !== this.quill || this.#tables.contents !== this.contents)
			this.#tables = { quill: this.quill, contents: this.contents, tables: readTextTables(this.quill, this.scheme) };
		return this.#tables.tables;
	}

	/** Container of the shapes on all pages. */
	get canvas(): ArtNode {
		return this.canvasOf(PAGE_DRAWING);
	}
	canvasOf(number: number): ArtNode {
		const drawing = this.escher.drawings.find((item) => item.number === number);
		const canvas = drawing && childOf(drawing.node, ART.shapes);
		if (!canvas?.children) throw new PubFormatError('Publisher page drawing is missing');
		return canvas;
	}
	/** Shape records of the page backgrounds by object number. */
	get backgrounds(): ReadonlyMap<number, ArtNode> {
		if (!this.escher.drawings.some((item) => item.number === BACKGROUND_DRAWING)) return new Map();
		return new Map(
			this.canvasOf(BACKGROUND_DRAWING).children!.flatMap((shape) => {
				const handle = shape.type === ART.shape ? handleOf(shape) : undefined;
				return handle === undefined ? [] : [[handle, shape] as const];
			}),
		);
	}
	backgroundOf(page: number): ArtNode | undefined {
		const handle = numberOf(this.fields(page), PAGE.background);
		return handle === undefined ? undefined : this.backgrounds.get(handle);
	}
	/** Shapes by object number, back to front. */
	get shapes(): ReadonlyMap<number, ShapeRecord> {
		if (this.#shapes) return this.#shapes;
		const found = new Map<number, ShapeRecord>();
		const visit = (parent: ArtNode, groups: readonly ArtNode[]): void => {
			for (const unit of parent.children!.slice(1)) {
				if (unit.type !== ART.shape && unit.type !== ART.shapes) continue;
				const shape = isGroup(unit) ? unit.children?.[0] : unit;
				if (shape?.type !== ART.shape || !shape.children) throw new PubFormatError('Invalid Publisher group');
				const handle = handleOf(shape);
				if (handle !== undefined && this.contents.objects.has(handle)) {
					if (found.has(handle)) throw new PubFormatError('Two shapes share one Publisher object');
					found.set(handle, { handle, shape, unit, parent, groups });
				}
				if (isGroup(unit)) visit(unit, [...groups, unit]);
			}
		};
		visit(this.canvas, []);
		return (this.#shapes = found);
	}
	shape(handle: number): ShapeRecord {
		const shape = this.shapes.get(handle);
		if (!shape) throw new PubFormatError(`Publisher shape ${handle} is missing`);
		return shape;
	}
	/** Call after adding, removing or moving shape records. */
	shapesChanged(): void {
		this.#shapes = undefined;
	}
	/** The page for shapes beside the pages. Publisher keeps empty pages behind it. */
	get scratchPage(): PageRecord | undefined {
		return this.pages.find((page) => page.kind === 'other');
	}
	/** The hidden page with one bar of every set for web navigation, which Publisher copies for new pages. */
	get barPage(): PageRecord | undefined {
		return this.pages.filter((page) => page.kind === 'other')[2];
	}
	/** Shapes directly on a page or in a group, back to front. */
	shapesOf(owner: number): ShapeRecord[] {
		return [...this.shapes.values()].filter((shape) => objectOwner(this.object(shape.handle)) === owner);
	}

	/** Handles of the shapes that show a story, in reading order. */
	framesOf(storyId: number): number[] {
		return inReadingOrder([...this.contents.objects.values()].filter((object) => object.fields && numberOf(object.fields, SHAPE.story) === storyId));
	}
	/** The same for every story at once. */
	get framesByStory(): ReadonlyMap<number, readonly number[]> {
		const found = new Map<number, PubObject[]>();
		for (const object of this.contents.objects.values()) {
			const story = object.fields && numberOf(object.fields, SHAPE.story);
			if (story === undefined) continue;
			const frames = found.get(story);
			if (frames) frames.push(object);
			else found.set(story, [object]);
		}
		return new Map([...found].map(([story, frames]) => [story, inReadingOrder(frames)]));
	}
	storyIndex(storyId: number): number {
		const index = this.quill.stories.findIndex((story) => story.id === storyId);
		if (index < 0) throw new PubFormatError(`Publisher story ${storyId} is missing`);
		return index;
	}

	/**
	 * The drawing group under the records that a presentation keeps it in, so
	 * that the picture store code of the PPT editor works on it unchanged.
	 */
	get store(): EditSession {
		const document = container(RT.Document, [container(RT.DrawingGroup, [this.escher.group])]);
		const owner = this;
		const session = {
			document,
			editDocument: () => document,
			gradients: new WeakMap(),
			get pictures(): Uint8Array {
				return owner.pictures;
			},
			set pictures(value: Uint8Array) {
				owner.pictures = value;
			},
		};
		return session as unknown as EditSession;
	}
}
export const pageName = (fields: readonly PubField[]): string | undefined => textOf(fields, PAGE.description) || undefined;
export const ignoresMaster = (fields: readonly PubField[]): boolean => isTrue(fields, PAGE.ignoreMaster);
/** The colour scheme with black for colours that are missing. */
export const schemeOf = (session: PubSession): string[] => session.scheme.map((color) => color ?? '000000');
