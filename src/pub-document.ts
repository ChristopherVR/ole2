/** Editable model of Publisher 2002 and later publications (.pub). */

import { PptEditRefusal } from './ppt/edit/text-body.js';
import { addMaster, addPage, setPageSize, type PubMasterOptions } from './pub/edit-pages.js';
import { dropUnusedPictures } from './pub/edit-shapes.js';
import { addStyle, type PubStyleChange } from './pub/edit-styles.js';
import { colorSchemeName, setColorScheme } from './pub/edit-scheme.js';
import { collectPictures, type PubDesignPictures } from './pub/design-pictures.js';
import { frameOf } from './pub/geometry.js';
import { numberOf, PubFormatError } from './pub/fields.js';
import { tidyInlineShapes } from './pub/inline-shapes.js';
import { mergeRecords, type PubMergeOptions, type PubMergeRecord } from './pub/merge.js';
import { selectRecords, type PubMergeSelectOptions } from './pub/merge-select.js';
import { readMailMerge, setMailMerge, type PubMailMerge, type PubMailMergeChange } from './pub/merge-source.js';
import { PubPage, PubShape } from './pub/model.js';
import { isWeb, readNavigationSets, setWeb, type PubNavigationSet } from './pub/navigation-bars.js';
import { refusePub } from './pub/refusal.js';
import { PubSession } from './pub/session.js';
import { SHAPE } from './pub/shape-fields.js';
import { addBorderArt, borderArtNames, readBorderArtPictures, type PubBorderArtPictures } from './pub/shape-effects.js';
import { PubTextStyle } from './pub/style-model.js';
import { PubText, type PubHost } from './pub/text-model.js';
import { Ole2DocumentBase, UnsupportedOle2EditError, type Ole2DocumentCapabilities } from './ole2-document-base.js';

export { PubPage, PubShape } from './pub/model.js';
export type * from './pub/model.js';
export { PubTable, PubTableCell, type PubBorder, type PubCellSide } from './pub/table-model.js';
export type { PubCellDiagonal, PubCellRange } from './pub/edit-table.js';
export { PubText, type PubLink, type PubParagraph, type PubTextField, type PubTextRun } from './pub/text-model.js';
export type { PubLinkTarget } from './pub/edit-text.js';
export type { PubDatePattern, PubNewField, PubPageNumberOf, PubPhoneticGuide } from './pub/edit-fields.js';
export { PubTextStyle } from './pub/style-model.js';
export type { PubBorderArt, PubBorderArtChange, PubBorderArtPictures, PubPictureFormat, PubPictureFormatChange, PubRecolor, PubWrapDistances } from './pub/shape-effects.js';
export type { PubShadow, PubShadowChange } from './pub/shape-shadow.js';
export type { PubSide, PubSideLine, PubSideLines } from './pub/side-lines.js';
export type { PubGlow, PubGlowChange, PubReflection, PubReflectionChange } from './pub/shape-glow.js';
export type { Pub3d, Pub3dChange, Pub3dDirection, Pub3dLight, Pub3dMaterial, PubBevel, PubBevelType } from './pub/shape-3d.js';
export type { NewOleObject, PubEmbeddedObject, PubObjectFile } from './pub/ole-objects.js';
export type { PubFormControl, PubFormControlChange, PubFormControlItem, PubFormControlType } from './pub/form-controls.js';
export type { PubLayoutGuides, PubLayoutGuidesChange } from './pub/layout-guides.js';
export { pubDesignPictureNames, type PubDesignPictures } from './pub/design-pictures.js';
export type { PubDesignChoice, PubDesignOptions, PubNewDesignOptions } from './pub/redraw-design.js';
export type { PubDesignObject, PubDesignObjectChange, PubDesignPart, PubMonth } from './pub/design-objects.js';
export type { PubTextFit } from './pub/text-fit.js';
export type { PubMeasureOptions, PubTextExtent, PubTextLine, PubTextMeasure, PubTextSize } from './pub/text-measure.js';
export type { PubFormSettings, PubFormSettingsChange } from './pub/web-parts.js';
export type { PubStyleChange } from './pub/edit-styles.js';
export type { PubMasterOptions } from './pub/edit-pages.js';
export type { PubCalendarOptions } from './pub/calendar.js';
export type { PubNavigationBarOptions, PubNavigationLink, PubNavigationSet } from './pub/navigation-bars.js';
export type { PubInlineAlignment, PubInlinePlace } from './pub/inline-shapes.js';
export type { PubPagePosition } from './pub/edit-text.js';
export type { PubShapeLink } from './pub/shape-link.js';
export type { PubMailMerge, PubMailMergeChange, PubMergeColumn, PubMergeComparison, PubMergeFilter, PubMergeKind, PubMergeSort } from './pub/merge-source.js';
export type { PubMergeOptions, PubMergeRecord } from './pub/merge.js';
export type { PubMergeColumnType, PubMergeSelectOptions } from './pub/merge-select.js';
export { readMergeList, type PubMergeList, type PubMergeListOptions } from './pub/merge-list.js';
export type { PubPageKind } from './pub/session.js';
export type {
	PubAlignment, PubCharacterChange, PubCharacterFormat, PubColor, PubLineSpacing, PubList, PubListSeparator, PubListStyle,
	PubParagraphChange, PubParagraphFormat, PubScript, PubTab, PubTabAlignment, PubTabLeader, PubUnderline,
} from './pub/text-format.js';

const CAPABILITIES: Ole2DocumentCapabilities = Object.freeze({
	read: Object.freeze(['pages', 'master-pages', 'shapes', 'groups', 'text', 'character-formatting', 'paragraph-formatting', 'links', 'tables', 'pictures', 'fill', 'line', 'page-setup', 'fields', 'linked-text', 'styles', 'color-scheme', 'word-art', 'embedded-objects', 'form-controls', 'html-fragments', 'mail-merge', 'shape-effects', 'border-art', 'freeforms', 'document-properties']),
	write: Object.freeze(['text', 'character-formatting', 'paragraph-formatting', 'links', 'shape-position', 'shape-rotation', 'fill', 'line', 'pictures', 'tables', 'shapes', 'groups', 'pages', 'master-pages', 'page-setup', 'fields', 'linked-text', 'styles', 'color-scheme', 'word-art', 'embedded-objects', 'form-controls', 'html-fragments', 'mail-merge', 'shape-effects', 'border-art', 'freeforms', 'document-properties']),
	limitations: Object.freeze([
		'Shapes of type other are kept but not interpreted',
		'Design Gallery objects with pictures or drawings of the gallery, advertisements, mastheads, tables of contents and calendars are not drawn again in other designs',
		'Border art that comes with Publisher can be used only when the publication already stores it',
		'Merging takes records or a text file from the caller; the data source is not opened',
	]),
});
/** Object kinds that are listed because this model does not interpret them. */
export interface PubUnsupportedObject {
	readonly id: number;
	/** Number that Publisher files the object under. */
	readonly type: number;
}

export class PubDocument extends Ole2DocumentBase {
	#session: PubSession;
	readonly #host: PubHost;
	get kind(): 'pub' {
		return 'pub';
	}
	get capabilities(): Ole2DocumentCapabilities {
		return CAPABILITIES;
	}
	constructor(input: Uint8Array) {
		super(input);
		this.#session = checked(new PubSession(this.getBytes()));
		this.#host = { view: () => this.#session, edit: (change) => this.#edit(change) };
	}
	/** Change a copy, read it back, and only then replace the document. */
	#edit<T>(change: (session: PubSession) => T): T {
		try {
			const session = new PubSession(this.getBytes());
			const result = change(session);
			tidyInlineShapes(session);
			const bytes = session.encode();
			const next = checked(new PubSession(bytes));
			this.commitBytes(bytes);
			this.#session = next;
			return result;
		} catch (error) {
			if (error instanceof PptEditRefusal || error instanceof PubFormatError) throw new UnsupportedOle2EditError(error.message);
			throw error;
		}
	}
	/**
	 * Rewrite the file with only what it still uses. Every edit already writes the
	 * streams again; this also drops what the program that saved the file left behind.
	 */
	compact(): void {
		this.#edit(dropUnusedPictures);
	}
	/** Size of every page, in points. */
	get pageSize(): { readonly width: number; readonly height: number } {
		const { width, height } = this.#session.pageSize;
		return Object.freeze({ width: width / 12700, height: height / 12700 });
	}
	/**
	 * Change the size of every page. Shapes keep their distance from the centre
	 * of the page, as they do in Publisher.
	 */
	setPageSize(change: { readonly width?: number; readonly height?: number }): void {
		const { width, height } = { ...this.pageSize, ...change };
		if (!Number.isFinite(width) || !Number.isFinite(height)) refusePub('Width and height must be finite numbers');
		this.#edit((session) => setPageSize(session, Math.round(width * 12700), Math.round(height * 12700)));
	}
	/** `landscape` when the pages are wider than high. Setting it exchanges width and height. */
	get orientation(): 'portrait' | 'landscape' {
		return this.pageSize.width > this.pageSize.height ? 'landscape' : 'portrait';
	}
	set orientation(value: 'portrait' | 'landscape') {
		if (value !== 'portrait' && value !== 'landscape') refusePub('Orientation must be portrait or landscape');
		const { width, height } = this.pageSize;
		if (value !== this.orientation) this.setPageSize({ width: height, height: width });
	}
	/** Whether the pages are meant for paper or for the web. Only a web publication has navigation bars. */
	get publicationType(): 'print' | 'web' {
		return isWeb(this.#session) ? 'web' : 'print';
	}
	set publicationType(value: 'print' | 'web') {
		if (value !== 'print' && value !== 'web') refusePub('A publication is for print or web');
		if (value !== this.publicationType) this.#edit((session) => setWeb(session, value === 'web'));
	}
	/** Bars for web navigation by name; `page.addNavigationBar` makes them and shows them on a page. */
	get navigationSets(): readonly PubNavigationSet[] {
		return readNavigationSets(this.#session);
	}
	#pages(kind: 'page' | 'master'): readonly PubPage[] {
		return Object.freeze(this.#session.pages.filter((page) => page.kind === kind).map((page) => new PubPage(this.#host, page.handle)));
	}
	get pages(): readonly PubPage[] {
		return this.#pages('page');
	}
	get masterPages(): readonly PubPage[] {
		return this.#pages('master');
	}
	/** Shapes that lie beside the pages. */
	get scratchArea(): readonly PubShape[] {
		return Object.freeze(
			this.#session.pages
				.filter((page) => page.kind === 'other')
				.flatMap((page) => this.#session.shapesOf(page.handle).map((shape) => new PubShape(this.#host, shape.handle))),
		);
	}
	/** Takes shapes that lie beside the pages, placed from the corner of a page. */
	get scratchPage(): PubPage | undefined {
		const page = this.#session.scratchPage;
		return page && new PubPage(this.#host, page.handle);
	}
	/** Find a page, master page or scratch page by its id. */
	page(id: number): PubPage | undefined {
		return this.#session.pages.some((page) => page.handle === id) ? new PubPage(this.#host, id) : undefined;
	}
	shape(id: number): PubShape | undefined {
		return this.#session.shapes.has(id) ? new PubShape(this.#host, id) : undefined;
	}
	/** Every text of the publication; the text of a table is one story. */
	get stories(): readonly PubText[] {
		return Object.freeze(this.#session.quill.stories.map((story) => new PubText(this.#host, story.id)));
	}
	/** Names that `fontName` was read from; more are added when a format uses them. */
	get fonts(): readonly string[] {
		return Object.freeze([...this.#session.tables.fonts]);
	}
	/** Names of the text styles. */
	get textStyles(): readonly string[] {
		return Object.freeze(this.#session.tables.styles.map((style) => style.name));
	}
	textStyle(name: string): PubTextStyle | undefined {
		return this.textStyles.includes(name) ? new PubTextStyle(this.#host, name) : undefined;
	}
	/**
	 * Add a text style. It starts out like the style it is based on, or like the
	 * first style, `Normal`; apply it with `formatParagraphs({ styleName })`.
	 */
	addTextStyle(name: string, options: PubStyleChange = {}): PubTextStyle {
		this.#edit((session) => {
			session.quill = addStyle(session.quill, name, options, session.scheme);
		});
		return new PubTextStyle(this.#host, name);
	}
	/** RRGGBB colours that `scheme` numbers refer to. */
	get colorScheme(): readonly string[] {
		return Object.freeze(this.#session.scheme.slice(0, 8).map((color) => color ?? '000000'));
	}
	/** Name of the colour scheme. */
	get colorSchemeName(): string | undefined {
		return colorSchemeName(this.#session);
	}
	/**
	 * Change colours of the scheme by their position; everything that uses a
	 * scheme colour follows. Leave out or pass undefined for colours that stay.
	 */
	setColorScheme(colors: readonly (string | undefined)[], name = 'Custom'): void {
		this.#edit((session) => setColorScheme(session, colors, name));
	}
	/** The list that the publication is merged with. It is described here, never opened. */
	get mailMerge(): PubMailMerge | undefined {
		return readMailMerge(this.#session);
	}
	/** Describe a merge list or change its description; `null` takes it away. Fields and pictures follow columns that move. */
	setMailMerge(change: PubMailMergeChange | null): void {
		this.#edit((session) => setMailMerge(session, change));
	}
	/**
	 * A new publication with the records filled in: all pages for each record, or
	 * the merge area of a catalogue as often as there are records. The records
	 * come from the caller, for example from `readMergeList()`. With `applyFilters`
	 * the filters and the sort order of the publication choose and order them.
	 */
	merge(records: readonly PubMergeRecord[], options: PubMergeOptions = {}): PubDocument {
		const merged = new PubDocument(this.getBytes());
		merged.#edit((session) => mergeRecords(session, records, options));
		return merged;
	}
	/** Records that the filters of the publication let through, in its sort order. */
	selectMergeRecords<T extends PubMergeRecord>(records: readonly T[], options: PubMergeSelectOptions = {}): T[] {
		const source = readMailMerge(this.#session);
		return source ? selectRecords(source, records, options) : refusePub('The publication has no merge list');
	}
	/** Names of the border art stored in the publication, for `shape.setBorderArt()`. */
	get borderArts(): readonly string[] {
		return Object.freeze(borderArtNames(this.#session));
	}
	/**
	 * Store border art that repeats a picture along the sides of a shape, or has one for each
	 * corner and side: a WMF, EMF, PNG, JPEG, GIF, TIFF or BMP file. Publisher draws on white.
	 */
	addBorderArt(name: string, picture: Uint8Array | PubBorderArtPictures): void {
		this.#edit((session) => addBorderArt(session, name, picture));
	}
	/** Pictures of stored border art, for example to add it to another publication. */
	borderArtPictures(name: string): PubBorderArtPictures {
		return readBorderArtPictures(this.#session, name);
	}
	/**
	 * Pictures of the Design Gallery that the shapes of the publication show, by the names of their
	 * files: what `shape.setDesign()` and `page.addDesignObject()` need for designs with such pictures.
	 */
	designPictures(): PubDesignPictures {
		return Object.freeze(collectPictures(this.#session, [...this.masterPages, ...this.pages].flatMap((page) => page.shapes)));
	}
	/**
	 * Records that are kept as they are because their fields cannot be read.
	 * They are internal to Publisher, such as notes of its wizards; shapes and
	 * texts are never among them.
	 */
	get unsupportedObjects(): readonly PubUnsupportedObject[] {
		return Object.freeze(
			[...this.#session.contents.objects.values()]
				.filter((object) => !object.fields)
				.map((object) => Object.freeze({ id: object.handle, type: numberOf(object.entry, 2) ?? 0 })),
		);
	}
	/**
	 * Add an empty page behind `after`, or at the end. It gets the master page
	 * and layout settings of that page.
	 */
	addPage(options: { readonly after?: PubPage; readonly master?: PubPage } = {}): PubPage {
		const after = options.after ?? this.pages.at(-1);
		if (!after) refusePub('The publication has no pages');
		const master = options.master;
		if (master && !this.masterPages.some((page) => page.id === master.id)) refusePub('The master page does not belong to this publication');
		return new PubPage(this.#host, this.#edit((session) => addPage(session, after.id, master?.id)));
	}
	/**
	 * Add an empty master page. It gets the layout guides of the first one; put
	 * shapes on it and show it with `page.setMaster()`.
	 */
	addMasterPage(options: PubMasterOptions = {}): PubPage {
		return new PubPage(this.#host, this.#edit((session) => addMaster(session, options)));
	}
}

/** Cross-checks between the streams that the parts cannot make alone. */
function checked(session: PubSession): PubSession {
	void session.pageSize;
	void session.tables;
	const { stories, text, characters, paragraphs } = session.quill;
	const ids = new Set(stories.map((story) => story.id));
	for (const story of stories) if (text[story.end - 1] !== '\r') throw new PubFormatError('A Publisher story has no final paragraph mark');
	for (const runs of [characters, paragraphs]) if ((runs.at(-1)?.end ?? 0) < text.length) throw new PubFormatError('Publisher text formatting ends before the text');
	for (const page of session.pages)
		for (const shape of session.shapesOf(page.handle)) {
			const story = numberOf(session.fields(shape.handle), SHAPE.story);
			if (story !== undefined && !ids.has(story)) throw new PubFormatError('A Publisher shape refers to a missing story');
			frameOf(session, shape);
		}
	return session;
}
