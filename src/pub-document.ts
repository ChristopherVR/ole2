/** Editable model of Publisher 2002 and later publications (.pub). */

import { PptEditRefusal } from './ppt/edit/text-body.js';
import { addPage } from './pub/edit-shapes.js';
import { frameOf } from './pub/geometry.js';
import { numberOf, PubFormatError } from './pub/fields.js';
import { PubPage, PubShape } from './pub/model.js';
import { refusePub } from './pub/refusal.js';
import { PubSession } from './pub/session.js';
import { SHAPE } from './pub/shape-fields.js';
import { PubText, type PubHost } from './pub/text-model.js';
import { Ole2DocumentBase, UnsupportedOle2EditError, type Ole2DocumentCapabilities } from './ole2-document-base.js';

export { PubPage, PubShape } from './pub/model.js';
export type * from './pub/model.js';
export { PubTable, PubTableCell, type PubBorder, type PubCellSide } from './pub/table-model.js';
export { PubText, type PubLink, type PubParagraph, type PubTextField, type PubTextRun } from './pub/text-model.js';
export type { PubLinkTarget } from './pub/edit-text.js';
export type { PubPageKind } from './pub/session.js';
export type {
	PubAlignment, PubCharacterChange, PubCharacterFormat, PubColor, PubLineSpacing, PubList, PubListSeparator, PubListStyle,
	PubParagraphChange, PubParagraphFormat, PubScript, PubTab, PubTabAlignment, PubTabLeader, PubUnderline,
} from './pub/text-format.js';

const CAPABILITIES: Ole2DocumentCapabilities = Object.freeze({
	read: Object.freeze(['pages', 'master-pages', 'shapes', 'groups', 'text', 'character-formatting', 'paragraph-formatting', 'links', 'tables', 'pictures', 'fill', 'line', 'document-properties']),
	write: Object.freeze(['text', 'character-formatting', 'paragraph-formatting', 'links', 'shape-position', 'shape-rotation', 'fill', 'line', 'pictures', 'tables', 'shapes', 'groups', 'pages', 'document-properties']),
	limitations: Object.freeze([]),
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
	/** Size of every page, in points. */
	get pageSize(): { readonly width: number; readonly height: number } {
		const { width, height } = this.#session.pageSize;
		return Object.freeze({ width: width / 12700, height: height / 12700 });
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
	/** RRGGBB colours that `scheme` numbers refer to. */
	get colorScheme(): readonly string[] {
		return Object.freeze(this.#session.scheme.slice(0, 8).map((color) => color ?? '000000'));
	}
	/** Objects that are kept as they are and cannot be read. */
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
