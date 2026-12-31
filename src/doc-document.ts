import type { VbaDocument } from './vba-document.js';
import { docVba } from './vba-store-doc.js';
import type { OleDocumentPropertyEdit } from './ole-document-properties.js';
import type { OlePropertyEditOptions } from './ole-property-types.js';
import { Ole2DocumentBase, Ole2DocumentError, UnsupportedOle2EditError } from './ole2-document-base.js';
import type { Ole2SerializeOptions } from './ole2-document-base.js';
import { readOleDocParagraphs, tryWriteOleDocParagraphEdit } from './ole-document-doc-editor.js';
import { readDocCharacterRuns, readDocParagraphStyleIndices, writeDocCharacterRunFlag, writeDocCharacterRunFontSize, writeDocCharacterRunUnderline } from './ole-document-doc-runs.js';
import type { DocSprm } from './ole-document-doc-runs.js';
import type { ParsedDocCharacterRun } from './ole-document-doc-runs.js';
import type { DocNewFormFieldOptions } from './doc-edit-forms.js';
import type { DocNewGraphOptions, DocNewObjectOptions } from './doc-edit-objects.js';
import type { DocNewControlOptions } from './doc-edit-controls.js';
import type { DocCompactOptions } from './doc-compact.js';
import type { DocCompactLoss } from './doc-compact-damage.js';
import type { DocNewListOptions } from './doc-edit-lists.js';
import type { DocNewStyleOptions } from './doc-edit-styles.js';
import { withRootName } from './doc-root-name.js';
import { DocEditor, docHandles } from './doc-edit-handles.js';
import { listNumber, listPlaces } from './doc-list-numbers.js';
import type { DocListNumber } from './doc-list-numbers.js';
import type { DocFieldUpdate, DocUpdateFieldOptions } from './doc-edit-field-results.js';
import type { DocVariable } from './doc-variables.js';
import type { DocNewAutoTextOptions } from './doc-autotext.js';
import type {
	DocEditableAutoText, DocEditableBookmark, DocEditableComment, DocEditableContainer, DocEditableField, DocEditableFormField, DocEditableTag, DocEditableList, DocEditableListInstance, DocEditableHeaderFooter, DocEditableNote, DocEditableObject, DocEditablePicture, DocEditableRevision, DocEditableShape,
	DocEditableSection, DocEditableStyle, DocEditableTable, DocEditableTextBox, DocNewParagraphOptions,
} from './doc-edit-handles.js';
import { insertEntryField, insertField, insertHyperlink, linkFormat } from './doc-edit-fields.js';
import type { DocNewFieldOptions, DocNewHyperlinkOptions } from './doc-edit-fields.js';
import { unlistedFields } from './doc-unlisted-fields.js';
import type { DocEntryField } from './doc-unlisted-fields.js';
import type { DocOtherControlOptions } from './doc-edit-other-controls.js';
import { keepsAnchors, replaceWithAnchors } from './doc-edit-anchors.js';
import { refuse } from './doc-edit-error.js';
import type { DocNewTag, DocNewXmlTag } from './doc-edit-tags.js';
import { changeAuthor } from './doc-edit-record.js';
import type { DocChangeAuthor } from './doc-edit-record.js';
import { chain, removeParagraph } from './doc-edit-text.js';
import { withoutTables } from './doc-edit-table-removal.js';
import { tidily } from './doc-edit-tidy.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import { addFloatingPicture, addShape } from './doc-edit-shapes.js';
import type { DocNewFloatingPictureOptions, DocNewShapeOptions, DocShapeFormatChange } from './doc-edit-shapes.js';
import type { DocNewTableOptions } from './doc-edit-tables.js';
import type { DocSectionFormatChange } from './doc-edit-layout.js';
import type { NewCommentOptions as DocNewCommentOptions } from './doc-edit-notes.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { directParagraphProps, formatCharacters, formatParagraphs, insertParagraphAfter, insertParagraphBefore, replaceText } from './doc-edit-ops.js';
import { paragraphAt } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { setText } from './doc-edit-text.js';
import type { DocCharProps } from './doc-char-props.js';
import type { DocFormatParagraph } from './doc-formatting.js';
import type { DocParaProps } from './doc-para-props.js';
import { readDocParagraphAlignments, writeDocParagraphAlignment } from './ole-document-doc-paragraph-format.js';

/** Supported direct stored underline exceptions; styles remain unresolved. */
export type DocUnderline = 'none' | 'single' | 'double';

/** Logical alignment relative to paragraph direction; not resolved physical layout. */
export type DocParagraphAlignment = 'start' | 'center' | 'end' | 'justify';

/** Direct CHPX exceptions. Undefined flags are inherited or undecoded, rather
 * than false. Handles are snapshots and refuse mutation after any other edit. */
export interface DocCharacterRun {
	readonly cpStart: number;
	readonly cpEnd: number;
	readonly text: string;
	directBold: boolean | undefined;
	directItalic: boolean | undefined;
	directFontSizePoints: number | undefined;
	directUnderline?: DocUnderline | undefined;
	readonly sprms: readonly DocSprm[];
	/** Formatting after defaults, styles and direct exceptions. */
	readonly format?: Readonly<DocCharProps> | undefined;
	/** Set or remove (`null`) any direct character formatting. Expires the handle. */
	setFormat?(change: DocCharacterFormatChange): void;
}

/** Main-story text up to a paragraph mark (CR). Table cell marks and section
 * breaks stay inside the text; use `tables` to edit single cells. */
export interface DocParagraph {
	readonly index: number;
	text: string;
	readonly runs?: readonly DocCharacterRun[];
	readonly styleIndex?: number | undefined;
	directAlignment?: DocParagraphAlignment | undefined;
}

/** Rich getters are present on paragraphs returned by DocDocument. Optional
 * additions on DocParagraph retain compatibility with caller-created values. */
export interface ParsedDocParagraph extends DocParagraph {
	readonly runs: readonly DocCharacterRun[];
	readonly styleIndex: number | undefined;
	directAlignment: DocParagraphAlignment | undefined;
	/** Formatting after defaults, style and direct exceptions. */
	readonly format: Readonly<DocParaProps>;
	readonly directFormat: Readonly<DocParaProps>;
	/** The number or bullet a list paragraph shows; undefined outside lists. */
	readonly listNumber: DocListNumber | undefined;
	/** Absolute CP of the first character. */
	readonly cpStart: number;
	/** Absolute CP just past the paragraph mark. */
	readonly cpEnd: number;
	setFormat(change: DocParagraphFormatChange): void;
	/** Format all characters of the paragraph, its mark included. */
	setCharacterFormat(change: DocCharacterFormatChange): void;
	/** Insert a paragraph with this paragraph's formatting; line breaks in `text` add more. */
	insertBefore(text: string, options?: DocNewParagraphOptions): void;
	insertAfter(text: string, options?: DocNewParagraphOptions): void;
	/** Insert a table before or after this paragraph. */
	insertTableBefore(options: DocNewTableOptions): DocEditableTable;
	insertTableAfter(options: DocNewTableOptions): DocEditableTable;
	remove(): void;
}

const DOC_CAPABILITIES = Object.freeze({
	read: Object.freeze([
		'paragraph-text', 'character-runs', 'direct-character-formatting', 'paragraph-style-index', 'direct-paragraph-alignment', 'compound-streams',
		'resolved-formatting', 'stories', 'tables', 'headers-footers', 'notes', 'comments', 'text-boxes', 'fields', 'bookmarks', 'styles',
		'form-fields', 'embedded-objects', 'activex-controls', 'charts', 'shape-groups', 'table-styles', 'tracked-changes', 'autotext', 'document-variables', 'list-numbers', 'smart-tags', 'xml-tags', 'entry-fields',
	]),
	write: Object.freeze([
		'paragraph-text', 'existing-direct-bold-italic', 'existing-direct-font-size', 'existing-direct-underline', 'existing-direct-paragraph-alignment',
		'text-ranges', 'paragraph-insert-delete', 'character-formatting', 'paragraph-formatting', 'table-cell-text', 'table-rows',
		'headers-footers', 'notes', 'comments', 'text-boxes', 'field-results', 'field-instructions', 'bookmarks', 'style-formatting',
		'notes-insert-delete', 'comments-insert-delete', 'section-page-setup', 'list-levels', 'row-cell-formatting', 'tables-insert-delete', 'table-columns', 'fields-insert-delete', 'hyperlinks', 'sections-insert-delete', 'inline-pictures', 'floating-shapes', 'text-boxes-insert-delete', 'cell-merge-split', 'comment-replies', 'note-marks', 'lists', 'styles-insert', 'fresh-document',
		'form-fields', 'embedded-objects', 'activex-controls', 'charts', 'shape-groups', 'word-art', 'linked-text-boxes', 'table-styles', 'tracked-changes', 'record-changes', 'autotext',
		'field-calculation', 'document-variables', 'built-in-styles', 'compaction', 'smart-tags', 'xml-tags', 'entry-fields', 'tables-of-contents',
	]),
	limitations: Object.freeze([
		'Edits that would remove a note or comment reference, a drawing anchor, a custom XML mark or half a field refuse unless removeAnchors is set; those that would remove a cell, row or section mark always do.',
		'Fields are worked out only by updateFields. Page numbers, answers and other files come from its options; without them such fields keep their stored result.',
		'Text changes discard deprecated layout and undo caches and tables that MS-DOC reserves, and mark the edited paragraphs for a new spelling check.',
		'Drawing objects can stand in the main text, headers and footers only.',
		'Edits are recorded as tracked changes only while recordChanges is set, and only those Word tracks: text, formatting of characters, paragraphs, rows, cells and pages, whole rows, new and removed drawings, and the width of tables whose columns change.',
		'Content controls are plain text in this format. Current versions of Word remove the custom XML tags of Word 2003.',
		'Run handles expire after every edit. Other handles follow their item until it is deleted.',
		'Unsupported edits and processing limits throw without changing the document.',
		'Text uses the bounded DOC codec defaults: 16,777,216 characters and 65,536 pieces or field records.',
		'Character run inspection is bounded to 262,144 SPRM records before allocation, including shared or stale formatting runs.',
		'Rich formatting is bounded to 65,536 physical/mapped runs and paragraph style records.',
		'Paragraph alignment inspection is bounded to 262,144 SPRM records before allocation, including shared or stale formatting runs.',
	]),
});

/** Options of `replaceRange`. */
export interface DocReplaceOptions {
	/**
	 * Delete what the range anchors, as Word does with a selection: notes, drawings, comments whose whole text is
	 * in the range, XML tags, and fields as a whole, also those the range cuts. Other comments and XML tags stay
	 * and only the text around their marks goes; so does a drawing anchored at the very start, within a paragraph.
	 */
	readonly removeAnchors?: boolean;
	/** Delete the tables that lie wholly in the range; without it they refuse the edit. */
	readonly removeTables?: boolean;
	/**
	 * Tidy up as Word does when its user deletes or types over a selection. A space is added between words that
	 * would run together, or a superfluous one goes. When text goes from within a paragraph, a paragraph mark
	 * stays if the range held one after its first character; when new text takes its place, one stays if the
	 * range ends with one. Without this exactly the range is replaced.
	 */
	readonly tidy?: boolean;
}

const ALIGNMENTS = { start: 'left', center: 'center', end: 'right', justify: 'justify' } as const;

/** One entry of `paragraphs`: a stable handle and where it is now (-1 once deleted). */
interface Item {
	index: number;
	start: number;
	handle: ParsedDocParagraph;
}

/** Tracked changes need the general writer. */
const unfit = (): never => { throw new Error('tracked'); };

/** Processing limits must stop an edit, not send it to another writer. */
const isLimit = (error: unknown) => error instanceof Error && /limit/iu.test(error.message);

export interface DocSerializeOptions extends Ole2SerializeOptions {
	/** Compact the document before it is saved: `true`, or the options of `compact()`. Default false. */
	readonly compact?: boolean | DocCompactOptions;
}

/** Editable legacy Word document. Collections return live
 * handles; every edit is built on a copy, re-read, checked and then committed. */
export class DocDocument extends Ole2DocumentBase {
	get kind(): 'doc' { return 'doc'; }
	get capabilities() { return DOC_CAPABILITIES; }
	#paragraphs: readonly ParsedDocParagraph[] = [];
	#items: readonly Item[] = [];
	readonly #editor: DocEditor;
	#text: readonly string[];
	#runsCache: { revision: number; runs: readonly ParsedDocCharacterRun[] } | undefined;
	#stylesCache: { revision: number; styles: readonly (number | undefined)[] } | undefined;
	#alignmentsCache: { revision: number; alignments: readonly (DocParagraphAlignment | undefined)[] } | undefined;

	constructor(input: Uint8Array) {
		const named = withRootName(input);
		super(named);
		if (named !== input) this.keepUntouched(new Uint8Array(input));
		const text = readOleDocParagraphs(this.getBytes());
		if (!text) throw new Ole2DocumentError('invalid-format', 'Not a supported unencrypted DOC document');
		this.#text = Object.freeze(text);
		const owner = this;
		this.#editor = new DocEditor({
			get revision() { return owner.revision; },
			getBytes: () => owner.getBytes(),
			commit: (bytes) => owner.#commit(bytes),
		});
		this.#index(text, () => undefined);
	}

	protected override propertiesCommitted(edits: readonly OleDocumentPropertyEdit[], options?: OlePropertyEditOptions): void {
		this.#editor.propertiesCommitted(edits, options);
	}

	#vba: VbaDocument | undefined;
	/** The macro project of the document. Its macros are text here and never run. */
	get vba(): VbaDocument {
		return (this.#vba ??= docVba({ bytes: () => this.getBytes(), edit: (change) => this.#editor.changeStorages(change), document: this }));
	}

	/** Commit engine output. The handles are matched afterwards, once the editor knows how text moved. */
	#commit(bytes: Uint8Array): void {
		const text = readOleDocParagraphs(bytes);
		if (!text) throw new UnsupportedOle2EditError('invalid-document');
		this.commitBytes(bytes);
		this.#text = Object.freeze(text);
	}

	/** Lay out `paragraphs` for the current text, reusing the handles of paragraphs that still exist. */
	#index(text: readonly string[], follow: (item: Item) => number | undefined): void {
		const known = new Map<number, Item>();
		for (const item of this.#items) {
			const start = follow(item);
			if (start === undefined || known.has(start)) item.start = -1;
			else known.set(start, item);
		}
		let start = 0;
		const items = text.map((t, index) => {
			const item = known.get(start) ?? this.#item();
			known.delete(start);
			item.index = index;
			item.start = start;
			start += t.length + 1;
			return item;
		});
		for (const item of known.values()) item.start = -1;
		const same = items.length === this.#items.length && items.every((item, i) => item === this.#items[i]);
		this.#items = items;
		if (!same) this.#paragraphs = Object.freeze(items.map((item) => item.handle));
	}

	/** Run an edit and match the handles to the new text. */
	#edit(operation: (src: EditSource) => ReturnType<typeof replaceText>): void {
		this.#sync();
		this.#editor.apply(operation);
		this.#sync();
	}

	#follow(revision: number): void {
		this.#index(this.#text, (item) => (item.start < 0 ? undefined : this.#editor.followStart(item.start, revision)));
	}

	#item(): Item {
		const owner = this;
		const live = () => {
			owner.#sync();
			if (item.start < 0) throw new UnsupportedOle2EditError('stale-paragraph');
			return item.index;
		};
		/** First and last paragraph of the text: more than one when it holds table cells or a section break. */
		const range = (src: EditSource): readonly [DocFormatParagraph, DocFormatParagraph] => {
			const index = live();
			return [paragraphAt(src, item.start), paragraphAt(src, item.start + owner.#text[index]!.length)];
		};
		const handle: ParsedDocParagraph = Object.freeze({
			get index() { return live(); },
			get text() { return owner.#text[live()]!; },
			set text(value: string) { owner.#setParagraphText(live(), value); },
			get directAlignment() {
				const index = live();
				try { return owner.#paragraphAlignments()[index]; }
				catch { throw new UnsupportedOle2EditError('unsupported-formatting'); }
			},
			set directAlignment(value: DocParagraphAlignment | undefined) { owner.#setParagraphAlignment(live(), value); },
			get runs() { return owner.#paragraphRuns(live()); },
			get styleIndex() {
				const index = live();
				try { return owner.#paragraphStyles()[index]; }
				catch { throw new UnsupportedOle2EditError('unsupported-formatting'); }
			},
			get format() { return owner.#editor.read((src) => Object.freeze({ ...range(src)[0].props })); },
			get directFormat() { return owner.#editor.read((src) => Object.freeze(directParagraphProps(src, range(src)[0]))); },
			get listNumber() { return owner.#editor.read((src) => listNumber(listPlaces(src.formatting).get(range(src)[0].cpStart))); },
			get cpStart() { return owner.#editor.read((src) => range(src)[0].cpStart); },
			get cpEnd() { return owner.#editor.read((src) => range(src)[1].cpEnd); },
			setFormat(change: DocParagraphFormatChange) {
				owner.#edit((src) => formatParagraphs(src, range(src)[0].cpStart, range(src)[1].cpEnd, change));
			},
			setCharacterFormat(change: DocCharacterFormatChange) {
				owner.#edit((src) => formatCharacters(src, range(src)[0].cpStart, range(src)[1].cpEnd, change));
			},
			insertBefore(text: string, options: DocNewParagraphOptions = {}) { owner.#edit((src) => insertParagraphBefore(src, range(src)[0], text, options)); },
			insertAfter(text: string, options: DocNewParagraphOptions = {}) { owner.#edit((src) => insertParagraphAfter(src, range(src)[1], text, options)); },
			insertTableBefore(options: DocNewTableOptions) { owner.#sync(); return docHandles.insertTable(owner.#editor, (src) => range(src)[0], options, false); },
			insertTableAfter(options: DocNewTableOptions) { owner.#sync(); return docHandles.insertTable(owner.#editor, (src) => range(src)[1], options, true); },
			remove() {
				owner.#edit((src) => {
					const [first, last] = range(src);
					if (first !== last) throw new UnsupportedOle2EditError('table-mark');
					return removeParagraph(src, first, owner.recordChanges !== undefined);
				});
			},
		});
		const item: Item = { index: 0, start: 0, handle };
		return item;
	}

	/** Main-story paragraphs in order. Handles of paragraphs that still exist are the same objects after an edit. */
	get paragraphs(): readonly ParsedDocParagraph[] { this.#sync(); return this.#paragraphs; }

	/** Revision {@link paragraphs} was last matched to; handles from other collections can edit in between. */
	#synced = 0;
	#sync(): void {
		if (this.#synced === this.revision) return;
		const from = this.#synced;
		this.#synced = this.revision;
		this.#follow(from);
	}

	/** Every non-empty story: main text, footnotes, headers, comments, endnotes and text boxes. */
	get stories(): readonly DocEditableContainer[] { return docHandles.stories(this.#editor); }
	/** Outermost tables of all stories; nested tables hang off their cells. */
	get tables(): readonly DocEditableTable[] { return docHandles.tables(this.#editor); }
	/** Six slots per section, also when the section has no header or footer of its own. */
	get headersFooters(): readonly DocEditableHeaderFooter[] { return docHandles.headersFooters(this.#editor); }
	get footnotes(): readonly DocEditableNote[] { return docHandles.notes(this.#editor, 'footnotes'); }
	get endnotes(): readonly DocEditableNote[] { return docHandles.notes(this.#editor, 'endnotes'); }
	get comments(): readonly DocEditableComment[] { return docHandles.comments(this.#editor); }
	get textBoxes(): readonly DocEditableTextBox[] { return docHandles.textBoxes(this.#editor); }
	get fields(): readonly DocEditableField[] { return docHandles.fields(this.#editor); }
	/** Text, check box and drop-down form fields of all stories. */
	get formFields(): readonly DocEditableFormField[] { return docHandles.formFields(this.#editor); }
	/** Add a form field, and the bookmark that carries its name, at an absolute CP of any story. */
	addFormField(cp: number, options: DocNewFormFieldOptions): DocEditableFormField { return docHandles.addFormField(this.#editor, cp, options); }
	/** Embedded and linked OLE objects of every story, in text order. */
	get objects(): readonly DocEditableObject[] { return docHandles.objects(this.#editor); }
	/** Embed a file at a position, shown by a preview picture. Office files keep their application; other files need `fileName`. */
	addObject(cp: number, options: DocNewObjectOptions): DocEditableObject { return docHandles.addObject(this.#editor, cp, options); }
	/**
	 * Add an ActiveX control of Microsoft Forms, such as a `checkBox` or `textBox`, at a position. A control of
	 * another library needs its `classId`, `progId`, a `preview` and the `state` that such a control wrote.
	 */
	addControl(cp: number, options: DocNewControlOptions | DocOtherControlOptions): DocEditableObject { return docHandles.addControl(this.#editor, cp, options); }
	/** Embed a Microsoft Graph chart with its data. Its picture is drawn from the data unless `preview` gives one. */
	addChart(cp: number, options: DocNewGraphOptions): DocEditableObject { return docHandles.addGraph(this.#editor, cp, options); }
	/** Only form fields can be filled in. Setting it uses no password; clearing it drops one. */
	get formsOnly(): boolean { return docHandles.formsOnly(this.#editor); }
	set formsOnly(value: boolean) { docHandles.setFormsOnly(this.#editor, value); }
	/** Inline pictures of all stories; previews of embedded objects are not included. */
	get pictures(): readonly DocEditablePicture[] { return docHandles.pictures(this.#editor); }
	/** Floating shapes, pictures and text boxes of the main text and the headers. */
	get shapes(): readonly DocEditableShape[] { return docHandles.shapes(this.#editor); }
	/** Tracked changes of all stories, in text order. */
	get revisions(): readonly DocEditableRevision[] { return docHandles.revisions(this.#editor); }
	acceptAllRevisions(): void { docHandles.settleRevisions(this.#editor, true); }
	rejectAllRevisions(): void { docHandles.settleRevisions(this.#editor, false); }
	/** Whether Word tracks what its user changes from now on. It does not affect edits made here; see {@link recordChanges}. */
	get trackChanges(): boolean { return docHandles.tracksChanges(this.#editor); }
	set trackChanges(value: boolean) { docHandles.setTracksChanges(this.#editor, value); }
	/**
	 * Write edits made here as tracked changes of this author; `undefined` stops it. Removed text stays in
	 * the document until its deletion is accepted. As in Word, changes to merged cells, comments, bookmarks
	 * and styles, and moved shapes, are made without a track; so are changes to columns here.
	 */
	get recordChanges(): DocChangeAuthor | undefined { return this.#editor.recording; }
	set recordChanges(value: DocChangeAuthor | undefined) { this.#editor.recording = value === undefined ? undefined : changeAuthor(value); }
	/** Whether the file is a template (.dot). Only a template holds AutoText entries. */
	get isTemplate(): boolean { return docHandles.isTemplate(this.#editor); }
	set isTemplate(value: boolean) { docHandles.setTemplate(this.#editor, value); }
	/** AutoText entries of a template, and the formatted AutoCorrect entries stored with them. */
	get autoText(): readonly DocEditableAutoText[] { return docHandles.autoText(this.#editor); }
	/** Add an entry; a line break in the text starts a paragraph, one at its end takes the paragraph mark in. */
	addAutoText(name: string, options: DocNewAutoTextOptions): DocEditableAutoText { return docHandles.addAutoText(this.#editor, name, options); }
	/**
	 * Edit formatting, tables, pictures and fields of the entries: `edit` gets a document whose main text
	 * is all of them, each closed by a paragraph mark that stays. It is stored when `edit` returns.
	 */
	editAutoText(edit: (content: DocDocument) => void): void {
		docHandles.editAutoText(this.#editor, (bytes) => {
			const content = new DocDocument(bytes);
			edit(content);
			return content.getBytes();
		});
	}
	get bookmarks(): readonly DocEditableBookmark[] { return docHandles.bookmarks(this.#editor); }
	get styles(): readonly DocEditableStyle[] { return docHandles.styles(this.#editor); }

	/**
	 * Replace absolute CPs `[cpStart, cpEnd)`, inside one story, with text of any length. `\r` or `\n` starts a
	 * paragraph. As in Word, drawings at the ends of the range stay, and so does a comment on text before it.
	 * A range with another note, comment or drawing, half a field or an XML tag refuses, unless `removeAnchors`
	 * asks to delete it as Word does.
	 */
	replaceRange(cpStart: number, cpEnd: number, text: string, options: DocReplaceOptions = {}): void {
		const replace = (src: EditSource, from: number, to: number, value: string) => options.removeAnchors ? replaceWithAnchors(src, from, to, value)
			: keepsAnchors(src, from, to) ? replaceWithAnchors(src, from, to, value, true) : replaceText(src, from, to, value);
		this.#edit((src) => {
			// Tables that are gone when the rest is tidied up still decide which paragraph mark stays.
			const tables = (s: EditSource) => (s === src ? undefined : src.ctx.text[cpEnd - 1] === '\u0007' ? 'end' : 'inside');
			const run = (s: EditSource, from: number, to: number) => (options.tidy ? tidily(s, from, to, text, replace, tables(s)) : replace(s, from, to, text));
			if (options.removeTables && this.recordChanges) throw new UnsupportedOle2EditError('table-mark');
			const outcome = options.removeTables ? withoutTables(src, cpStart, cpEnd, options, run) : run(src, cpStart, cpEnd);
			return options.removeAnchors ? { ...outcome, withText: true } : outcome;
		});
	}
	/** Smart tags: names and attributes that Word put on text. Damaged tables throw. */
	get smartTags(): readonly DocEditableTag[] { return docHandles.tags(this.#editor, 'smart'); }
	/** Put absolute CPs `[cpStart, cpEnd)` of one story in a smart tag. */
	addSmartTag(cpStart: number, cpEnd: number, tag: DocNewTag): DocEditableTag { return docHandles.addTag(this.#editor, 'smart', cpStart, cpEnd, tag); }
	/** Custom XML tags of Word 2003. */
	get xmlTags(): readonly DocEditableTag[] { return docHandles.tags(this.#editor, 'xml'); }
	/**
	 * Put text of one paragraph, or whole paragraphs, in a custom XML tag. The tag adds a mark at either end.
	 * Word 2003 shows these tags; later versions remove them when they open the file.
	 */
	addXmlTag(cpStart: number, cpEnd: number, tag: DocNewXmlTag): DocEditableTag { return docHandles.addTag(this.#editor, 'xml', cpStart, cpEnd, tag); }
	/** Set or remove direct character formatting on absolute CPs `[cpStart, cpEnd)` of one story. */
	formatRange(cpStart: number, cpEnd: number, change: DocCharacterFormatChange): void {
		this.#edit((src) => formatCharacters(src, cpStart, cpEnd, change));
	}
	/** Set or remove direct paragraph formatting on every paragraph `[cpStart, cpEnd)` touches. */
	formatParagraphs(cpStart: number, cpEnd: number, change: DocParagraphFormatChange): void {
		this.#edit((src) => formatParagraphs(src, cpStart, cpEnd, change));
	}
	/** List definitions with their nine levels. */
	get lists(): readonly DocEditableList[] { return docHandles.lists(this.#editor); }
	/** The instances of the lists that paragraphs select by `ilfo`. */
	get listInstances(): readonly DocEditableListInstance[] { return docHandles.listInstances(this.#editor); }
	/** Add a numbered or bulleted list. Put paragraphs in it with `setFormat({ ilfo: list.ilfo, ilvl: 0 })`. */
	addList(options?: DocNewListOptions): DocEditableListInstance { return docHandles.addList(this.#editor, options); }
	/** Another instance of a list, to number or format some of its paragraphs differently. */
	addListInstance(list: number): DocEditableListInstance { return docHandles.addListInstance(this.#editor, list); }
	/**
	 * Add a paragraph, character, table or list style; its `istd` is the `styleId` that text uses. With the name of a
	 * built-in style, such as `Title` or `List Bullet`, it is that style and has a look to start from.
	 */
	addStyle(options: DocNewStyleOptions): DocEditableStyle { return docHandles.addStyle(this.#editor, options); }
	/** Add every built-in style the document does not have, such as Title, Caption, TOC 1 to 9 and Table Grid. `all` adds the 245 further table styles and three list styles too. */
	addBuiltInStyles(options: { readonly all?: boolean } = {}): void { docHandles.addBuiltInStyles(this.#editor, options.all === true); }
	get sections(): readonly DocEditableSection[] { return docHandles.sections(this.#editor); }
	/** End a section at a main-story CP and return the section after it, which keeps the page setup unless changed. */
	addSectionBreak(cp: number, change: DocSectionFormatChange = {}): DocEditableSection { return docHandles.addSectionBreak(this.#editor, cp, change); }
	/** Odd and even pages have separate headers and footers. */
	get facingPages(): boolean { return docHandles.facingPages(this.#editor); }
	set facingPages(value: boolean) { docHandles.setFacingPages(this.#editor, value); }

	/** Add a footnote whose mark goes before the main-story character at `cp`: an automatic number, or `mark`. */
	addFootnote(cp: number, text: string, mark?: string): DocEditableNote { return docHandles.addNote(this.#editor, 'footnotes', cp, text, mark); }
	addEndnote(cp: number, text: string, mark?: string): DocEditableNote { return docHandles.addNote(this.#editor, 'endnotes', cp, text, mark); }
	/** Comment on the main-story characters `[cpStart, cpEnd)`; equal positions comment on a point. */
	addComment(cpStart: number, cpEnd: number, text: string, options: DocNewCommentOptions = {}): DocEditableComment {
		return docHandles.addComment(this.#editor, cpStart, cpEnd, text, options);
	}

	/**
	 * Work out the results of REF, DATE, TIME, SEQ, IF, formula, document property and similar fields, in the
	 * order Word does. Page numbers and tables of contents need `layout`, included files `include` and
	 * questions `answer`; without them such fields keep their result.
	 */
	updateFields(options: DocUpdateFieldOptions = {}): readonly DocFieldUpdate[] { return docHandles.updateFields(this.#editor, options); }
	/**
	 * Rewrite the file with only what the document still uses. This drops the text, formatting, pictures and
	 * objects that edits, by this library or by Word's fast saves, replaced or deleted. `dropUnused` also takes
	 * out unused styles, fonts and names of authors, and `dropDamaged` leaves out damaged tables and pictures
	 * the text can do without; they are returned.
	 */
	compact(options?: DocCompactOptions): readonly DocCompactLoss[] { return docHandles.compact(this.#editor, options); }
	/**
	 * The file with all edits. `compact` runs {@link compact} first, so that no text an edit replaced or deleted
	 * is in what you save; when that is not possible it throws and nothing is returned.
	 */
	override serialize(options: DocSerializeOptions = {}): Uint8Array {
		const { compact, ...rest } = options;
		if (compact) this.compact(compact === true ? {} : compact);
		return super.serialize(rest);
	}
	/** Values the document keeps for macros and DOCVARIABLE fields. */
	get variables(): readonly DocVariable[] { return docHandles.variables(this.#editor); }
	/** Add or change a variable; `undefined` deletes it. */
	setVariable(name: string, value: string | undefined): void { docHandles.setVariable(this.#editor, name, value); }

	/** Add a field at an absolute CP of any story. `result` is stored as it is until the field is updated. */
	addField(cp: number, instruction: string, result = '', options: DocNewFieldOptions = {}): DocEditableField {
		return docHandles.addField(this.#editor, cp, (src) => insertField(src, cp, instruction, result, options));
	}
	/** Entries for indexes and tables of contents: XE, TC and RD fields, which Word stores without a result. */
	get entryFields(): readonly DocEntryField[] { return this.#editor.read(unlistedFields); }
	/** Add such an entry, `XE "apple:pie"` for example, at an absolute CP. `replaceRange(cpBegin, cpEnd + 1, '')` removes one. */
	addEntryField(cp: number, instruction: string): void { this.#edit((src) => insertEntryField(src, cp, instruction)); }
	/** Make `[cpStart, cpEnd)` of one paragraph a link; equal positions add a link with `options.text`. */
	addHyperlink(cpStart: number, cpEnd: number, options: DocNewHyperlinkOptions): DocEditableField {
		return docHandles.addField(this.#editor, cpStart, (src) => (cpStart === cpEnd ? insertHyperlink(src, cpStart, cpEnd, options) : chain(src, [
			(s) => formatCharacters(s, cpStart, cpEnd, linkFormat(options)),
			(s) => insertHyperlink(s, cpStart, cpEnd, options),
		])));
	}

	/** Add an inline PNG, JPEG, GIF, TIFF, BMP, EMF or placeable WMF picture at an absolute CP of any story. */
	addPicture(cp: number, bytes: Uint8Array, options: DocNewPictureOptions = {}): DocEditablePicture {
		return docHandles.addPicture(this.#editor, cp, bytes, options);
	}

	/** Add a floating shape anchored at an absolute CP of the main text or a header. With `text` it holds a text box. */
	addShape(cp: number, options: DocNewShapeOptions = {}): DocEditableShape {
		return docHandles.addShape(this.#editor, cp, (src) => addShape(src, cp, options));
	}
	/**
	 * Group shapes of the main text or of the headers. The group is anchored where the first one was.
	 * Their positions must be measured from the same edges.
	 */
	groupShapes(shapes: readonly DocEditableShape[], options: { name?: string } = {}): DocEditableShape {
		return docHandles.groupShapes(this.#editor, shapes, options.name);
	}
	/** Add a text box; shorthand for {@link addShape} with type `textBox`. */
	addTextBox(cp: number, text: string, options: Omit<DocShapeFormatChange, 'wordArt'> = {}): DocEditableShape {
		return this.addShape(cp, { ...options, type: 'textBox', text });
	}
	/** Add a floating picture anchored at an absolute CP of the main text or a header. */
	addFloatingPicture(cp: number, bytes: Uint8Array, options: DocNewFloatingPictureOptions = {}): DocEditableShape {
		return docHandles.addShape(this.#editor, cp, (src) => addFloatingPicture(src, cp, bytes, options));
	}

	/** Add a bookmark over absolute CPs `[cpStart, cpEnd)` of one story. */
	addBookmark(name: string, cpStart: number, cpEnd: number = cpStart): DocEditableBookmark {
		return docHandles.addBookmark(this.#editor, name, cpStart, cpEnd);
	}

	#paragraphAlignments(): readonly (DocParagraphAlignment | undefined)[] {
		if (this.#alignmentsCache?.revision !== this.revision)
			this.#alignmentsCache = { revision: this.revision, alignments: readDocParagraphAlignments(this.getBytes()) };
		return this.#alignmentsCache.alignments;
	}

	#setParagraphAlignment(index: number, value: DocParagraphAlignment | undefined): void {
		if (typeof value !== 'string') throw new UnsupportedOle2EditError('invalid-formatting');
		if (!Object.hasOwn(ALIGNMENTS, value)) throw new UnsupportedOle2EditError('invalid-formatting');
		let bytes: Uint8Array;
		try { bytes = this.#editor.recording ? unfit() : writeDocParagraphAlignment(this.getBytes(), index, value); }
		catch (error) {
			if (isLimit(error)) throw new UnsupportedOle2EditError((error as Error).message);
			// No exclusive operand to overwrite: write a new exception instead.
			const { start } = this.#items[index]!;
			this.#edit((src) => {
				const outcome = formatParagraphs(src, start, start + this.#text[index]!.length + 1, { alignment: ALIGNMENTS[value] });
				if (readDocParagraphAlignments(outcome.bytes)[index] !== value) throw new UnsupportedOle2EditError('opaque-formatting');
				return outcome;
			});
			return;
		}
		const text = readOleDocParagraphs(bytes), alignments = readDocParagraphAlignments(bytes);
		if (!text || text.length !== this.#text.length || text.some((t, i) => t !== this.#text[i]) || alignments[index] !== value)
			throw new UnsupportedOle2EditError('invalid-document');
		this.commitBytes(bytes);
	}

	#currentRuns(): readonly ParsedDocCharacterRun[] {
		if (this.#runsCache?.revision !== this.revision)
			this.#runsCache = { revision: this.revision, runs: readDocCharacterRuns(this.getBytes()) };
		return this.#runsCache.runs;
	}

	#paragraphStyles(): readonly (number | undefined)[] {
		if (this.#stylesCache?.revision !== this.revision)
			this.#stylesCache = { revision: this.revision, styles: readDocParagraphStyleIndices(this.getBytes()) };
		return this.#stylesCache.styles;
	}

	#paragraphRuns(index: number): readonly DocCharacterRun[] {
		let start = 0;
		for (let i = 0; i < index; i++) start += this.#text[i]!.length + 1;
		const end = start + this.#text[index]!.length, owner = this, revision = this.revision;
		try {
			return Object.freeze(this.#currentRuns().filter((r) => r.cpStart < end && r.cpEnd > start).map((run) => {
				const cpStart = Math.max(start, run.cpStart), cpEnd = Math.min(end, run.cpEnd);
				let bold = run.directBold, italic = run.directItalic, size = run.directFontSizePoints, underline = run.directUnderline, sprms = run.sprms;
				const set = (flag: 'bold' | 'italic' | 'size' | 'underline', value: boolean | number | DocUnderline | undefined) => {
					if (owner.revision !== revision) throw new UnsupportedOle2EditError('stale-run');
					if (flag === 'underline' ? typeof value !== 'string' : flag === 'size' ? typeof value !== 'number' : typeof value !== 'boolean') throw new UnsupportedOle2EditError('invalid-formatting');
					let bytes: Uint8Array;
					try { bytes = owner.#editor.recording ? unfit() : flag === 'underline' ? writeDocCharacterRunUnderline(owner.getBytes(), cpStart, cpEnd, value as DocUnderline) : flag === 'size' ? writeDocCharacterRunFontSize(owner.getBytes(), cpStart, cpEnd, value as number) : writeDocCharacterRunFlag(owner.getBytes(), cpStart, cpEnd, flag, value as boolean); }
					catch (error) {
						const reason = error instanceof Error ? error.message : 'unsupported-formatting';
						if (reason === 'invalid-formatting' || isLimit(error)) throw new UnsupportedOle2EditError(reason);
						// No exclusive operand to overwrite: write a new exception for exactly this run.
						const key = ({ bold: 'directBold', italic: 'directItalic', size: 'directFontSizePoints', underline: 'directUnderline' } as const)[flag];
						owner.#edit((src) => {
							const outcome = formatCharacters(src, cpStart, cpEnd, { [flag === 'size' ? 'sizePt' : flag]: value });
							// Properties this handle cannot decode would keep hiding the value; `setFormat` accepts them.
							if (readDocCharacterRuns(outcome.bytes).find((r) => r.cpStart <= cpStart && r.cpEnd > cpStart)?.[key] !== value) throw new UnsupportedOle2EditError('opaque-formatting');
							return outcome;
						});
						bytes = owner.getBytes();
					}
					const text = readOleDocParagraphs(bytes);
					if (!text || text.length !== owner.#text.length || text.some((t, i) => t !== owner.#text[i])) throw new UnsupportedOle2EditError('invalid-document');
					readDocCharacterRuns(bytes); // Revalidate the candidate before the atomic commit.
					owner.commitBytes(bytes);
					if (flag === 'bold') bold = value as boolean; else if (flag === 'italic') italic = value as boolean; else if (flag === 'underline') underline = value as DocUnderline; else size = value as number;
					const opcode = flag === 'bold' ? 0x0835 : flag === 'italic' ? 0x0836 : flag === 'underline' ? 0x2a3e : 0x4a43;
					const operand = flag === 'size' ? [(value as number) * 2 & 255, (value as number) * 2 >>> 8] : flag === 'underline' ? [value === 'none' ? 0 : value === 'single' ? 1 : 3] : [Number(value)];
					const written = Object.freeze({ opcode, operand: Object.freeze(operand) });
					sprms = Object.freeze(sprms.some((p) => p.opcode === opcode) ? sprms.map((p) => (p.opcode === opcode ? written : p)) : [...sprms, written]);
				};
				return Object.freeze({ cpStart, cpEnd, text: run.text.slice(cpStart - run.cpStart, cpEnd - run.cpStart), get directFontSizePoints() { return size; }, set directFontSizePoints(value: number | undefined) { set('size', value); }, get sprms() { return sprms; },
					get format() {
						if (owner.revision !== revision) throw new UnsupportedOle2EditError('stale-run');
						return owner.#editor.read((src) => paragraphAt(src, cpStart).runs.find((r) => cpStart >= r.cpStart && cpStart < r.cpEnd)?.props);
					},
					setFormat(change: DocCharacterFormatChange) {
						if (owner.revision !== revision) throw new UnsupportedOle2EditError('stale-run');
						owner.formatRange(cpStart, cpEnd, change);
					},
					get directBold() { return bold; }, set directBold(value: boolean | undefined) { set('bold', value); },
					get directUnderline() { return underline; }, set directUnderline(value: DocUnderline | undefined) { set('underline', value); },
					get directItalic() { return italic; }, set directItalic(value: boolean | undefined) { set('italic', value); },
				});
			}));
		} catch (error) {
			if (error instanceof UnsupportedOle2EditError) throw error;
			throw new UnsupportedOle2EditError('unsupported-formatting');
		}
	}

	#setParagraphText(index: number, value: string): void {
		if (typeof value !== 'string') throw new UnsupportedOle2EditError('invalid-text');
		const old = this.#text[index]!;
		if (value === old) return;
		const { start } = this.#items[index]!;
		// Text that fits its place is patched in place, which leaves every table and formatting page as it was.
		const patch = !this.#editor.recording && value.length === old.length && !/[\r\n]/u.test(value) ? tryWriteOleDocParagraphEdit(this.getBytes(), index, value) : undefined;
		if (patch?.status === 'edited' && patch.strategy === 'preserved-runs') return this.#commitLegacy(patch.bytes, index, value);
		try {
			this.#editor.source();
		} catch (error) {
			// Another part of the file is unreadable to the model; the narrow writer checks what it needs itself.
			const result = this.#editor.recording || /[\r\n]/u.test(value) ? undefined : tryWriteOleDocParagraphEdit(this.getBytes(), index, value);
			if (result?.status !== 'edited') throw error;
			this.#commitLegacy(result.bytes, index, value);
			this.#editor.record(start, old.length, value.length);
			return;
		}
		this.#edit((src) => setText(src, start, start + old.length, value));
	}

	#commitLegacy(bytes: Uint8Array, index: number, value: string): void {
		const text = readOleDocParagraphs(bytes);
		if (!text || text.length !== this.#text.length || text[index] !== value)
			throw new UnsupportedOle2EditError('invalid-document');
		this.commitBytes(bytes);
		this.#text = Object.freeze(text);
	}
}
