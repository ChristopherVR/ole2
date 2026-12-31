/**
 * Live handles of the editable DOC model: stories, paragraphs, runs, tables,
 * headers and footers, notes, comments, text boxes, fields, bookmarks and
 * styles. A handle keeps naming the same item while other parts of the
 * document change; when its item is gone, using it throws `stale-…`.
 *
 * @module doc-edit-handles
 */
import { editOleDocumentProperties, type OleDocumentPropertyEdit } from './ole-document-properties.js';
import type { OlePropertyEditOptions } from './ole-property-types.js';
import type { DocCharProps } from './doc-char-props.js';
import { addBookmark, bookmarkIndex, removeBookmark, renameBookmark } from './doc-edit-bookmarks.js';
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import {
	createHeader, deleteRow, directCharacterProps, directParagraphProps, formatCharacters, formatParagraphs,
	insertParagraphAfter, insertParagraphBefore, insertRow, replaceText, tableRole,
} from './doc-edit-ops.js';
import type { CharacterMove, EditOutcome, ItemCounts, NewParagraphOptions } from './doc-edit-ops.js';
import { openEditSource, paragraphIndexAt } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { addBuiltInStyles, addStyle, formatStyle } from './doc-edit-styles.js';
import type { DocNewStyleOptions, StyleChange } from './doc-edit-styles.js';
import { formatCell, formatRow, formatSection, setFacingPages } from './doc-edit-layout.js';
import type { DocCellFormatChange, DocRowFormatChange, DocSectionFormatChange } from './doc-edit-layout.js';
import { compactDocument } from './doc-compact.js';
import type { DocCompactOptions } from './doc-compact.js';
import type { DocCompactLoss } from './doc-compact-damage.js';
import { listNumber, listPlaces } from './doc-list-numbers.js';
import type { DocListNumber } from './doc-list-numbers.js';
import { dropStorages, insertGraph, insertObject, removeObject, replaceObject, setGraph, setPreview } from './doc-edit-objects.js';
import type { DocNewGraphOptions, DocNewObjectOptions } from './doc-edit-objects.js';
import { insertOtherControl, readControlState, writeControlState } from './doc-edit-other-controls.js';
import type { DocControlState, DocControlStreams, DocOtherControlOptions } from './doc-edit-other-controls.js';
import { changeDocControl, controlName, insertControl, readDocControl } from './doc-edit-controls.js';
import type { DocControl, DocControlChange, DocControlPreviewOptions, DocNewControlOptions } from './doc-edit-controls.js';
import { readGraph } from './doc-graph.js';
import type { DocGraphChange, DocGraphData } from './doc-graph.js';
import { graphStream, readObjectFile } from './doc-ole-storage.js';
import type { DocObjectFile } from './doc-ole-storage.js';
import { formatFormField, formsOnly, insertFormField, removeFormField, setFormsOnly, setFormText } from './doc-edit-forms.js';
import type { DocFormFieldChange, DocNewFormFieldOptions } from './doc-edit-forms.js';
import type { DocFormField, DocFormFieldType } from './doc-form-fields.js';
import { addList, addListInstance, formatListLevel, overrideListLevel } from './doc-edit-lists.js';
import type { DocListLevelFormatChange, DocNewListOptions } from './doc-edit-lists.js';
import type { DocListLevel, DocListLevelOverride } from './doc-lists.js';
import { addComment, addNote, addReply, customMark, removeNote, setCustomMark } from './doc-edit-notes.js';
import type { NewCommentOptions, NoteKind } from './doc-edit-notes.js';
import type { DocSection } from './doc-sections.js';
import { unlinkField } from './doc-edit-fields.js';
import { removeFieldWithMarks, removeShapeWithField, unlinkNestedFields } from './doc-edit-field-removal.js';
import { insertPicture, replacePicture, resizePicture, setPictureAlt } from './doc-edit-pictures.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import { addMember, formatMember, groupShapes, removeMember, replaceMemberPicture, ungroupShape } from './doc-edit-groups.js';
import type { DocNewMemberOptions } from './doc-edit-groups.js';
import { linkTextBoxes } from './doc-edit-boxes.js';
import { formatShape, replaceFloatingPicture } from './doc-edit-shapes.js';
import type { DocShapeFormatChange } from './doc-edit-shapes.js';
import { insertTable, insertTableAfter, TableEditor } from './doc-edit-tables.js';
import { removeFromTable, setTextOverTables } from './doc-edit-table-removal.js';
import type { DocTableRemovalOptions } from './doc-edit-table-removal.js';
import type { DocNewColumnOptions, DocNewTableOptions } from './doc-edit-tables.js';
import { gridBoundaries } from './doc-tables.js';
import { addEntry, autoTextOf, editEntries, hasAutoText, isTemplate, removeEntry, renameEntry, setEntryText, setTemplate } from './doc-autotext.js';
import type { DocAutoText, DocAutoTextType, DocNewAutoTextOptions } from './doc-autotext.js';
import { updateFields } from './doc-edit-field-results.js';
import type { DocFieldUpdate, DocUpdateFieldOptions } from './doc-edit-field-results.js';
import { addSmartTag, addXmlTag, removeSmartTag, removeXmlTag } from './doc-edit-tags.js';
import type { DocNewXmlTag } from './doc-edit-tags.js';
import { readTags, tagIds } from './doc-tags.js';
import type { DocTag, TagKind } from './doc-tags.js';
import { unlistedFields } from './doc-unlisted-fields.js';
import { readVariables, setVariable } from './doc-variables.js';
import type { DocVariable } from './doc-variables.js';
import { recordOutcome } from './doc-edit-record.js';
import type { DocChangeAuthor } from './doc-edit-record.js';
import { listRevisions, setTracksChanges, settleRevision, settleRevisions, tracksChanges } from './doc-edit-revisions.js';
import type { DocRevision } from './doc-edit-revisions.js';
import { createHeaderStory, deleteSectionBreak, insertSectionBreak } from './doc-edit-sections.js';
import { chain, removeParagraph, setContainerText, setText } from './doc-edit-text.js';
import type { DocFormatParagraph } from './doc-formatting.js';
import type { DocHeaderFooter, DocHeaderFooterKind, DocHeaderFooterVariant } from './doc-headers-footers.js';
import type { DocTextBox } from './doc-notes.js';
import type { DocField, DocFieldKind, DocFloatingShape, DocInlinePicture, DocOleObject, DocShapeLook, DocShapeMember } from './doc-objects-types.js';
import type { DocParaProps } from './doc-para-props.js';
import { STORY_ORDER } from './doc-story.js';
import type { DocStoryId, DocStoryRange } from './doc-story.js';
import type { DocStyle, DocStyleType } from './doc-styles.js';
import type { DocApplyTableStyleOptions } from './doc-edit-table-styles.js';
import { readTableStyle } from './doc-table-styles.js';
import type { DocTableStyleFormat, DocTableStyleOptions } from './doc-table-styles.js';
import type { DocCellProps, DocRowProps } from './doc-table-props.js';
import type { DocTable, DocTableCell, DocTableRow } from './doc-tables.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';

/** Characters with the same formatting. A run is a snapshot: after any edit it throws `stale-run`. */
export interface DocEditableRun {
	readonly cpStart: number;
	readonly cpEnd: number;
	text: string;
	/** Formatting after defaults, styles and direct exceptions. */
	readonly format: Readonly<DocCharProps>;
	/** Only what is set on the characters themselves. */
	readonly directFormat: Readonly<DocCharProps>;
	setFormat(change: DocCharacterFormatChange): void;
}

/** Text and formatting of an inserted paragraph. */
export interface DocNewParagraphOptions {
	readonly characterFormat?: DocCharacterFormatChange;
	readonly paragraphFormat?: DocParagraphFormatChange;
}

export interface DocEditableParagraph {
	/** Absolute CP of the first character. */
	readonly cpStart: number;
	/** Absolute CP just past the paragraph mark. */
	readonly cpEnd: number;
	/** Text without the mark. A line break (`\r` or `\n`) in a new value starts another paragraph. */
	text: string;
	/** Paragraph style (istd). */
	readonly styleIndex: number;
	readonly format: Readonly<DocParaProps>;
	readonly directFormat: Readonly<DocParaProps>;
	/** Resolved character formatting of the paragraph mark. */
	readonly markFormat: Readonly<DocCharProps>;
	/** The number or bullet a list paragraph shows; undefined outside lists. */
	readonly listNumber: DocListNumber | undefined;
	/** The paragraph ends a table cell. */
	readonly endsCell: boolean;
	readonly runs: readonly DocEditableRun[];
	setFormat(change: DocParagraphFormatChange): void;
	/** Format all characters of the paragraph, its mark included. */
	setCharacterFormat(change: DocCharacterFormatChange): void;
	insertBefore(text: string, options?: DocNewParagraphOptions): void;
	insertAfter(text: string, options?: DocNewParagraphOptions): void;
	/** Insert a table before or after this paragraph; in a cell it becomes a nested table. */
	insertTableBefore(options: DocNewTableOptions): DocEditableTable;
	insertTableAfter(options: DocNewTableOptions): DocEditableTable;
	remove(): void;
}

/** A piece of the document with its own paragraphs: a story, cell, header, note, comment or text box. */
export interface DocEditableContainer {
	readonly story: DocStoryId;
	readonly cpStart: number;
	/** Absolute CP just past the container's last mark. */
	readonly cpEnd: number;
	/** Text without the last mark; paragraphs are separated by `\r`. Setting it keeps each paragraph's formatting. */
	text: string;
	/** Paragraphs in order, those in table cells included; row ends are left out. */
	readonly paragraphs: readonly DocEditableParagraph[];
}

export interface DocEditableCell extends DocEditableContainer {
	readonly gridColumn: number;
	readonly columnSpan: number;
	readonly rowSpan: number;
	readonly props: DocCellProps | undefined;
	readonly tables: readonly DocEditableTable[];
	setFormat(change: DocCellFormatChange): void;
	/** Resize this cell only; the cells right of it move. */
	setWidth(widthTwips: number): void;
	/** Join this cell with the next `count` cells of its row (1 when left out) and return the joined cell. */
	mergeRight(count?: number): DocEditableCell;
	/** Merge this cell with the cells of the next `count` rows (1 when left out); their text moves here. */
	mergeDown(count?: number): void;
	/** Undo a vertical merge. */
	unmerge(): void;
	/** Divide the cell. Columns share its paragraphs in order; with rows the text stays in the first part. */
	split(parts: { columns?: number; rows?: number }): void;
}

export interface DocEditableRow {
	readonly cells: readonly DocEditableCell[];
	readonly props: DocRowProps | undefined;
	/** Add a row with this row's layout and formatting; `texts` fills its cells from the left. */
	insertBefore(texts?: readonly string[]): void;
	insertAfter(texts?: readonly string[]): void;
	/** Delete the row with the bookmarks in it. */
	remove(options?: DocTableRemovalOptions): void;
	setFormat(change: DocRowFormatChange): void;
}

export interface DocEditableTable {
	readonly story: DocStoryId;
	/** 1 for an outermost table. */
	readonly level: number;
	readonly rows: readonly DocEditableRow[];
	/** Widths of the grid columns in twips. */
	readonly columnWidths: readonly number[];
	/** Set the width of every grid column. */
	setColumnWidths(widthsTwips: readonly number[]): void;
	/** Add a column before grid column `index`; the column count adds it at the end. */
	insertColumn(index: number, options?: DocNewColumnOptions): void;
	deleteColumn(index: number, options?: DocTableRemovalOptions): void;
	/** Table style (istd); that of Table Normal when the table names none. */
	readonly styleId: number;
	/** Parts of the style the table uses. */
	readonly styleOptions: DocTableStyleOptions;
	/** Name a table style (istd) without changing how the cells look. */
	setStyle(styleId: number): void;
	/**
	 * Give the cells the borders, shading and vertical alignment of the table style, in place of their own.
	 * Text takes its formatting from the style; `replaceText` takes away direct formatting that hides it, except in cells that hold another table.
	 */
	applyStyle(options?: DocApplyTableStyleOptions): void;
	/** Delete the table with its content and the bookmarks in it. */
	remove(options?: DocTableRemovalOptions): void;
}

export interface DocEditableHeaderFooter extends DocEditableContainer {
	readonly section: number;
	readonly kind: DocHeaderFooterKind;
	readonly variant: DocHeaderFooterVariant;
	/** The section has no story of its own here; setting `text` creates one. */
	readonly inherited: boolean;
	readonly empty: boolean;
}

export interface DocEditableNote extends DocEditableContainer {
	/** Main-story CP of the reference mark. */
	readonly refCp: number;
	readonly autoNumbered: boolean;
	/** The mark the author typed; undefined for an automatic number, which cannot be set. */
	mark: string | undefined;
	/** Delete the note and its reference mark. */
	remove(): void;
}

export interface DocEditableComment extends DocEditableContainer {
	readonly refCp: number;
	readonly author: string | undefined;
	readonly initials: string | undefined;
	/** Main-story CPs of the commented text; absent for a comment on a point. */
	readonly scope: { readonly cpStart: number; readonly cpEnd: number } | undefined;
	readonly date: string | undefined;
	/** Comments that answer this one. */
	readonly replies: readonly DocEditableComment[];
	/** Answer this comment; the answer goes to the end of its thread. */
	reply(text: string, options?: NewCommentOptions): DocEditableComment;
	/** Delete the comment with its replies, reference mark and range. */
	remove(): void;
}

export interface DocEditableListLevel {
	readonly level: number;
	readonly properties: DocListLevel;
	/** Changes every paragraph that uses this level of the list. */
	setFormat(change: DocListLevelFormatChange): void;
}

/** What paragraphs select with `setFormat({ ilfo, ilvl })`: a list, with differences per level. */
export interface DocEditableListInstance {
	readonly ilfo: number;
	/** Index in `doc.lists`; undefined when the file does not hold the list. */
	readonly list: number | undefined;
	readonly overrides: readonly DocListLevelOverride[];
	/**
	 * Change a level for this instance only. A `startAt` makes the numbers start
	 * again there; `null` removes the differences of the level.
	 */
	overrideLevel(level: number, change: DocListLevelFormatChange | null): void;
}

/** A list definition; `paragraph.format.numbering` leads to it through `readDocModel(...).lists.overrides`. */
export interface DocEditableList {
	readonly index: number;
	readonly lsid: number;
	readonly levels: readonly DocEditableListLevel[];
}

export interface DocEditableSection {
	readonly index: number;
	/** Page setup with defaults filled in, and the section's position. */
	readonly properties: DocSection;
	/** The section's own six header and footer slots. */
	readonly headersFooters: readonly DocEditableHeaderFooter[];
	setFormat(change: DocSectionFormatChange): void;
	/**
	 * Remove the break that ends this section. Its text takes over the page setup of the next section, and
	 * its headers and footers go unless the next section has none of its own. Text that ends with the break
	 * stays a paragraph of its own; with `join` it runs on into the first paragraph of the next section, as
	 * when Word's user deletes the break.
	 */
	removeBreak(options?: { readonly join?: boolean }): void;
}

export interface DocEditableTextBox extends DocEditableContainer {
	readonly shapeId: number | undefined;
}

export interface DocEditableField {
	readonly story: DocStoryId;
	readonly kind: DocFieldKind;
	/** Parsed field at the time of reading. */
	readonly details: DocField;
	/** Field code. The field type (its first word) cannot change. */
	instruction: string;
	/** Stored result text. {@link update} works it out anew. */
	result: string;
	/** Work the result out, for the kinds of field that need no page layout. The rest is left alone and says why. */
	update(options?: DocUpdateFieldOptions): DocFieldUpdate;
	/** Replace the field by its result. Fields in the result become text too, unless `keepNested` is set. */
	unlink(options?: { readonly keepNested?: boolean }): void;
	/** Delete the field with its result. Notes, comments and drawings in it refuse, unless `removeAnchors` deletes them too. */
	remove(options?: { readonly removeAnchors?: boolean }): void;
}

export interface DocEditableFormField {
	readonly story: DocStoryId;
	readonly type: DocFormFieldType;
	readonly name: string;
	/** Settings and state at the time of reading. */
	readonly details: DocFormField;
	/** Text of a text field, state of a check box, or index of the chosen entry. */
	value: string | boolean | number;
	/** Change settings; a new name also renames the bookmark around the field. */
	setFormat(change: DocFormFieldChange): void;
	/** Delete the field, its result and its bookmark. */
	remove(): void;
}

export interface DocEditableObject {
	readonly story: DocStoryId;
	/** Position of the character that stands for the object. */
	readonly cp: number;
	/** Class name of the application that edits the object, such as `Excel.Sheet.8`. */
	readonly progId: string | undefined;
	readonly linked: boolean;
	readonly showAsIcon: boolean;
	readonly preview: DocInlinePicture | undefined;
	/** The embedded file, ready to save or open; undefined for a link or a control. */
	readonly file: DocObjectFile | undefined;
	/** Data of a Microsoft Graph chart; undefined for other objects. A chart of Excel is in `file`. */
	readonly chart: DocGraphData | undefined;
	/** Change the data or title of a Microsoft Graph chart and draw its picture again; a surface chart keeps the one it has. */
	setChart(change: DocGraphChange): void;
	/** What an ActiveX control of Microsoft Forms shows and holds; undefined for other objects. */
	readonly control: DocControl | undefined;
	/** Name by which macros know a control. */
	readonly controlName: string | undefined;
	/** Change such a control and draw its picture again, unless `preview` gives one. */
	setControl(change: DocControlChange, options?: DocControlPreviewOptions): void;
	/** Class and streams of an ActiveX control of any library. */
	readonly controlState: DocControlState | undefined;
	/** Replace streams of a control of another library with what such a control wrote. Streams that are not named stay. */
	setControlState(state: DocControlStreams, options?: DocControlPreviewOptions): void;
	/** Embed another file. The preview and its size stay unless given. */
	replace(options: DocNewObjectOptions): void;
	/** Show another picture, or resize the current one when `picture` is left out. */
	setPreview(picture: Uint8Array | undefined, options?: DocNewPictureOptions): void;
	remove(): void;
}

export interface DocEditableBookmark {
	name: string;
	readonly story: DocStoryId;
	readonly cpStart: number;
	readonly cpEnd: number;
	/** Bookmarked text; the bookmark covers the new text after setting it. */
	text: string;
	/** Delete the bookmark and keep its text. */
	remove(): void;
}

/** A smart tag or a custom XML tag of Word 2003. */
export interface DocEditableTag extends DocTag {
	/** Text in the tag, without the marks of an XML tag. */
	readonly text: string;
	/** Remove the tag and keep its text. */
	remove(): void;
}

export interface DocEditableStyle {
	/** Index used by `styleIndex` and `styleId`. */
	readonly istd: number;
	readonly name: string;
	readonly type: DocStyleType;
	readonly basedOn: number | undefined;
	/** The style's own formatting, without the styles it is based on. */
	readonly paragraph: Readonly<DocParaProps>;
	readonly character: Readonly<DocCharProps>;
	/** Borders, shading and parts of a table style; undefined for other styles. */
	readonly table: DocTableStyleFormat | undefined;
	/** Change the style's own formatting; every use of the style follows. */
	setFormat(change: StyleChange): void;
}

/** What a floating shape and a member of a group can do. */
interface DocShapeActions {
	/** The shapes and groups directly inside a group, from back to front. */
	readonly members: readonly DocEditableShapeMember[];
	/** Add a shape, text box, WordArt or picture in front of the other members of a group. Positions count from the corner of the outermost group. */
	addMember(options: DocNewMemberOptions): DocEditableShapeMember;
	/** Let the text of this box run on into another, empty one of the same story. */
	linkTo(next: DocEditableShape | DocEditableShapeMember): void;
	/** End the text in this box; the boxes after it start an empty text of their own. */
	unlink(): void;
}

/** A shape or group inside a group. */
export interface DocEditableShapeMember extends DocShapeActions {
	readonly details: DocShapeMember;
	readonly textBox: DocEditableTextBox | undefined;
	/** Position and size count from the corner of the outermost group. The groups around the member grow or shrink to fit. */
	setFormat(change: DocShapeFormatChange): void;
	replacePicture(bytes: Uint8Array): void;
	/** Delete the member with its text. The last member of a group cannot go. */
	remove(): void;
}

/** A floating shape, picture or text box. */
export interface DocEditableShape extends DocShapeActions {
	/** Position, size and look as stored. */
	readonly details: DocFloatingShape;
	/** The shape's text, when it has any. */
	readonly textBox: DocEditableTextBox | undefined;
	setFormat(change: DocShapeFormatChange): void;
	/** Show another image in a floating picture. */
	replacePicture(bytes: Uint8Array): void;
	/** Replace a group by its members, each anchored where the group was; returns them. */
	ungroup(): readonly DocEditableShape[];
	/** Delete the shape with its text. Text shared with other linked boxes stays in those. */
	remove(): void;
}

/** An inline picture. */
export interface DocEditablePicture {
	/** The stored picture with its image bytes. */
	readonly details: DocInlinePicture;
	readonly widthTwips: number;
	readonly heightTwips: number;
	/** Alternative text; empty when there is none. */
	alt: string;
	/** With one side given the other keeps the proportions. */
	resize(size: { widthTwips?: number; heightTwips?: number }): void;
	/** Show another PNG, JPEG, GIF, TIFF, BMP, EMF or placeable WMF file. Size, crop and description stay unless given. */
	replace(bytes: Uint8Array, options?: DocNewPictureOptions): void;
	remove(): void;
}

/** A tracked change. */
export interface DocEditableRevision extends DocRevision {
	/** The changed characters. */
	readonly text: string;
	/** Make the change final. Accepting a deletion removes its text. */
	accept(): void;
	/** Undo the change. Rejecting an insertion removes its text. */
	reject(): void;
}

export interface DocEditHost {
	readonly revision: number;
	getBytes(): Uint8Array;
	commit(bytes: Uint8Array): void;
}

const count = (text: string, ch: string) => text.split(ch).length - 1;

/** Translate engine refusals and unreadable input to the public error. */
function guarded<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof UnsupportedOle2EditError) throw error;
		if (error instanceof DocEditRefusal) throw new UnsupportedOle2EditError(error.reason);
		throw new UnsupportedOle2EditError(error instanceof Error ? error.message : 'invalid-document');
	}
}

interface TrackedMove extends CharacterMove {
	readonly revision: number;
}

/** Owns the parsed state of the current revision, applies edits and keeps handles current. */
export class DocEditor {
	readonly #host: DocEditHost;
	/** Text and formatting only change the document and table streams, so every revision is built
	 * from the first one and released sectors do not pile up. Property edits are applied to it as well. */
	#base: Uint8Array;
	#source: { revision: number; source: EditSource } | undefined;
	readonly #log: TrackedMove[] = [];

	/** Edits are written as tracked changes of this author. */
	recording: DocChangeAuthor | undefined;

	constructor(host: DocEditHost) {
		this.#host = host;
		this.#base = host.getBytes();
	}

	get revision(): number {
		return this.#host.revision;
	}

	/** Carry a committed property edit over to the bytes later edits are built from. */
	propertiesCommitted(edits: readonly OleDocumentPropertyEdit[], options?: OlePropertyEditOptions): void {
		const result = editOleDocumentProperties(this.#base, edits, options);
		this.#base = result.ok ? result.bytes : this.#host.getBytes();
		this.#source = undefined;
	}

	/** Commit a change of storages that hold none of the text, for later edits as well. */
	changeStorages(change: (file: Uint8Array) => Uint8Array): void {
		const base = change(this.#base);
		this.#host.commit(change(this.#host.getBytes()));
		this.#base = base;
		this.#source = undefined;
	}

	source(): EditSource {
		if (this.#source?.revision !== this.revision) this.#source = { revision: this.revision, source: guarded(() => openEditSource(this.#host.getBytes(), this.#base)) };
		return this.#source.source;
	}

	read<T>(run: (src: EditSource) => T): T {
		return guarded(() => run(this.source()));
	}

	/** Build, re-read and check a candidate, then commit it. On any problem the document is unchanged. */
	apply(operation: (src: EditSource) => EditOutcome, expected: ItemCounts = {}, untracked = false): void {
		guarded(() => {
			const src = this.source();
			let outcome = operation(src);
			if (outcome.bytes === src.bytes) return;
			if (this.recording && !untracked) {
				const recorded = recordOutcome(src, { ...outcome, items: { ...outcome.items, ...expected } }, this.recording);
				({ outcome } = recorded);
				if (recorded.rewritten) expected = {};
			}
			let base = outcome.base ?? src.base;
			let next = openEditSource(outcome.bytes, base);
			verify(src, next, outcome, { ...outcome.items, ...expected });
			// Storages of deleted objects go with them.
			const marks = (s: EditSource) => count(s.ctx.text, '\u0001') + count(s.ctx.text, '\u0014');
			const unused = marks(next) < marks(src) || outcome.base ? new Set(src.objects.oleObjects.map((o) => o.storageName)) : new Set<string>();
			if (unused.size) for (const o of next.objects.oleObjects) unused.delete(o.storageName);
			if (unused.size) {
				const slim = dropStorages(outcome.bytes, base, unused);
				({ base } = slim);
				next = openEditSource(slim.bytes, base);
			}
			const before = this.revision;
			this.#host.commit(next.bytes);
			if (this.revision === before) return;
			this.#base = base;
			this.#source = { revision: this.revision, source: next };
			for (const move of outcome.moves) this.#log.push({ ...move, revision: this.revision });
		});
	}

	/** Note a text change another writer committed. */
	record(at: number, removed: number, inserted: number): void {
		this.#log.push({ at, removed, inserted, gone: new Set(), revision: this.revision });
	}

	/** Moves made after `revision`, oldest first. */
	#since(revision: number): readonly TrackedMove[] {
		let from = this.#log.length;
		while (from > 0 && this.#log[from - 1]!.revision > revision) from--;
		return this.#log.slice(from);
	}

	/** Follow a character; undefined when it was deleted. */
	followCharacter(cp: number, revision: number): number | undefined {
		let at = cp;
		for (const m of this.#since(revision)) {
			if (at < m.at) continue;
			if (at < m.at + m.removed) return undefined;
			at += m.inserted - m.removed;
		}
		return at;
	}

	/** Follow the start of a paragraph; undefined when the paragraph was deleted. */
	followStart(cp: number, revision: number): number | undefined {
		let at = cp;
		for (const m of this.#since(revision)) {
			if (m.gone.has(at)) return undefined;
			if (at < m.at || (at === m.at && !(m.before && m.removed === 0))) continue;
			if (at > m.at && at < m.at + m.removed) return undefined;
			at += at === m.at ? m.inserted : m.inserted - m.removed;
		}
		return at;
	}
}

function verify(src: EditSource, next: EditSource, outcome: EditOutcome, expected: ItemCounts): void {
	const ends = (s: string) => count(s, '\u0015');
	const known = new Set(src.warnings);
	if (next.ctx.text !== outcome.text) refuse('verification-text');
	if (next.warnings.some((w) => !known.has(w))) refuse('verification-structure');
	const fields = (s: EditSource) => s.fields.length + unlistedFields(s).length;
	if (fields(next) - fields(src) !== ends(next.ctx.text) - ends(src.ctx.text)) refuse('verification-fields');
	if (next.bookmarks.length - src.bookmarks.length !== (expected.bookmarks ?? 0)) refuse('verification-bookmarks');
	if (expected.pictures && next.objects.inlinePictures.length - src.objects.inlinePictures.length !== expected.pictures) refuse('verification-pictures');
	if (expected.oleObjects && next.objects.oleObjects.length - src.objects.oleObjects.length !== expected.oleObjects) refuse('verification-objects');
	if (expected.shapes && next.objects.floatingShapes.length - src.objects.floatingShapes.length !== expected.shapes) refuse('verification-shapes');
	for (const key of ['sections', 'footnotes', 'endnotes', 'comments', 'textboxes', 'headersFooters'] as const) {
		if (next.structure[key].length - src.structure[key].length !== (expected[key] ?? 0)) refuse(`verification-${key}`);
	}
}

const isText = (p: DocFormatParagraph) => tableRole(p) !== 'row';

/** Handle on the paragraph starting at `cp`. */
export class ParagraphHandle implements DocEditableParagraph {
	readonly #editor: DocEditor;
	#start: number;
	#revision: number;

	constructor(editor: DocEditor, start: number) {
		this.#editor = editor;
		this.#start = start;
		this.#revision = editor.revision;
	}

	#at(src: EditSource): DocFormatParagraph {
		const start = this.#editor.followStart(this.#start, this.#revision);
		const p = start === undefined ? undefined : src.paragraphs[paragraphIndexAt(src, start)];
		if (!p || p.cpStart !== start) return refuse('stale-paragraph');
		this.#start = start;
		this.#revision = this.#editor.revision;
		return p;
	}

	#get<T>(read: (p: DocFormatParagraph, src: EditSource) => T): T {
		return this.#editor.read((src) => read(this.#at(src), src));
	}

	get cpStart() { return this.#get((p) => p.cpStart); }
	get cpEnd() { return this.#get((p) => p.cpEnd); }
	get text() { return this.#get((p, src) => src.ctx.text.slice(p.cpStart, p.cpEnd - 1)); }
	set text(value: string) {
		this.#editor.apply((src) => {
			const p = this.#at(src);
			return setText(src, p.cpStart, p.cpEnd - 1, value);
		});
	}
	get styleIndex() { return this.#get((p) => p.style); }
	get format() { return this.#get((p) => Object.freeze({ ...p.props })); }
	get directFormat() { return this.#get((p, src) => Object.freeze(directParagraphProps(src, p))); }
	get markFormat() { return this.#get((p) => p.markProps); }
	get listNumber() { return this.#get((p, src) => listNumber(listPlaces(src.formatting).get(p.cpStart))); }
	get endsCell() { return this.#get((p) => tableRole(p) === 'cell'); }
	get runs(): readonly DocEditableRun[] {
		return this.#get((p, src) => Object.freeze(p.runs.filter((r) => r.cpStart < p.cpEnd - 1).map((r) => runHandle(this.#editor, src, r.cpStart, Math.min(r.cpEnd, p.cpEnd - 1), r.props))));
	}
	setFormat(change: DocParagraphFormatChange): void {
		this.#editor.apply((src) => {
			const p = this.#at(src);
			return formatParagraphs(src, p.cpStart, p.cpEnd, change);
		});
	}
	setCharacterFormat(change: DocCharacterFormatChange): void {
		this.#editor.apply((src) => {
			const p = this.#at(src);
			return formatCharacters(src, p.cpStart, p.cpEnd, change);
		});
	}
	insertBefore(text: string, options: DocNewParagraphOptions = {}): void {
		this.#editor.apply((src) => insertParagraphBefore(src, this.#at(src), text, options as NewParagraphOptions));
	}
	insertAfter(text: string, options: DocNewParagraphOptions = {}): void {
		this.#editor.apply((src) => insertParagraphAfter(src, this.#at(src), text, options as NewParagraphOptions));
	}
	insertTableBefore(options: DocNewTableOptions): DocEditableTable {
		return docHandles.insertTable(this.#editor, (src) => this.#at(src), options, false);
	}
	insertTableAfter(options: DocNewTableOptions): DocEditableTable {
		return docHandles.insertTable(this.#editor, (src) => this.#at(src), options, true);
	}
	remove(): void {
		this.#editor.apply((src) => removeParagraph(src, this.#at(src), Boolean(this.#editor.recording)));
	}
}

function runHandle(editor: DocEditor, src: EditSource, cpStart: number, cpEnd: number, format: Readonly<DocCharProps>): DocEditableRun {
	const { revision } = editor;
	const text = src.ctx.text.slice(cpStart, cpEnd);
	const current = () => { if (editor.revision !== revision) throw new UnsupportedOle2EditError('stale-run'); };
	return Object.freeze({
		cpStart, cpEnd, format,
		get text() { return text; },
		set text(value: string) {
			current();
			editor.apply((s) => setText(s, cpStart, cpEnd, value));
		},
		get directFormat() {
			current();
			return editor.read((s) => Object.freeze(directCharacterProps(s, cpStart)));
		},
		setFormat(change: DocCharacterFormatChange) {
			current();
			editor.apply((s) => formatCharacters(s, cpStart, cpEnd, change));
		},
	});
}

/** Container whose extent is looked up again for every use. */
class ContainerHandle implements DocEditableContainer {
	protected readonly editor: DocEditor;
	/** Absolute first CP and last mark. */
	readonly #extent: (src: EditSource) => readonly [number, number];

	constructor(editor: DocEditor, extent: (src: EditSource) => readonly [number, number]) {
		this.editor = editor;
		this.#extent = extent;
	}

	get story() { return this.editor.read((src) => src.ctx.storyOf(this.#extent(src)[0])); }
	get cpStart() { return this.editor.read((src) => this.#extent(src)[0]); }
	get cpEnd() { return this.editor.read((src) => this.#extent(src)[1] + 1); }
	get text() { return this.editor.read((src) => src.ctx.text.slice(...this.#extent(src))); }
	set text(value: string) {
		// Recorded changes mark tables row by row, so their text cannot go at once.
		this.editor.apply((src) => (this.editor.recording ? setContainerText : setTextOverTables)(src, ...this.#extent(src), value));
	}
	get paragraphs(): readonly DocEditableParagraph[] {
		return this.editor.read((src) => {
			const [start, mark] = this.#extent(src);
			const out: DocEditableParagraph[] = [];
			for (let i = Math.max(0, paragraphIndexAt(src, start)); i < src.paragraphs.length && src.paragraphs[i]!.cpStart <= mark; i++) {
				if (isText(src.paragraphs[i]!)) out.push(new ParagraphHandle(this.editor, src.paragraphs[i]!.cpStart));
			}
			return Object.freeze(out);
		});
	}
}

/** The content of a story, note, header or text box range without the extra paragraph some of them end with. */
function rangeExtent(range: DocStoryRange, guarded: boolean): readonly [number, number] {
	const guard = guarded && range.cpEnd - range.cpStart > 1 && range.text.at(-2) === '\r' ? 2 : 1;
	return [range.cpStart, Math.max(range.cpStart, range.cpEnd - guard)];
}

/** Outermost and nested tables, depth first. */
function allTables(tables: readonly DocTable[]): DocTable[] {
	const out: DocTable[] = [];
	const stack = [...tables].reverse();
	for (let t = stack.pop(); t; t = stack.pop()) {
		out.push(t);
		for (const row of [...t.rows].reverse()) for (const cell of [...row.cells].reverse()) stack.push(...[...cell.nestedTables].reverse());
	}
	return out;
}

interface CellPlace { readonly cell: DocTableCell; readonly row: DocTableRow; readonly table: DocTable; readonly base: number }
interface RowPlace { readonly row: DocTableRow; readonly table: DocTable; readonly base: number }

class CellHandle extends ContainerHandle implements DocEditableCell {
	readonly #find: (src: EditSource) => CellPlace;
	constructor(editor: DocEditor, mark: number) {
		const { revision } = editor;
		const find = (src: EditSource): CellPlace => {
			const at = editor.followCharacter(mark, revision);
			for (const table of allTables(src.structure.tables)) {
				const base = src.ctx.extents[table.story].start;
				for (const row of table.rows) for (const cell of row.cells) if (base + cell.markCp === at) return { cell, row, table, base };
			}
			return refuse('stale-cell');
		};
		super(editor, (src) => {
			const { cell, base } = find(src);
			return [base + cell.start, base + cell.markCp];
		});
		this.#find = find;
	}
	get gridColumn() { return this.editor.read((src) => this.#find(src).cell.gridColumn); }
	get columnSpan() { return this.editor.read((src) => this.#find(src).cell.columnSpan); }
	get rowSpan() { return this.editor.read((src) => this.#find(src).cell.rowSpan); }
	get props() { return this.editor.read((src) => this.#find(src).cell.props); }
	get tables() { return this.editor.read((src) => Object.freeze(this.#find(src).cell.nestedTables.map((t) => tableHandle(this.editor, src, t)))); }
	setFormat(change: DocCellFormatChange): void {
		this.editor.apply((src) => {
			const { cell, row, base } = this.#find(src);
			// Cells merged into their left neighbour have a definition but no mark.
			const defs = (row.props ?? refuse('unreadable-row')).cells.flatMap((c, i) => (c.horzMerge === 'continue' ? [] : [i]));
			if (defs.length !== row.cells.length) refuse('unreadable-row');
			const at = row.cells.indexOf(cell);
			return formatCell(src, base + row.markCp, defs[at]!, defs[at + 1] ?? row.props!.cells.length, change);
		});
	}
	#change(run: (table: TableEditor, place: CellPlace) => EditOutcome): void {
		this.editor.apply((src) => {
			const place = this.#find(src);
			return run(new TableEditor(src, place.table), place);
		});
	}
	setWidth(widthTwips: number): void { this.#change((t, { row, cell }) => t.setCellWidth(row, cell, widthTwips)); }
	mergeRight(count = 1): DocEditableCell {
		const { at, row } = this.editor.read((src) => {
			const place = this.#find(src);
			return { at: place.row.cells.indexOf(place.cell), row: rowHandle(this.editor, place.base + place.row.markCp) };
		});
		this.#change((t, place) => t.mergeRight(place.row, place.cell, count));
		return row.cells[at]!;
	}
	mergeDown(count = 1): void { this.#change((t, { row, cell }) => t.mergeDown(row, cell, count)); }
	unmerge(): void { this.#change((t, { row, cell }) => t.unmerge(row, cell)); }
	split({ columns = 1, rows = 1 }: { columns?: number; rows?: number }): void {
		if (columns === 1 && rows === 1) return;
		this.#change((t, { row, cell }) => (columns !== 1 && rows !== 1 ? refuse('invalid-split')
			: columns !== 1 ? t.splitColumns(row, cell, columns) : t.splitRows(row, cell, rows)));
	}
}

function rowHandle(editor: DocEditor, mark: number): DocEditableRow {
	const { revision } = editor;
	const find = (src: EditSource): RowPlace => {
		const at = editor.followCharacter(mark, revision);
		for (const table of allTables(src.structure.tables)) {
			const base = src.ctx.extents[table.story].start;
			for (const row of table.rows) if (base + row.markCp === at) return { row, table, base };
		}
		return refuse('stale-row');
	};
	const range = ({ row, base }: RowPlace) => {
		if (!row.props) refuse('unreadable-row');
		return {
			cpStart: base + row.start, cpEnd: base + row.end,
			cells: row.cells.map((c) => ({ cpStart: base + c.start, markCp: base + c.markCp })),
		};
	};
	const insert = (after: boolean, texts: readonly string[]) => editor.apply((src) => {
		const place = find(src);
		if (place.row.cells.some((c) => c.props?.vertMerge)) return new TableEditor(src, place.table).insertRow(place.row, after, texts);
		return insertRow(src, range(place), after, texts);
	});
	return Object.freeze({
		get cells() { return editor.read((src) => { const { row, base } = find(src); return Object.freeze(row.cells.map((c) => new CellHandle(editor, base + c.markCp))); }); },
		get props() { return editor.read((src) => find(src).row.props); },
		insertBefore(texts: readonly string[] = []) { insert(false, texts); },
		insertAfter(texts: readonly string[] = []) { insert(true, texts); },
		remove(options: DocTableRemovalOptions = {}) {
			editor.apply((src) => {
				const place = find(src), at = place.table.rows.indexOf(place.row), { cpStart, cpEnd } = range(place);
				return removeFromTable(src, place.table, [[cpStart, cpEnd]], options, Boolean(editor.recording), (s, table) => {
					const row = table.rows[at]!;
					if (row.cells.some((c) => c.rowSpan > 1)) return new TableEditor(s, table).deleteRow(row);
					return deleteRow(s, range({ row, table, base: s.ctx.extents[table.story].start }));
				});
			});
		},
		setFormat(change: DocRowFormatChange) {
			editor.apply((src) => {
				const place = find(src);
				if (!place.row.props) refuse('unreadable-row');
				return formatRow(src, place.base + place.row.markCp, change);
			});
		},
	});
}

function tableHandle(editor: DocEditor, src: EditSource, table: DocTable): DocEditableTable {
	const { revision } = editor;
	const start = src.ctx.extents[table.story].start;
	const marks = table.rows.map((r) => start + r.markCp);
	const find = (s: EditSource): DocTable => {
		const live = new Set(marks.map((m) => editor.followCharacter(m, revision)));
		const base = s.ctx.extents[table.story].start;
		return allTables(s.structure.tables).find((t) => t.story === table.story && t.rows.some((r) => live.has(base + r.markCp))) ?? refuse('stale-table');
	};
	const change = (run: (t: TableEditor) => EditOutcome) => editor.apply((s) => run(new TableEditor(s, find(s))));
	return Object.freeze({
		story: table.story,
		level: table.level,
		get rows() {
			return editor.read((s) => Object.freeze(find(s).rows.filter((r) => r.props).map((r) => rowHandle(editor, s.ctx.extents[table.story].start + r.markCp))));
		},
		get columnWidths() {
			return editor.read((s) => {
				const grid = gridBoundaries(find(s).rows);
				return Object.freeze(grid.slice(1).map((edge, i) => edge - grid[i]!));
			});
		},
		setColumnWidths(widths: readonly number[]) { change((t) => t.setColumnWidths(widths)); },
		insertColumn(index: number, options: DocNewColumnOptions = {}) { change((t) => t.insertColumn(index, options)); },
		deleteColumn(index: number, options: DocTableRemovalOptions = {}) {
			editor.apply((s) => removeFromTable(s, find(s), new TableEditor(s, find(s)).columnRanges(index), options, Boolean(editor.recording), (now, t) => new TableEditor(now, t).deleteColumn(index)));
		},
		get styleId() { return editor.read((s) => new TableEditor(s, find(s)).styleId); },
		get styleOptions() { return editor.read((s) => new TableEditor(s, find(s)).look); },
		setStyle(styleId: number) { change((t) => t.setStyle(styleId)); },
		applyStyle(options: DocApplyTableStyleOptions = {}) { change((t) => t.applyStyle(options)); },
		remove(options: DocTableRemovalOptions = {}) {
			editor.apply((s) => {
				const live = find(s), base = s.ctx.extents[live.story].start;
				return removeFromTable(s, live, [[base + live.start, base + live.end]], options, Boolean(editor.recording), (now, t) => new TableEditor(now, t).remove());
			});
		},
	});
}

const HEADER_STI = 31;
const FOOTER_STI = 32;

/** Slots of a section in the order they are stored. */
const HEADER_SLOTS: ReadonlyArray<readonly [DocHeaderFooterKind, DocHeaderFooterVariant]> = [
	['header', 'even'], ['header', 'default'], ['footer', 'even'], ['footer', 'default'], ['header', 'first'], ['footer', 'first'],
];

const headerAt = (src: EditSource, section: number, slot: number) => src.structure.headersFooters.find((h) =>
	h.section === section && h.kind === HEADER_SLOTS[slot]![0] && h.variant === HEADER_SLOTS[slot]![1]);

/** Follows a section by the mark that ends it. */
function sectionFinder(editor: DocEditor, section: DocSection): (src: EditSource) => number {
	const { revision } = editor;
	return (src) => {
		const mark = editor.followCharacter(section.end - 1, revision);
		const index = src.structure.sections.findIndex((s) => s.end - 1 === mark);
		return index < 0 ? refuse('stale-section') : index;
	};
}

function sectionHandle(editor: DocEditor, section: DocSection): DocEditableSection {
	const find = sectionFinder(editor, section);
	return Object.freeze({
		get index() { return editor.read(find); },
		get properties() { return editor.read((s) => s.structure.sections[find(s)]!); },
		get headersFooters() { return editor.read((s) => Object.freeze(headerHandles(editor, s.structure.sections[find(s)]!))); },
		setFormat(change: DocSectionFormatChange) { editor.apply((s) => formatSection(s, find(s), change)); },
		removeBreak(options: { readonly join?: boolean } = {}) { editor.apply((s) => deleteSectionBreak(s, find(s), options.join === true)); },
	});
}

const headerHandles = (editor: DocEditor, section: DocSection): DocEditableHeaderFooter[] => {
	const find = sectionFinder(editor, section);
	return HEADER_SLOTS.map(([kind, variant], slot) => new HeaderFooterHandle(editor, find, slot, kind, variant));
};

class HeaderFooterHandle extends ContainerHandle implements DocEditableHeaderFooter {
	readonly #section: (src: EditSource) => number;
	readonly #slot: number;
	constructor(editor: DocEditor, section: (src: EditSource) => number, slot: number, readonly kind: DocHeaderFooterKind, readonly variant: DocHeaderFooterVariant) {
		super(editor, (src) => {
			const h = headerAt(src, section(src), slot);
			const { start } = src.ctx.extents.headers;
			return h ? rangeExtent(h.range, true) : [start, start];
		});
		this.#section = section;
		this.#slot = slot;
	}
	#read<T>(read: (h: DocHeaderFooter | undefined) => T): T { return this.editor.read((src) => read(headerAt(src, this.#section(src), this.#slot))); }
	get section() { return this.editor.read(this.#section); }
	get inherited() { return this.#read((h) => h?.inherited ?? false); }
	get empty() { return this.#read((h) => !h || h.range.text === ''); }
	override get cpEnd() { return this.empty ? this.cpStart : super.cpEnd; }
	override get text() { return super.text; }
	override set text(value: string) {
		if (!this.empty) super.text = value;
		else if (value !== '') this.editor.apply((src) => {
			const add = (s: EditSource) => createHeader(s, 6 + 6 * this.#section(src) + this.#slot, this.kind === 'header' ? HEADER_STI : FOOTER_STI, value);
			return src.ctx.extents.headers.length ? add(src) : chain(src, [createHeaderStory, add]);
		});
	}
	override get paragraphs() { return this.empty ? Object.freeze([]) : super.paragraphs; }
}

/** Follows a note or comment by its reference mark. */
function noteFinder<K extends NoteKind>(editor: DocEditor, key: K, refCp: number) {
	const { revision } = editor;
	return (src: EditSource): EditSource['structure'][K][number] => {
		const at = editor.followCharacter(refCp, revision);
		return (src.structure[key] as readonly EditSource['structure'][K][number][]).find((n) => n.refCp === at) ?? refuse('stale-note');
	};
}

class NoteHandle extends ContainerHandle implements DocEditableNote {
	readonly #key: 'footnotes' | 'endnotes';
	readonly #find: (src: EditSource) => EditSource['structure']['footnotes'][number];
	constructor(editor: DocEditor, key: 'footnotes' | 'endnotes', refCp: number) {
		const find = noteFinder(editor, key, refCp);
		super(editor, (src) => rangeExtent(find(src).range, false));
		this.#key = key;
		this.#find = find;
	}
	get refCp() { return this.editor.read((src) => this.#find(src).refCp); }
	get autoNumbered() { return this.editor.read((src) => this.#find(src).autoNumbered); }
	get mark() { return this.editor.read((src) => customMark(src, this.#key, this.#find(src).index)); }
	set mark(value: string | undefined) { this.editor.apply((src) => setCustomMark(src, this.#key, this.#find(src).index, value)); }
	remove(): void {
		this.editor.apply((src) => removeNote(src, this.#key, this.#find(src).index));
	}
}

class CommentHandle extends ContainerHandle implements DocEditableComment {
	readonly #find: (src: EditSource) => EditSource['structure']['comments'][number];
	constructor(editor: DocEditor, refCp: number) {
		const find = noteFinder(editor, 'comments', refCp);
		super(editor, (src) => rangeExtent(find(src).range, false));
		this.#find = find;
	}
	#comment() { return this.editor.read(this.#find); }
	get refCp() { return this.#comment().refCp; }
	get author() { return this.#comment().author; }
	get initials() { return this.#comment().initials; }
	get scope() { return this.#comment().scope; }
	get date() { return this.#comment().date; }
	remove(): void {
		this.editor.apply((src) => removeNote(src, 'comments', this.#find(src).index));
	}
	get replies(): readonly DocEditableComment[] {
		return this.editor.read((src) => {
			const { index } = this.#find(src);
			return Object.freeze(src.structure.comments.filter((c) => c.parent === index).map((c) => new CommentHandle(this.editor, c.refCp)));
		});
	}
	reply(text: string, options: NewCommentOptions = {}): DocEditableComment {
		let index = 0;
		this.editor.apply((src) => {
			const added = addReply(src, this.#find(src).index, text, options);
			({ index } = added);
			return added.outcome;
		}, { comments: 1 });
		return docHandles.comments(this.editor)[index]!;
	}
}

class TextBoxHandle extends ContainerHandle implements DocEditableTextBox {
	readonly #find: (src: EditSource) => DocTextBox;
	constructor(editor: DocEditor, box: DocTextBox) {
		const find = textBoxFinder(editor, box);
		super(editor, (src) => rangeExtent(find(src).range, true));
		this.#find = find;
	}
	get shapeId() { return this.editor.read((src) => this.#find(src).shapeId); }
}

const fieldType = (instruction: string) => instruction.trim().split(/\s/u)[0]!.toUpperCase();

/** Follows a field by the mark that ends it. */
function fieldFinder(editor: DocEditor, field: DocField): (src: EditSource) => DocField {
	const { revision } = editor;
	return (src) => {
		const end = editor.followCharacter(field.cpEnd, revision);
		return src.fields.find((f) => f.cpEnd === end) ?? refuse('stale-field');
	};
}

function objectHandle(editor: DocEditor, object: DocOleObject): DocEditableObject {
	const { revision } = editor;
	const find = (src: EditSource): DocOleObject => {
		const cp = editor.followCharacter(object.cp, revision);
		return src.objects.oleObjects.find((o) => o.cp === cp) ?? refuse('stale-object');
	};
	return Object.freeze({
		get story() { return editor.read((src) => find(src).story); },
		get cp() { return editor.read((src) => find(src).cp); },
		get progId() { return editor.read((src) => find(src).progId); },
		get linked() { return editor.read((src) => find(src).linked); },
		get showAsIcon() { return editor.read((src) => find(src).showAsIcon); },
		get preview() { return editor.read((src) => find(src).preview); },
		get file() { return editor.read((src) => (find(src).linked ? undefined : readObjectFile(src.bytes, find(src).storageName))); },
		get chart() {
			return editor.read((src) => {
				const stream = graphStream(src.bytes, find(src));
				return stream && readGraph(stream);
			});
		},
		setChart(change: DocGraphChange) { editor.apply((src) => setGraph(src, find(src), change)); },
		get control() { return editor.read((src) => readDocControl(src.bytes, find(src))); },
		get controlName() { return editor.read((src) => controlName(src.bytes, find(src))); },
		get controlState() { return editor.read((src) => readControlState(src.bytes, find(src))); },
		setControlState(state: DocControlStreams, options: DocControlPreviewOptions = {}) { editor.apply((src) => writeControlState(src, find(src), state, options.preview)); },
		setControl(change: DocControlChange, options: DocControlPreviewOptions = {}) { editor.apply((src) => changeDocControl(src, find(src), change, options)); },
		replace(options: DocNewObjectOptions) { editor.apply((src) => replaceObject(src, find(src), options)); },
		setPreview(picture: Uint8Array | undefined, options: DocNewPictureOptions = {}) { editor.apply((src) => setPreview(src, find(src), picture, options)); },
		remove() { editor.apply((src) => removeObject(src, find(src))); },
	});
}

function formFieldHandle(editor: DocEditor, field: DocField): DocEditableFormField {
	const find = fieldFinder(editor, field);
	const form = (src: EditSource) => find(src).formField ?? refuse('stale-field');
	return Object.freeze({
		get story() { return editor.read((src) => find(src).story); },
		get type() { return editor.read((src) => form(src).type); },
		get name() { return editor.read((src) => form(src).name); },
		get details() { return editor.read(form); },
		get value() {
			return editor.read((src) => {
				const f = form(src);
				return f.type === 'text' ? find(src).result : f.type === 'checkbox' ? f.checked! : f.selected!;
			});
		},
		set value(value: string | boolean | number) {
			editor.apply((src) => {
				const f = find(src), { type } = form(src);
				if (type === 'text') return setFormText(src, f, value as string);
				return formatFormField(src, f, type === 'checkbox' ? { checked: value as boolean } : { selected: value as number });
			});
		},
		setFormat(change: DocFormFieldChange) { editor.apply((src) => formatFormField(src, find(src), change)); },
		remove() { editor.apply((src) => removeFormField(src, find(src))); },
	});
}

function fieldHandle(editor: DocEditor, field: DocField): DocEditableField {
	const find = fieldFinder(editor, field);
	return Object.freeze({
		get story() { return editor.read((src) => find(src).story); },
		get kind() { return editor.read((src) => find(src).kind); },
		get details() { return editor.read(find); },
		get instruction() { return editor.read((src) => find(src).instruction); },
		set instruction(value: string) {
			editor.apply((src) => {
				const f = find(src);
				if (typeof value !== 'string' || /[\r\n]/u.test(value)) refuse('invalid-text');
				if (fieldType(value) !== fieldType(f.instruction)) refuse('field-type');
				if (value === f.instruction) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
				if (f.formField) refuse('form-field');
				return replaceText(src, f.cpBegin + 1, f.cpSeparator ?? f.cpEnd, value);
			});
		},
		get result() { return editor.read((src) => find(src).result); },
		set result(value: string) {
			editor.apply((src) => {
				const f = find(src);
				if (f.cpSeparator === undefined) return refuse('field-without-result');
				if (value === f.result) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
				return replaceText(src, f.cpSeparator + 1, f.cpEnd, value);
			});
		},
		update(options: DocUpdateFieldOptions = {}) {
			return docHandles.updateFields(editor, options, (src) => find(src).cpBegin)[0]!;
		},
		unlink({ keepNested = false } = {}) { editor.apply((src) => (keepNested ? unlinkField : unlinkNestedFields)(src, find(src))); },
		remove({ removeAnchors = false } = {}) { editor.apply((src) => removeFieldWithMarks(src, find(src), removeAnchors)); },
	});
}

function bookmarkHandle(editor: DocEditor, initial: string): DocEditableBookmark {
	let name = initial;
	const find = (src: EditSource) => src.bookmarks.find((b) => b.name === name) ?? refuse('stale-bookmark');
	return Object.freeze({
		get name() { return editor.read((src) => find(src).name); },
		set name(value: string) {
			editor.apply((src) => (find(src).name === value ? { bytes: src.bytes, text: src.ctx.text, moves: [] } : renameBookmark(src, name, value)));
			name = value;
		},
		get story() { return editor.read((src) => find(src).story); },
		get cpStart() { return editor.read((src) => find(src).cpStart); },
		get cpEnd() { return editor.read((src) => find(src).cpEnd); },
		get text() { return editor.read((src) => src.ctx.text.slice(find(src).cpStart, find(src).cpEnd)); },
		set text(value: string) {
			editor.apply((src) => {
				const b = find(src);
				if (src.ctx.text.slice(b.cpStart, b.cpEnd) === value) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
				// The whole text is replaced, never a common part, so the bookmark ends after the new text.
				return replaceText(src, b.cpStart, b.cpEnd, value, b.cpStart === b.cpEnd ? { growBookmark: bookmarkIndex(src, name) } : {});
			});
		},
		remove() { editor.apply((src) => removeBookmark(src, find(src).name), { bookmarks: -1 }); },
	});
}

function tagHandle(editor: DocEditor, kind: TagKind, id: number): DocEditableTag {
	const find = (src: EditSource): number => {
		const at = tagIds(src.ctx, kind).indexOf(id);
		return at < 0 ? refuse('stale-tag') : at;
	};
	const get = <T>(read: (tag: DocTag, src: EditSource) => T): T => editor.read((src) => read(readTags(src.ctx, kind)[find(src)]!, src));
	const mark = kind === 'xml' ? 1 : 0;
	return Object.freeze({
		get namespace() { return get((t) => t.namespace); },
		get name() { return get((t) => t.name); },
		get attributes() { return get((t) => t.attributes); },
		get story() { return get((t) => t.story); },
		get cpStart() { return get((t) => t.cpStart); },
		get cpEnd() { return get((t) => t.cpEnd); },
		get level() { return get((t) => t.level); },
		get placeholder() { return get((t) => t.placeholder); },
		get text() { return get((t, src) => src.ctx.text.slice(t.cpStart + mark, t.cpEnd - mark)); },
		remove() { editor.apply((src) => (kind === 'xml' ? removeXmlTag : removeSmartTag)(src, find(src))); },
	});
}

function styleHandle(editor: DocEditor, istd: number): DocEditableStyle {
	const style = (): DocStyle => editor.read((src) => src.formatting.styles[istd] ?? refuse('unknown-style'));
	return Object.freeze({
		istd,
		get name() { return style().name; },
		get type() { return style().type; },
		get basedOn() { return style().basedOn; },
		get paragraph() { return Object.freeze({ ...style().paragraph }); },
		get character() { return Object.freeze({ ...style().character }); },
		get table() { return editor.read((src) => (style().type === 'table' ? readTableStyle(style(), { remaining: src.ctx.limits.maxSprms }) : undefined)); },
		setFormat(change: StyleChange) { editor.apply((src) => formatStyle(src, istd, change)); },
	});
}

/** Follows a text box by the mark that ends its text. */
function textBoxFinder(editor: DocEditor, box: DocTextBox): (src: EditSource) => DocTextBox {
	const { revision } = editor;
	return (src) => {
		const mark = editor.followCharacter(box.range.cpEnd - 1, revision);
		return src.structure.textboxes.find((t) => t.range.cpEnd - 1 === mark) ?? refuse('stale-text-box');
	};
}

/** The text a shape shows; linked boxes share one. */
function shapeText(editor: DocEditor, src: EditSource, look: DocShapeLook): TextBoxHandle | undefined {
	if (look.textboxId === undefined) return undefined;
	const id = look.textboxId & ~0xffff;
	const first = [...allShapes(src.objects.floatingShapes)].find((s) => s.textboxId === id);
	const box = src.structure.textboxes.find((t) => t.shapeId === (first ?? look).spid);
	return box && new TextBoxHandle(editor, box);
}

function* allShapes(shapes: readonly DocShapeLook[]): Generator<DocShapeLook> {
	for (const shape of shapes) {
		yield shape;
		yield* allShapes(shape.members);
	}
}

/** `outer` finds the anchored shape, `find` the shape itself, which may be a member of it. */
function shapeActions(editor: DocEditor, outer: (src: EditSource) => DocFloatingShape, find: (src: EditSource) => DocShapeLook): Omit<DocShapeActions, 'members'> {
	return {
		addMember(options: DocNewMemberOptions) {
			editor.apply((s) => addMember(s, outer(s).cp, outer(s).spid, find(s).spid, options));
			return memberHandle(editor, outer, editor.read((s) => find(s).members.at(-1)!.spid));
		},
		linkTo(next: DocEditableShape | DocEditableShapeMember) {
			const { spid } = next.details;
			editor.apply((s) => linkTextBoxes(s, outer(s).cp, find(s).spid, spid));
		},
		unlink() { editor.apply((s) => linkTextBoxes(s, outer(s).cp, find(s).spid, undefined)); },
	};
}

const memberHandles = (editor: DocEditor, outer: (src: EditSource) => DocFloatingShape, find: (src: EditSource) => DocShapeLook): readonly DocEditableShapeMember[] =>
	editor.read((s) => Object.freeze(find(s).members.map((m) => memberHandle(editor, outer, m.spid))));

function memberHandle(editor: DocEditor, outer: (src: EditSource) => DocFloatingShape, spid: number): DocEditableShapeMember {
	const find = (src: EditSource): DocShapeMember => {
		const queue = [...outer(src).members];
		for (const m of queue) {
			if (m.spid === spid) return m;
			queue.push(...m.members);
		}
		return refuse('stale-shape');
	};
	return Object.freeze({
		get details() { return editor.read(find); },
		get textBox() { return editor.read((s) => shapeText(editor, s, find(s))); },
		get members() { return memberHandles(editor, outer, find); },
		...shapeActions(editor, outer, find),
		setFormat(change: DocShapeFormatChange) { editor.apply((s) => formatMember(s, outer(s).cp, outer(s).spid, find(s).spid, change)); },
		replacePicture(bytes: Uint8Array) { editor.apply((s) => replaceMemberPicture(s, outer(s).cp, outer(s).spid, find(s).spid, bytes)); },
		remove() { editor.apply((s) => removeMember(s, outer(s).cp, outer(s).spid, find(s).spid)); },
	});
}

function shapeHandle(editor: DocEditor, shape: DocFloatingShape): DocEditableShape {
	const { revision } = editor;
	const find = (src: EditSource): DocFloatingShape => {
		const cp = editor.followCharacter(shape.cp, revision);
		return src.objects.floatingShapes.find((s) => s.cp === cp && s.spid === shape.spid) ?? refuse('stale-shape');
	};
	return Object.freeze({
		get details() { return editor.read(find); },
		get textBox() { return editor.read((s) => shapeText(editor, s, find(s))); },
		get members() { return memberHandles(editor, find, find); },
		...shapeActions(editor, find, find),
		ungroup() {
			const spids = editor.read((s) => find(s).members.map((m) => m.spid));
			editor.apply((s) => ungroupShape(s, find(s).cp, shape.spid));
			return editor.read((s) => Object.freeze(s.objects.floatingShapes.filter((f) => spids.includes(f.spid)).map((f) => shapeHandle(editor, f))));
		},
		setFormat(change: DocShapeFormatChange) { editor.apply((s) => formatShape(s, find(s).cp, shape.spid, change)); },
		replacePicture(bytes: Uint8Array) { editor.apply((s) => replaceFloatingPicture(s, find(s).cp, shape.spid, bytes)); },
		remove() { editor.apply((s) => removeShapeWithField(s, find(s).cp, shape.spid)); },
	});
}

function pictureHandle(editor: DocEditor, picture: DocInlinePicture): DocEditablePicture {
	const { revision } = editor;
	const find = (src: EditSource): DocInlinePicture => {
		const cp = editor.followCharacter(picture.cp, revision);
		return src.objects.inlinePictures.find((p) => p.cp === cp) ?? refuse('stale-picture');
	};
	return Object.freeze({
		get details() { return editor.read(find); },
		get widthTwips() { return editor.read((s) => find(s).widthTwips); },
		get heightTwips() { return editor.read((s) => find(s).heightTwips); },
		get alt() { return editor.read((s) => find(s).alt ?? ''); },
		set alt(value: string) { editor.apply((s) => setPictureAlt(s, find(s), value)); },
		resize(size: { widthTwips?: number; heightTwips?: number }) { editor.apply((s) => resizePicture(s, find(s), size)); },
		replace(bytes: Uint8Array, options: DocNewPictureOptions = {}) { editor.apply((s) => replacePicture(s, find(s), bytes, options)); },
		remove() {
			editor.apply((s) => {
				const { cp } = find(s);
				return { ...replaceText(s, cp, cp + 1, ''), items: { pictures: -1 } };
			});
		},
	});
}

/** Collections of handles for `DocDocument`. */
/** An AutoText entry of a template. */
export interface DocEditableAutoText {
	/** Up to 32 characters, unlike the name of any other entry. */
	name: string;
	readonly type: DocAutoTextType;
	readonly style: string | undefined;
	/** The text, with a line break for every paragraph mark. */
	text: string;
	/** Where the text is in the document that `editAutoText` hands out. */
	readonly cpStart: number;
	readonly cpEnd: number;
	remove(): void;
}

function autoTextHandle(editor: DocEditor, entry: DocAutoText): DocEditableAutoText {
	let { name } = entry;
	const at = (all: readonly DocAutoText[]) => {
		const i = all.findIndex((e) => e.name === name && e.type === entry.type);
		return i < 0 ? refuse('stale-autotext') : i;
	};
	const now = () => editor.read((src) => { const all = autoTextOf(src); return all[at(all)]!; });
	const edit = (run: (bytes: Uint8Array, index: number) => Uint8Array) =>
		editor.apply((src) => { const index = at(autoTextOf(src)); return editEntries(src, (bytes) => run(bytes, index)); }, {}, true);
	return Object.freeze({
		get name() { return now().name; },
		set name(value: string) { edit((bytes, i) => renameEntry(bytes, i, value)); name = value; },
		type: entry.type,
		get style() { return now().style; },
		get text() { return now().text; },
		set text(value: string) { edit((bytes, i) => setEntryText(bytes, i, value)); },
		get cpStart() { return now().cpStart; },
		get cpEnd() { return now().cpEnd; },
		remove() { edit(removeEntry); },
	});
}

/** Follows a change by its first character. */
function revisionHandle(editor: DocEditor, r: DocRevision): DocEditableRevision {
	let { revision } = editor;
	let at = r.cpStart;
	const find = (src: EditSource): DocRevision => {
		const cp = editor.followCharacter(at, revision);
		const now = cp === undefined ? undefined : listRevisions(src).find((x) => x.type === r.type && x.numbering === r.numbering && x.cpStart <= cp && x.cpEnd > cp);
		if (!now) return refuse('stale-revision');
		at = cp!;
		({ revision } = editor);
		return now;
	};
	return Object.freeze({
		...r,
		get cpStart() { return editor.read((src) => find(src).cpStart); },
		get cpEnd() { return editor.read((src) => find(src).cpEnd); },
		get text() { return editor.read((src) => { const x = find(src); return src.ctx.text.slice(x.cpStart, x.cpEnd); }); },
		accept() { editor.apply((src) => settleRevision(src, find(src), true), {}, true); },
		reject() { editor.apply((src) => settleRevision(src, find(src), false), {}, true); },
	});
}

export const docHandles = {
	compact(e: DocEditor, options?: DocCompactOptions): readonly DocCompactLoss[] {
		let losses: readonly DocCompactLoss[] = [];
		e.apply((src) => {
			const done = compactDocument(src, options);
			({ losses } = done);
			return done;
		}, {}, true);
		return losses;
	},
	updateFields(e: DocEditor, options: DocUpdateFieldOptions, only?: (src: EditSource) => number): readonly DocFieldUpdate[] {
		let updates: readonly DocFieldUpdate[] = [];
		e.apply((src) => {
			const done = updateFields(src, options, only?.(src));
			({ updates } = done);
			return done.outcome;
		}, {}, true); // results are worked out again at any time, so they are not tracked
		return Object.freeze(updates);
	},
	variables: (e: DocEditor): readonly DocVariable[] => e.read((src) => Object.freeze(readVariables(src))),
	setVariable(e: DocEditor, name: string, value: string | undefined): void { e.apply((src) => setVariable(src, name, value)); },
	autoText: (e: DocEditor): readonly DocEditableAutoText[] => e.read((src) => Object.freeze(autoTextOf(src).map((x) => autoTextHandle(e, x)))),
	addAutoText(e: DocEditor, name: string, options: DocNewAutoTextOptions): DocEditableAutoText {
		e.apply((src) => editEntries(src, (bytes) => addEntry(bytes, name, options)), {}, true);
		return docHandles.autoText(e).at(-1)!;
	},
	editAutoText(e: DocEditor, edit: (bytes: Uint8Array) => Uint8Array): void {
		e.apply((src) => (hasAutoText(src) ? editEntries(src, edit) : refuse('no-autotext')), {}, true);
	},
	isTemplate: (e: DocEditor): boolean => e.read(isTemplate),
	setTemplate(e: DocEditor, value: boolean): void { e.apply((src) => setTemplate(src, value), {}, true); },
	revisions: (e: DocEditor): readonly DocEditableRevision[] => e.read((src) => Object.freeze(listRevisions(src).map((r) => revisionHandle(e, r)))),
	settleRevisions(e: DocEditor, accept: boolean): void { e.apply((src) => settleRevisions(src, accept), {}, true); },
	tracksChanges: (e: DocEditor): boolean => e.read(tracksChanges),
	setTracksChanges(e: DocEditor, value: boolean): void { e.apply((src) => setTracksChanges(src, value), {}, true); },
	stories: (e: DocEditor): readonly DocEditableContainer[] => e.read((src) => Object.freeze(
		STORY_ORDER.filter((id) => src.ctx.extents[id].length > 0).map((id) => new ContainerHandle(e, (s) => {
			const x = s.ctx.extents[id];
			// Only the main story has no extra paragraph after its content.
			return [x.start, x.start + x.length - (id === 'main' || x.length < 2 ? 1 : 2)];
		})))),
	tables: (e: DocEditor): readonly DocEditableTable[] => e.read((src) => Object.freeze(src.structure.tables.map((t) => tableHandle(e, src, t)))),
	headersFooters: (e: DocEditor): readonly DocEditableHeaderFooter[] => e.read((src) => Object.freeze(
		src.structure.sections.flatMap((s) => headerHandles(e, s)))),
	notes: (e: DocEditor, key: 'footnotes' | 'endnotes'): readonly DocEditableNote[] => e.read((src) => Object.freeze(
		src.structure[key].map((n) => new NoteHandle(e, key, n.refCp)))),
	comments: (e: DocEditor): readonly DocEditableComment[] => e.read((src) => Object.freeze(src.structure.comments.map((n) => new CommentHandle(e, n.refCp)))),
	textBoxes: (e: DocEditor): readonly DocEditableTextBox[] => e.read((src) => Object.freeze(src.structure.textboxes.filter((t) => !t.free).map((t) => new TextBoxHandle(e, t)))),
	fields: (e: DocEditor): readonly DocEditableField[] => e.read((src) => Object.freeze(src.fields.map((f) => fieldHandle(e, f)))),
	formFields: (e: DocEditor): readonly DocEditableFormField[] => e.read((src) => Object.freeze(src.fields.filter((f) => f.formField).map((f) => formFieldHandle(e, f)))),
	addFormField(e: DocEditor, at: number, options: DocNewFormFieldOptions): DocEditableFormField {
		e.apply((src) => insertFormField(src, at, options));
		return e.read((src) => formFieldHandle(e, src.fields.find((f) => f.cpBegin === at) ?? refuse('stale-field')));
	},
	objects: (e: DocEditor): readonly DocEditableObject[] => e.read((src) => Object.freeze(src.objects.oleObjects.map((o) => objectHandle(e, o)))),
	addObject(e: DocEditor, at: number, options: DocNewObjectOptions): DocEditableObject {
		e.apply((src) => insertObject(src, at, options));
		return e.read((src) => objectHandle(e, src.objects.oleObjects.find((o) => o.cp > at) ?? refuse('stale-object')));
	},
	addControl(e: DocEditor, at: number, options: DocNewControlOptions | DocOtherControlOptions): DocEditableObject {
		e.apply((src) => ('classId' in options ? insertOtherControl(src, at, options) : insertControl(src, at, options)));
		return e.read((src) => objectHandle(e, src.objects.oleObjects.find((o) => o.cp > at) ?? refuse('stale-object')));
	},
	addGraph(e: DocEditor, at: number, options: DocNewGraphOptions): DocEditableObject {
		e.apply((src) => insertGraph(src, at, options));
		return e.read((src) => objectHandle(e, src.objects.oleObjects.find((o) => o.cp > at) ?? refuse('stale-object')));
	},
	formsOnly: (e: DocEditor): boolean => e.read(formsOnly),
	setFormsOnly(e: DocEditor, value: boolean): void { e.apply((src) => setFormsOnly(src, value)); },
	bookmarks: (e: DocEditor): readonly DocEditableBookmark[] => e.read((src) => Object.freeze(src.bookmarks.map((b) => bookmarkHandle(e, b.name)))),
	styles: (e: DocEditor): readonly DocEditableStyle[] => e.read((src) => Object.freeze(src.formatting.styles.flatMap((s) => (s ? [styleHandle(e, s.istd)] : [])))),
	addBuiltInStyles(e: DocEditor, all: boolean): void { e.apply((src) => addBuiltInStyles(src, all)); },
	addStyle(e: DocEditor, options: DocNewStyleOptions): DocEditableStyle {
		let istd = 0;
		e.apply((src) => {
			const added = addStyle(src, options);
			({ istd } = added);
			return added.outcome;
		});
		return styleHandle(e, istd);
	},
	sections: (e: DocEditor): readonly DocEditableSection[] => e.read((src) => Object.freeze(src.structure.sections.map((s) => sectionHandle(e, s)))),
	/** End the section around `at` there; returns the section after the break. */
	addSectionBreak(e: DocEditor, at: number, change: DocSectionFormatChange): DocEditableSection {
		let index = 0;
		e.apply((src) => {
			index = src.structure.sections.findIndex((s) => at < s.end) + 1;
			return chain(src, [(s) => insertSectionBreak(s, at), ...(Object.keys(change).length ? [(s: EditSource) => formatSection(s, index, change)] : [])]);
		});
		return docHandles.sections(e)[index]!;
	},
	listInstances: (e: DocEditor): readonly DocEditableListInstance[] => e.read((src) => Object.freeze(src.formatting.lists.overrides.map(({ ilfo }) => Object.freeze({
		ilfo,
		get list() { return e.read((s) => s.formatting.lists.overrides[ilfo - 1]!.definitionIndex); },
		get overrides() { return e.read((s) => s.formatting.lists.overrides[ilfo - 1]!.levels); },
		overrideLevel(level: number, change: DocListLevelFormatChange | null) { e.apply((s) => overrideListLevel(s, ilfo, level, change)); },
	})))),
	addList(e: DocEditor, options?: DocNewListOptions): DocEditableListInstance {
		e.apply((src) => addList(src, options));
		return docHandles.listInstances(e).at(-1)!;
	},
	addListInstance(e: DocEditor, list: number): DocEditableListInstance {
		e.apply((src) => addListInstance(src, list));
		return docHandles.listInstances(e).at(-1)!;
	},
	lists: (e: DocEditor): readonly DocEditableList[] => e.read((src) => Object.freeze(src.formatting.lists.definitions.map((list, index) => Object.freeze({
		index,
		lsid: list.lsid,
		levels: Object.freeze(list.levels.map(({ level }) => Object.freeze({
			level,
			get properties() { return e.read((s) => s.formatting.lists.definitions[index]!.levels[level]!); },
			setFormat(change: DocListLevelFormatChange) { e.apply((s) => formatListLevel(s, index, level, change)); },
		}))),
	})))),
	facingPages: (e: DocEditor): boolean => e.read((src) => src.structure.facingPages),
	setFacingPages(e: DocEditor, value: boolean): void { e.apply((src) => setFacingPages(src, value)); },
	insertTable(e: DocEditor, find: (src: EditSource) => DocFormatParagraph, options: DocNewTableOptions, after: boolean): DocEditableTable {
		let at = 0;
		e.apply((src) => {
			const p = find(src);
			const placed = after ? insertTableAfter(src, p, options) : { at: p.cpStart, outcome: insertTable(src, p, options) };
			({ at } = placed);
			return placed.outcome;
		});
		return e.read((src) => {
			const level = (t: DocTable) => src.ctx.extents[t.story].start + t.start === at;
			const nested = allTables(src.structure.tables).filter(level);
			return tableHandle(e, src, nested.at(-1) ?? refuse('stale-table'));
		});
	},
	pictures: (e: DocEditor): readonly DocEditablePicture[] => e.read((src) => Object.freeze(src.objects.inlinePictures.map((p) => pictureHandle(e, p)))),
	addPicture(e: DocEditor, at: number, bytes: Uint8Array, options: DocNewPictureOptions): DocEditablePicture {
		e.apply((src) => insertPicture(src, at, bytes, options));
		return e.read((src) => pictureHandle(e, src.objects.inlinePictures.find((p) => p.cp === at) ?? refuse('stale-picture')));
	},
	shapes: (e: DocEditor): readonly DocEditableShape[] => e.read((src) => Object.freeze(src.objects.floatingShapes.map((s) => shapeHandle(e, s)))),
	addShape(e: DocEditor, at: number, edit: (src: EditSource) => EditOutcome): DocEditableShape {
		e.apply(edit);
		return e.read((src) => shapeHandle(e, src.objects.floatingShapes.find((s) => s.cp === at) ?? refuse('stale-shape')));
	},
	/** Group shapes; the group is anchored where the first one was. */
	groupShapes(e: DocEditor, shapes: readonly DocEditableShape[], name: string | undefined): DocEditableShape {
		const found = shapes.map(({ details }) => ({ cp: details.cp, spid: details.spid }));
		e.apply((src) => groupShapes(src, found, name));
		return e.read((src) => shapeHandle(e, src.objects.floatingShapes.find((s) => s.members.some((m) => m.spid === found[0]!.spid)) ?? refuse('stale-shape')));
	},
	/** Add a field and return its handle; `edit` puts its begin mark at `at`. */
	addField(e: DocEditor, at: number, edit: (src: EditSource) => EditOutcome): DocEditableField {
		e.apply(edit);
		return e.read((src) => fieldHandle(e, src.fields.find((f) => f.cpBegin === at) ?? refuse('stale-field')));
	},
	addNote(e: DocEditor, kind: 'footnotes' | 'endnotes', at: number, text: string, mark?: string): DocEditableNote {
		let index = 0;
		e.apply((src) => {
			const added = addNote(src, kind, at, text, mark);
			index = added.index;
			return added.outcome;
		}, { [kind]: 1 });
		return docHandles.notes(e, kind)[index]!;
	},
	addComment(e: DocEditor, start: number, end: number, text: string, options: NewCommentOptions): DocEditableComment {
		let index = 0;
		e.apply((src) => {
			const added = addComment(src, start, end, text, options);
			index = added.index;
			return added.outcome;
		}, { comments: 1 });
		return docHandles.comments(e)[index]!;
	},
	tags: (e: DocEditor, kind: TagKind): readonly DocEditableTag[] => e.read((src) => Object.freeze(tagIds(src.ctx, kind).map((id) => tagHandle(e, kind, id)))),
	addTag(e: DocEditor, kind: TagKind, start: number, end: number, tag: DocNewXmlTag): DocEditableTag {
		const before = new Set(e.read((src) => tagIds(src.ctx, kind)));
		e.apply((src) => (kind === 'xml' ? addXmlTag : addSmartTag)(src, start, end, tag));
		return tagHandle(e, kind, e.read((src) => tagIds(src.ctx, kind).find((id) => !before.has(id)) ?? refuse('stale-tag')));
	},
	addBookmark(e: DocEditor, name: string, start: number, end: number): DocEditableBookmark {
		e.apply((src) => addBookmark(src, name, start, end), { bookmarks: 1 });
		return bookmarkHandle(e, name);
	},
};
