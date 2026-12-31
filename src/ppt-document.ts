/** Active binary PPT text, shape, slide, notes, master and picture models backed
 * by preserving stream edits. An edit that fits an existing fixed slot patches
 * those bytes; every other edit writes the changed persist objects as the
 * format's own incremental save. */
import type { VbaDocument } from './vba-document.js';
import { followControls, settleProject } from './ppt/edit/vba.js';
import { pptVba } from './vba-store-ppt.js';
import { Ole2DocumentBase, UnsupportedOle2EditError } from './ole2-document-base.js';
import { editPptSlideText, type PptTextAtom } from './legacy-ppt-text.js';
import type { PptShapeRecord, PptShapeBounds } from './legacy-ppt-shape-reader.js';
import { editPptShapeBounds } from './legacy-ppt-shape-edit.js';
import { editPptNotesText, type PptSlideNotes, type PptNoteTextAtom } from './legacy-ppt-notes.js';
import { readPptCharacterRuns, readPptStyleRuns, editPptCharacterFontSize, type PptTextRunRecord, type PptCharacterRunRecord } from './legacy-ppt-text-style.js';
import { PptParseError } from './legacy-ppt-record-stream.js';
import { readFonts } from './ppt/edit/fonts.js';
import { readTextStyle, writeTextStyle, type PptMasterLevelStyle, type PptMasterTextKind } from './ppt/edit/master-styles.js';
import { listMasters, readModel, readSheet, type PptMasterKind, type PptModel, type SheetRecord, type TextRecord } from './ppt/edit/model.js';
import { LIST_MASTERS, listEntries } from './ppt/edit/outline.js';
import { PptPackage, type PptBaseline } from './ppt/edit/persist-package.js';
import { addStoredPicture, dropUnusedPictures, metafileSize, packPictures, pictureEntries, pictureReferences, readPicture, replaceStoredPicture, type PptPictureFormat } from './ppt/edit/pictures.js';
import { encodeNode } from './ppt/edit/record-node.js';
import { EditSession } from './ppt/edit/session.js';
import { setBlip } from './ppt/edit/fill-effects.js';
import { shapeLineage } from './ppt/edit/shape-lineage.js';
import { readFillXml, readLineXml } from './ppt/ooxml/drawing-xml.js';
import { ungroupCopy } from './ppt/ooxml/group-copy.js';
import { readSmartArt, writeNodeText } from './ppt/ooxml/smart-art.js';
import { readDefinition, writeLook } from './ppt/ooxml/smart-art-look.js';
import { editNodes } from './ppt/ooxml/smart-art-nodes.js';
import { textFits } from './ppt/render/diagram-picture.js';
import { readTheme, type Theme } from './ppt/render/theme.js';
import { PptSmartArt, type PptSmartArtContent, type PptSmartArtDefinitionName } from './ppt/smart-art-model.js';
import { smartArtColors, smartArtLayouts, smartArtStyles } from './ppt/ooxml/smart-art-catalog.js';
import { addSmartArt } from './ppt/ooxml/smart-art-insert.js';
import { layOut } from './ppt/ooxml/smart-art-layout.js';
import { copyOf, describeCopy, guarded, type PptOoxmlCopy, type ShapeCopy } from './ppt/ooxml/shape-copy.js';
import { editCopy, heldText, linkOwners, standIn, themeLines } from './ppt/ooxml/stand-in.js';
import { copyFill, roundFill } from './ppt/ooxml/copy-writer.js';
import { presetGeometry, presetOf, readPreset } from './ppt/ooxml/geometry-xml.js';
import { syncCopies } from './ppt/ooxml/sync.js';
import { redrawStandIns, type PptFallbackPicture } from './ppt/ooxml/redraw.js';
import { syncTimings } from './ppt/ooxml/timing-copy.js';
import { readShapeLink, readTextLinks, releaseLinks, writeShapeLink, writeTextLink, type PptLink, type PptLinkChange, type PptLinkTrigger, type PptTextLink } from './ppt/edit/links.js';
import { readHeaderFooter, writeHeaderFooter, type PptHeaderFooter, type PptHeaderFooterChange } from './ppt/edit/header-footer.js';
import { addTable, borderOf, cellShapeId, editTable, isTable, keepTable, readTable } from './ppt/edit/tables.js';
import { PptTable } from './ppt/table-model.js';
import { addAnimation, clearAnimations, moveAnimation, moveTextTargets, readAnimations, removeAnimation, retimeAnimation, type PptAnimation, type PptAnimationOptions, type PptAnimationTiming } from './ppt/edit/animations.js';
import { isHidden, readTransition, setHidden, transitionSound, writeTransition, type PptTransition, type PptTransitionChange, type PptTransitionSound } from './ppt/edit/transitions.js';
import { addMedia, isMediaKind, readPlayback, writePlayback } from './ppt/edit/media.js';
import { addFormControl, addOtherControl, editFormControl, readControlState, readFormControl, writeControlState, addObject, describeObject, kindOf, objectOf, readObjectFile, replaceObjectFile, setObjectPath, unusedStorages } from './ppt/edit/objects.js';
import { drawControl } from './ppt/edit/form-controls.js';
import { PptObject, type PptControlChange, type PptControlStreams, type PptControlType, type PptPlaybackChange } from './ppt/object-model.js';
import { PptChart, type PptChartInput } from './ppt/chart-model.js';
import { buildChart, chartProgram, drawChart, openChart, storeChart } from './ppt/edit/charts.js';
import { propertyChain, readFill, readLine, writeFill, writeLine, type PptFillChange, type PptFillFormat, type PptLineChange, type PptLineFormat } from './ppt/edit/shape-format.js';
import { getComplexProp, getProp, getTextProp, hasMirror, PROP, removeMirror, setProps, setTextProp } from './ppt/edit/shape-props.js';
import { deleteShape } from './ppt/edit/shape-structure.js';
import { groupShapes, restack, stackIndex, ungroupShape } from './ppt/edit/shape-arrange.js';
import { addConnector, addFreeform, sitePositions, addPicture, addPreset, addTextBox, adjustmentProps, changePreset, isPreset, presetNumber, readAdjustments, checkCrop, readCrop, writeCrop, type PptConnectorEnd, type PptConnectorKind, type PptCrop } from './ppt/edit/shape-insert.js';
import { isFreeform, readPath, writePath, type PptOutlineCommand, type PptPathCommand } from './ppt/edit/geometry.js';
import { addWordArt, readWordArt, writeWordArt, type PptWordArt, type PptWordArtChange } from './ppt/edit/word-art.js';
import { presetName, presetType } from './ppt/edit/shape-presets.js';
import { anchorForFrame, findShape, fspOf, ownFrame, shapeIdOf, storedFrame, FSP, placementOf, rotationOf, setRotation, setShapeFlags, shapeFlags, writeAnchor, type FoundShape } from './ppt/edit/shape-tree.js';
import { readLayout, type PptSlideLayout } from './ppt/edit/slide-layouts.js';
import { deleteMaster, duplicateMaster, followMaster } from './ppt/edit/masters.js';
import { readNamedShows, writeNamedShow } from './ppt/edit/named-shows.js';
import { addComment, editComment, readComments, type PptComment, type PptCommentOptions } from './ppt/edit/comments.js';
import { addSlide, createNotes, deleteSlide, duplicateSlide, masterIdOf, moveSlide, readSlideSize, setSlideSize, slideAtom } from './ppt/edit/slide-structure.js';
import { addTextBody, formatCharacters, formatParagraphs, locateText, shapeTextRef, sheetScheme, TEXT_MIRROR, TextFormats, type CharacterFormats, type ParagraphRecord, type TextRef, type TextTarget } from './ppt/edit/text-access.js';
import { PptEditRefusal, checkText, refuse, type PptField, type PptTextField, type TextBody, type TextReplaceOptions } from './ppt/edit/text-body.js';
import type { PptCharacterChange, PptCharacterFormat, PptParagraphChange, PptParagraphFormat } from './ppt/edit/text-format.js';

export type { PptAlignment, PptBulletChange, PptBulletFormat, PptCharacterChange, PptCharacterFormat, PptColor, PptParagraphChange, PptParagraphFormat, PptSpacing } from './ppt/edit/text-format.js';
export type { PptArrowhead, PptArrowSize, PptFillChange, PptFillFormat, PptFillType, PptLineChange, PptLineDash, PptLineEnd, PptLineEndChange, PptLineFormat } from './ppt/edit/shape-format.js';
export type { PptGradient, PptGradientChange, PptGradientShape, PptGradientStop, PptPatternName } from './ppt/edit/fill-effects.js';
export type { PptConnectorEnd, PptConnectorKind, PptCrop } from './ppt/edit/shape-insert.js';
/** Names accepted by `slide.addShape`. */
export { presetNames as pptPresetShapes } from './ppt/edit/shape-presets.js';
export { pptSlideLayouts, type PptSlideLayout } from './ppt/edit/slide-layouts.js';
export type { PptComment, PptCommentOptions } from './ppt/edit/comments.js';
export type { PptOutlineCommand, PptPathArc, PptPathCommand } from './ppt/edit/geometry.js';
export { pptWordArtStyles, type PptWordArt, type PptWordArtAlignment, type PptWordArtChange } from './ppt/edit/word-art.js';
export type { PptLink, PptLinkChange, PptLinkTarget, PptLinkTrigger, PptShowAction, PptTextLink } from './ppt/edit/links.js';
export type { PptField, PptFieldKind, PptTextField } from './ppt/edit/text-body.js';
export type { PptHeaderFooter, PptHeaderFooterChange } from './ppt/edit/header-footer.js';
export { PptSmartArt, type PptSmartArtContent, type PptSmartArtDefinitionName, type PptSmartArtNode, type PptSmartArtNodeInput, type PptSmartArtPlace } from './ppt/smart-art-model.js';
export { PptTable, PptTableCell, type PptTableSide } from './ppt/table-model.js';
export { pptAnimationEffects } from './ppt/edit/animations.js';
export type { PptAnimation, PptAnimationOptions, PptAnimationTiming, PptAnimationTrigger, PptEffect, PptEffectClass, PptEffectDirection, PptEmphasisEffect, PptMotionEffect, PptMotionPathEffect } from './ppt/edit/animations.js';
export type { PptTransition, PptTransitionChange, PptTransitionDirection, PptTransitionEffect, PptTransitionSound } from './ppt/edit/transitions.js';
export { PptChart, type PptChartData, type PptChartEditOptions, type PptChartInput } from './ppt/chart-model.js';
export { pptControlTypes } from './ppt/edit/form-controls.js';
export { PptObject, type PptControl, type PptControlChange, type PptControlFont, type PptControlPictureAlign, type PptControlPicturePosition, type PptControlPictureSizeMode, type PptControlState, type PptControlStreams, type PptControlTextAlign, type PptControlType, type PptMediaStart, type PptObjectFile, type PptObjectKind, type PptObjectReplaceOptions, type PptPlayback, type PptPlaybackChange } from './ppt/object-model.js';
export type { PptOoxmlCopy, PptOoxmlKind } from './ppt/ooxml/shape-copy.js';
export type { PptMasterKind } from './ppt/edit/model.js';
export type { PptMasterLevelStyle, PptMasterTextKind } from './ppt/edit/master-styles.js';
export type { PptPictureFormat } from './ppt/edit/pictures.js';
export type { PptShapeBounds } from './legacy-ppt-shape-reader.js';

/** What to do when an edited shape also has an OOXML copy (metroBlob) that newer
 * PowerPoint versions prefer: refuse the edit, make it in both copies, or drop the
 * OOXML copy of the shape. 'update' still refuses what a copy cannot follow. */
export type PptOoxmlMirrorPolicy = 'refuse' | 'update' | 'discard';
export interface PptDocumentOptions {
	readonly ooxmlMirror?: PptOoxmlMirrorPolicy;
	/** With 'update': draws the picture of a shape that this package cannot draw itself. */
	readonly fallbackPicture?: PptFallbackPicture;
}
export type { PptFallbackPicture, PptFallbackRequest } from './ppt/ooxml/redraw.js';
export interface PptReplaceTextOptions {
	/** Allow removing fields, hyperlinks and bookmarks inside the replaced range. */
	readonly removeAnchors?: boolean;
}

const PPT_CAPABILITIES = Object.freeze({
	read: Object.freeze(['active-slide-ids', 'active-outline-and-inline-text', 'text-encoding', 'direct-character-run-spans-and-font-size', 'direct-and-effective-character-formatting', 'direct-and-effective-paragraph-formatting', 'active-shape-ids-and-flags', 'primitive-shape-kind', 'explicit-anchor-geometry', 'absolute-group-geometry', 'fill-and-line-formatting', 'hyperlinks-and-actions', 'text-fields', 'slide-header-and-footer', 'tables', 'transitions', 'animations', 'embedded-objects-and-media', 'form-controls', 'charts', 'freeforms', 'word-art', 'custom-shows', 'comments', 'inline-and-outline-shape-text', 'active-notes-identities-and-inline-text', 'masters', 'pictures', 'fonts', 'opaque-streams']),
	write: Object.freeze(['existing-text-fixed-utf16-length', 'existing-literal-inline-text-box-font-size', 'unmirrored-top-level-small-anchor-bounds', 'existing-notes-body-fixed-utf16-length', 'variable-length-text', 'character-formatting', 'paragraph-formatting', 'shape-geometry', 'fill-and-line-formatting', 'shape-deletion', 'text-box-creation', 'preset-shape-line-and-connector-creation', 'picture-insertion-and-crop', 'gradient-pattern-and-picture-fills', 'grouping-and-z-order', 'hyperlinks-and-actions', 'text-fields', 'slide-header-and-footer', 'tables', 'transitions', 'animations', 'embedded-objects-and-media', 'form-controls', 'charts', 'freeforms', 'word-art', 'custom-shows', 'comments', 'slide-layouts', 'slide-creation-duplication-order-and-deletion', 'notes-creation', 'picture-replacement', 'master-text-styles']),
	limitations: Object.freeze(['OOXML-mirrored-shapes-refuse-by-default', 'chart-content']),
});

/** Store a changed text and bring everything that points into it along. */
function commitText(session: EditSession, { body, found, ref }: TextTarget): void {
	body.commit();
	releaseLinks(session, body.dropped);
	if (found) moveTextTargets(session, ref.persistId, shapeIdOf(found.shape), body.moves, body.paragraphStarts());
}
const checkName = (value: string): string => {
	if (typeof value !== 'string' || value.includes('\0')) refuse('Shape names and descriptions must be strings without null characters');
	return value;
};
const message = (error: unknown): string => error instanceof Error ? error.message : 'Malformed PPT';

/** Live access to one text of a document. Every call resolves the text again. */
interface TextHost {
	atom: () => PptTextAtom & { index: number };
	runs: () => PptTextRunRecord;
	setText: (value: string) => void;
	replace: (start: number, end: number, text: string, options: TextReplaceOptions) => void;
	/** Change fields and links, which live next to the text. */
	edit: (what: string, change: (body: TextBody, session: EditSession) => void) => void;
	fields: () => readonly PptTextField[];
	links: () => readonly PptTextLink[];
	writeRun: (index: number, run: PptCharacterRunRecord, value: number | undefined) => void;
	formats: () => TextFormats;
	formatCharacters: (start: number, end: number, change: PptCharacterChange, keepRuns: boolean) => void;
	formatParagraphs: (start: number, end: number, change: PptParagraphChange) => void;
}
const unowned = (): never => { throw new UnsupportedOle2EditError('Text has no document formatting owner'); };
const runSignature = (record: PptTextRunRecord): string => record.runs.map(run => `${run.start}-${run.end}-${run.rawCount}`).join();
interface RunCache { signature: string; runs: readonly PptCharacterRun[] }

function runHandles(host: TextHost, cache: RunCache | undefined): RunCache {
	const record = host.runs(), signature = runSignature(record);
	if (cache?.signature === signature) return cache;
	return { signature, runs: Object.freeze(record.runs.map((run, index) => {
		const current = () => {
			const model = host.runs(), found = model.status === 'decoded' ? model.runs[index] : undefined;
			if (!found || found.start !== run.start || found.end !== run.end || found.rawCount !== run.rawCount)
				throw new UnsupportedOle2EditError('PPT character run identity no longer matches or is ambiguous');
			return { text: model.text, run: found };
		};
		return new PptCharacterRun(run, current, value => host.writeRun(index, current().run, value), {
			formats: () => { current(); return host.formats().characters(run.start); },
			// Keep the run table as it is so that sibling handles stay valid.
			format: change => { current(); host.formatCharacters(run.start, run.start + run.rawCount, change, true); },
		});
	})) };
}
function paragraphHandles(host: TextHost): readonly PptParagraph[] {
	return Object.freeze(host.formats().paragraphs().map((record, index) => new PptParagraph(record, () => {
		const found = host.formats().paragraphs()[index];
		if (!found || found.start !== record.start || found.end !== record.end) throw new UnsupportedOle2EditError('PPT paragraph no longer matches the text');
		return { text: host.atom().text, record: found };
	}, change => host.formatParagraphs(record.start, record.end, change))));
}

/** An active text atom. Its shape, when it has one, lists it under `texts`. */
export class PptText {
	readonly slideId: number;
	readonly persistId: number;
	readonly #index: number;
	readonly #atom: PptTextAtom;
	#text: string;
	#write: (node: PptText, value: string) => void;
	#readRuns: ((node: PptText) => PptTextRunRecord) | undefined;
	#writeRun: ((node: PptText, run: PptCharacterRunRecord, value: number | undefined) => void) | undefined;
	#host: TextHost | undefined;
	#runs: RunCache | undefined;

	constructor(identity: { slideId: number; persistId: number; textIndex: number }, atom: PptTextAtom, write: (node: PptText, value: string) => void,
		readRuns?: (node: PptText) => PptTextRunRecord, writeRun?: (node: PptText, run: PptCharacterRunRecord, value: number | undefined) => void, host?: unknown) {
		this.slideId = identity.slideId; this.persistId = identity.persistId; this.#index = identity.textIndex;
		this.#atom = { text: atom.text, headerOffset: atom.headerOffset, encoding: atom.encoding };
		this.#text = atom.text; this.#write = write; this.#readRuns = readRuns; this.#writeRun = writeRun;
		this.#host = host as TextHost | undefined;
		Object.freeze(this);
	}
	/** Position in the slide's `texts`. */
	get textIndex(): number { return this.#host ? this.#host.atom().index : this.#index; }
	get encoding(): PptTextAtom['encoding'] { return (this.#host?.atom() ?? this.#atom).encoding; }
	/** Diagnostic stream offset; callers must not use it as an edit identity. */
	get headerOffset(): number { return (this.#host?.atom() ?? this.#atom).headerOffset; }
	get text(): string { return this.#host ? this.#host.atom().text : this.#text; }
	set text(value: string) {
		if (typeof value !== 'string') throw new UnsupportedOle2EditError('PPT text replacement must be a string');
		this.#write(this, value);
		// Commit the model value only after the document transaction succeeds.
		this.#text = value;
	}
	/** Replace UTF-16 positions [start, end). Inserted text takes the formatting
	 * it replaces, or that of the character before it. */
	replaceText(start: number, end: number, text: string, options: PptReplaceTextOptions = {}): void {
		if (typeof text !== 'string') throw new UnsupportedOle2EditError('PPT text replacement must be a string');
		(this.#host ?? unowned()).replace(start, end, text, { removeAnchors: options.removeAnchors === true });
	}
	/** Slide numbers, dates, headers and footers in the text. Each one stands for
	 * the single character at its position. */
	get fields(): readonly PptTextField[] { return (this.#host ?? unowned()).fields(); }
	insertField(position: number, field: PptField): void { (this.#host ?? unowned()).edit('field edit', body => body.insertField(position, { ...field })); }
	replaceField(position: number, field: PptField): void { (this.#host ?? unowned()).edit('field edit', body => body.replaceField(position, { ...field })); }
	removeField(position: number): void { (this.#host ?? unowned()).edit('field edit', body => body.removeField(position)); }
	/** Links and other actions on ranges of the text. */
	get links(): readonly PptTextLink[] { return (this.#host ?? unowned()).links(); }
	/** Link positions [start, end); `undefined` removes the links there. */
	setLink(start: number, end: number, link: PptLinkChange | undefined, trigger: PptLinkTrigger = 'click'): void {
		(this.#host ?? unowned()).edit('link edit', (body, session) => writeTextLink(session, body, start, end, link && { ...link }, trigger));
	}
	#legacyHost(): TextHost {
		const runs = () => this.#readRuns?.(this) ?? { slideId: this.slideId, persistId: this.persistId, headerOffset: this.headerOffset, text: this.#text, status: 'unsupported' as const, diagnostic: 'Text has no document formatting owner', runs: [] };
		return { atom: () => ({ ...this.#atom, text: this.#text, index: this.#index }), runs, setText: unowned, replace: unowned, edit: unowned, fields: unowned, links: unowned,
			writeRun: (_index, run, value) => (this.#writeRun ?? unowned)(this, run, value), formats: unowned, formatCharacters: unowned, formatParagraphs: unowned };
	}
	get runsStatus(): PptTextRunRecord['status'] { return (this.#host ?? this.#legacyHost()).runs().status; }
	get runsDiagnostic(): string | undefined { return (this.#host ?? this.#legacyHost()).runs().diagnostic; }
	/** Stored character runs. Empty when the text has no style record; use
	 * `characterFormatAt` for the formatting it then inherits. */
	get runs(): readonly PptCharacterRun[] { return (this.#runs = runHandles(this.#host ?? this.#legacyHost(), this.#runs)).runs; }
	get paragraphs(): readonly PptParagraph[] { return paragraphHandles(this.#host ?? unowned()); }
	characterFormatAt(position: number): PptResolvedCharacterFormat { return formatAt(this.#host ?? unowned(), position); }
	/** Format UTF-16 positions [start, end), splitting runs and creating the style
	 * record as needed. `null` removes a direct value. */
	formatCharacters(start: number, end: number, change: PptCharacterChange): void { (this.#host ?? unowned()).formatCharacters(start, end, change, false); }
	/** Format every paragraph that [start, end) touches. */
	formatParagraphs(start: number, end: number, change: PptParagraphChange): void { (this.#host ?? unowned()).formatParagraphs(start, end, change); }
}
export interface PptResolvedCharacterFormat {
	/** Stored on the characters themselves. */
	readonly direct: PptCharacterFormat;
	/** After master text styles and document defaults. */
	readonly effective: PptCharacterFormat;
}
function formatAt(host: TextHost, position: number): PptResolvedCharacterFormat {
	if (!Number.isSafeInteger(position) || position < 0 || position > host.atom().text.length) throw new UnsupportedOle2EditError('Text position is outside the text');
	return Object.freeze(host.formats().characters(position));
}

/** Stable UTF-16 span of an existing direct character-format run. The native
 * implicit paragraph mark is preserved; it is excluded from start/end/text. */
export class PptCharacterRun {
	readonly start: number; readonly end: number;
	readonly #record: PptCharacterRunRecord;
	#read: () => { text: string; run: PptCharacterRunRecord };
	#write: (value: number | undefined) => void;
	#host: { formats: () => CharacterFormats; format: (change: PptCharacterChange) => void } | undefined;
	constructor(record: PptCharacterRunRecord, read: () => { text: string; run: PptCharacterRunRecord }, write: (value: number | undefined) => void,
		host?: { formats: () => CharacterFormats; format: (change: PptCharacterChange) => void }) {
		this.start = record.start; this.end = record.end; this.#record = record;
		this.#read = read; this.#write = write; this.#host = host; Object.freeze(this);
	}
	/** Diagnostic stream offsets of the style record and of this run in it. */
	get styleHeaderOffset(): number { return this.#host ? this.#read().run.styleHeaderOffset : this.#record.styleHeaderOffset; }
	get runOffset(): number { return this.#host ? this.#read().run.runOffset : this.#record.runOffset; }
	get text(): string { return this.#read().text.slice(this.start, this.end); }
	get directFontSizePoints(): number | undefined { return this.#read().run.directFontSizePoints; }
	set directFontSizePoints(value: number | undefined) {
		if (value !== undefined && typeof value !== 'number') throw new UnsupportedOle2EditError('PPT direct font size must be numeric');
		this.#write(value);
	}
	get direct(): PptCharacterFormat { return (this.#host ?? unowned()).formats().direct; }
	get effective(): PptCharacterFormat { return (this.#host ?? unowned()).formats().effective; }
	/** Format the whole run, including the paragraph mark when the run holds it. */
	format(change: PptCharacterChange): void { (this.#host ?? unowned()).format(change); }
}

/** One paragraph, identified by its position; it expires when that changes. */
export class PptParagraph {
	readonly start: number;
	/** Exclusive end, without the paragraph mark. */
	readonly end: number;
	#read: () => { text: string; record: ParagraphRecord };
	#format: (change: PptParagraphChange) => void;
	constructor(record: ParagraphRecord, read: () => { text: string; record: ParagraphRecord }, format: (change: PptParagraphChange) => void) {
		this.start = record.start; this.end = record.end; this.#read = read; this.#format = format; Object.freeze(this);
	}
	get text(): string { return this.#read().text.slice(this.start, this.end); }
	get level(): number { return this.#read().record.direct.level ?? 0; }
	/** Stored on the paragraph, or in the ruler of its text. */
	get direct(): PptParagraphFormat { return this.#read().record.direct; }
	/** After master text styles and document defaults. */
	get effective(): PptParagraphFormat { return this.#read().record.effective; }
	format(change: PptParagraphChange): void { this.#read(); this.#format(change); }
}

interface SlideHost {
	texts: () => readonly PptText[];
	shapes: () => readonly PptShape[];
	notes: () => { notes?: PptNotes; diagnostic?: string };
	view: <T>(read: (session: EditSession) => T) => T;
	edit: (what: string, change: (session: EditSession) => void) => void;
	masterId: () => number;
	index: () => number;
	move: (index: number) => void;
	remove: () => void;
	duplicate: (index?: number) => PptSlide;
	add: (create: (session: EditSession) => number, options: { bounds?: PptShapeBounds; text?: string; name?: string }) => PptShape;
	group: (shapes: readonly PptShape[], name?: string) => PptShape;
	createNotes: (text: string) => PptNotes;
	fallback: () => PptFallbackPicture | undefined;
}
export interface PptCustomShow {
	readonly name: string;
	/** In playing order. */
	readonly slides: readonly PptSlide[];
}
export interface PptTextBoxOptions {
	/** Slide position in master units (1/8 point). */
	readonly bounds: PptShapeBounds;
	readonly text?: string;
	readonly name?: string;
}
/** Formatting that a new shape can start with. */
interface PptNewShapeFormat {
	readonly name?: string;
	readonly line?: PptLineChange;
}
export interface PptShapeOptions extends PptNewShapeFormat {
	/** Preset name such as 'rectangle' or 'rightArrow' (see `pptPresetShapes`), or its MSOSPT number. */
	readonly type: string | number;
	readonly bounds: PptShapeBounds;
	readonly text?: string;
	readonly fill?: PptFillChange;
	readonly adjustments?: readonly (number | undefined)[];
}
export interface PptFreeformOptions extends PptNewShapeFormat {
	/** Outline in slide master units; the shape is as large as its points and curves. */
	readonly path: readonly PptOutlineCommand[];
	/** Closed outlines are filled unless this says otherwise. */
	readonly fill?: PptFillChange;
}
export interface PptWordArtOptions extends PptNewShapeFormat, PptWordArtChange {
	readonly text: string;
	readonly bounds: PptShapeBounds;
	readonly fill?: PptFillChange;
}
export interface PptSmartArtOptions extends PptSmartArtContent {
	readonly bounds: PptShapeBounds;
	readonly name?: string;
	/** Alternative text. */
	readonly description?: string;
}
/** SmartArt layouts that PowerPoint 16 has built in. Those of 2024 and later are unknown to older versions, which show a block list instead. */
export const pptSmartArtLayouts = (): readonly PptSmartArtDefinitionName[] => smartArtLayouts;
/** Quick styles that PowerPoint has built in. */
export const pptSmartArtStyles = (): readonly PptSmartArtDefinitionName[] => smartArtStyles;
/** Colours that PowerPoint has built in. */
export const pptSmartArtColors = (): readonly PptSmartArtDefinitionName[] => smartArtColors;
export interface PptPictureOptions {
	/** PNG, JPEG, BMP, EMF or placeable WMF file. */
	readonly data: Uint8Array;
	readonly bounds: PptShapeBounds;
	readonly name?: string;
	readonly crop?: Partial<PptCrop>;
	/** Alternative text. */
	readonly description?: string;
}
export interface PptObjectOptions {
	/** The file to embed: an Office file for its own application, any other file as a package. */
	readonly data?: Uint8Array;
	/** Link to this file instead of embedding one. */
	readonly path?: string;
	/** Let PowerPoint refresh a link whenever it opens the presentation. It then resizes the shape to the content. */
	readonly autoUpdate?: boolean;
	/** Embed the file as a package with this name, whatever its type. */
	readonly fileName?: string;
	/** Embed a binary workbook as a chart; its active sheet is the chart. */
	readonly chart?: boolean;
	/** Picture shown on the slide: PNG, JPEG, BMP, EMF or placeable WMF. Drawn with `drawObjectPicture` when left out. */
	readonly preview?: Uint8Array;
	readonly showAsIcon?: boolean;
	readonly bounds: PptShapeBounds;
	readonly name?: string;
}
export interface PptControlOptions extends PptControlChange {
	readonly type: PptControlType;
	readonly bounds: PptShapeBounds;
	readonly name?: string;
	/** Picture shown on the slide instead of the drawn one. */
	readonly preview?: Uint8Array;
}
/** A control of another library, from the state that such a control wrote. */
export interface PptOtherControlOptions {
	/** Class identifier, such as `{6BF52A52-394A-11D3-B153-00C04F79FAA6}`. */
	readonly classId: string;
	/** Program identifier, such as `WMPlayer.OCX.7`. */
	readonly progId: string;
	/** The library's own name for the control; the program identifier without one. */
	readonly typeName?: string;
	/** Bytes of the stream `Contents`, or all streams by name. */
	readonly state: PptControlStreams;
	/** Picture shown on the slide until the control draws itself. */
	readonly preview: Uint8Array;
	readonly bounds: PptShapeBounds;
	readonly name?: string;
}
interface PptMediaOptions {
	/** Picture shown on the slide; a simple icon without one. */
	readonly preview?: Uint8Array;
	readonly bounds: PptShapeBounds;
	readonly name?: string;
	readonly playback?: PptPlaybackChange;
}
export interface PptMovieOptions extends PptMediaOptions {
	/** Path of the movie file, as PowerPoint should look for it. */
	readonly path: string;
}
export interface PptSoundOptions extends PptMediaOptions {
	/** WAV file to embed. */
	readonly data?: Uint8Array;
	/** Name of the embedded file. */
	readonly fileName?: string;
	/** Path of a sound file to link to instead. */
	readonly path?: string;
}
export interface PptChartOptions extends PptChartInput {
	readonly bounds: PptShapeBounds;
	readonly name?: string;
	/** Picture to show instead of the drawn one. */
	readonly preview?: Uint8Array;
}
export interface PptTableOptions {
	readonly rows: number;
	readonly columns: number;
	/** Rows and columns start with equal sizes. */
	readonly bounds: PptShapeBounds;
	/** Cell texts by row and column; missing ones are empty. */
	readonly texts?: ReadonlyArray<readonly string[]>;
	readonly name?: string;
}
export interface PptConnectorOptions extends PptNewShapeFormat {
	/** 'line' for a plain line; the others can be attached to shapes. */
	readonly kind?: PptConnectorKind;
	readonly from: PptConnectorEnd;
	readonly to: PptConnectorEnd;
}
export class PptSlide {
	readonly slideId: number;
	readonly persistId: number;
	readonly #fixed: { texts: readonly PptText[]; shapes: readonly PptShape[]; notes?: PptNotes; diagnostic?: string };
	readonly #host: SlideHost | undefined;
	constructor(slideId: number, persistId: number, texts: readonly PptText[], shapes: readonly PptShape[] = [], notes?: PptNotes, notesDiagnostic?: string, host?: unknown) {
		this.slideId = slideId; this.persistId = persistId; this.#host = host as SlideHost | undefined;
		this.#fixed = { texts: Object.freeze([...texts]), shapes: Object.freeze([...shapes]), notes, diagnostic: notesDiagnostic };
		Object.freeze(this);
	}
	#live(): SlideHost { if (!this.#host) throw new UnsupportedOle2EditError('Slide has no owning document'); return this.#host; }
	/** Active outline atoms followed by inline atoms. */
	get texts(): readonly PptText[] { return this.#host ? this.#host.texts() : this.#fixed.texts; }
	/** Flat OfficeArt preorder, including group descendants with parentGroupId.
	 * Canvas patriarchs/background structures remain preserved outside this list. */
	get shapes(): readonly PptShape[] { return this.#host ? this.#host.shapes() : this.#fixed.shapes; }
	/** Existing active notes; undefined when the slide has a null notes reference. */
	get notes(): PptNotes | undefined { return this.#host ? this.#host.notes().notes : this.#fixed.notes; }
	get notesStatus(): 'present' | 'absent' | 'unsupported' { return this.notesDiagnostic ? 'unsupported' : this.notes ? 'present' : 'absent'; }
	/** A decode refusal is distinct from a null notes reference. Bytes remain opaque. */
	get notesDiagnostic(): string | undefined { return this.#host ? this.#host.notes().diagnostic : this.#fixed.diagnostic; }
	/** Identifier of the master in `document.masters` that this slide follows. */
	get masterId(): number { return this.#live().masterId(); }
	/** Follow another master. Placeholders take its look, and its place unless they were moved on the slide. */
	set masterId(value: number) { this.#live().edit('Slide', session => followMaster(session, this.persistId, value)); }
	get index(): number { return this.#live().index(); }
	moveTo(index: number): void { this.#live().move(index); }
	/** Remove the slide and its notes. Earlier saves in the file still hold it;
	 * use `document.compact()` to drop them. */
	delete(): void { this.#live().remove(); }
	/** Copy the slide and its notes, directly after this one unless `index` is given. */
	duplicate(index?: number): PptSlide { return this.#live().duplicate(index); }
	addTextBox(options: PptTextBoxOptions): PptShape {
		const { x, y, width, height } = options.bounds, { text = '', name } = options;
		return this.#live().add(session => addTextBox(session, this.persistId, { x, y, width, height }, text, name), { bounds: { x, y, width, height }, text, name });
	}
	/** Add a preset shape in front of the others. Its text is centred. */
	addShape(options: PptShapeOptions): PptShape {
		const { x, y, width, height } = options.bounds, { type, name, text, fill, line, adjustments = [] } = options, bounds = { x, y, width, height };
		return this.#live().add(session => {
			const { id, shape } = addPreset(session, this.persistId, type, bounds, name, adjustments);
			if (fill) writeFill(session, shape, fill);
			if (line) writeLine(shape, line);
			if (text) {
				addTextBody(session, this.persistId, id);
				const target = locateText(session, { slideId: this.slideId, persistId: this.persistId, shapeId: id }, true);
				target.body.setText(text); formatParagraphs(session, target, 0, text.length, { alignment: 'center' }); target.body.commit();
			}
			return id;
		}, { bounds, text, name });
	}
	/** Add a shape with an outline of straight lines and curves. */
	addFreeform(options: PptFreeformOptions): PptShape {
		const { path, name, fill, line } = options;
		return this.#live().add(session => {
			const { id, shape } = addFreeform(session, this.persistId, path, name);
			if (fill) writeFill(session, shape, fill);
			if (line) writeLine(shape, line);
			return id;
		}, { ...(name === undefined ? {} : { name }) });
	}
	/** Add WordArt: letters that fill the frame along one of the outlines in `pptWordArtStyles()`. */
	addWordArt(options: PptWordArtOptions): PptShape {
		const { bounds: { x, y, width, height }, name, fill, line, ...change } = options, bounds = { x, y, width, height };
		return this.#live().add(session => {
			const { id, shape } = addWordArt(session, this.persistId, bounds, change, name);
			if (fill) writeFill(session, shape, fill);
			if (line) writeLine(shape, line);
			return id;
		}, { bounds, ...(name === undefined ? {} : { name }) });
	}
	/**
	 * Add SmartArt with a built-in layout or one from XML. Needs `ooxmlMirror: 'update'`, because only the
	 * OOXML copy of a shape can hold it. PowerPoint 2007 and later show it; other programs see a picture.
	 */
	addSmartArt(options: PptSmartArtOptions): PptShape {
		const { bounds: { x, y, width, height }, name, description, layout, nodes, style, colors } = options, bounds = { x, y, width, height };
		return this.#live().add(session => {
			const theme = readTheme(session, this.persistId, sheetScheme(session, this.persistId));
			for (const { text } of nodes) checkText(text);
			return addSmartArt(session, this.persistId, bounds, { layout, nodes, style, colors }, { name, description: description === undefined ? undefined : checkName(description), theme, fallback: this.#live().fallback() });
		}, { bounds, ...(name === undefined ? {} : { name }) });
	}
	/** Insert a picture. Its size is taken from `bounds`, not from the image. */
	addPicture(options: PptPictureOptions): PptShape {
		const { x, y, width, height } = options.bounds, { data, name, crop, description } = options, bounds = { x, y, width, height };
		return this.#live().add(session => {
			const id = addPicture(session, this.persistId, data, bounds, name, crop);
			if (description !== undefined) setTextProp(findShape(session.edit(this.persistId), id).shape, PROP.description, checkName(description));
			return id;
		}, { bounds, name });
	}
	/** Add a line or connector between positions, or connection sites of shapes. */
	/** Add a table with thin borders and no fill. Its model is `shape.table`. */
	addTable(options: PptTableOptions): PptShape {
		const { rows, columns, name, texts = [] } = options, bounds = { ...options.bounds };
		return this.#live().add(session => addTable(session, this.persistId, { bounds, rows, columns, name, texts }), { bounds, ...(name === undefined ? {} : { name }) });
	}
	/** Embedded and linked objects, sounds and movies on this slide. */
	get objects(): readonly PptObject[] { return Object.freeze(this.shapes.flatMap(shape => shape.object ?? [])); }
	/** Embed or link a file behind a preview picture. */
	addObject(options: PptObjectOptions): PptShape {
		const { data, path, autoUpdate = false, fileName, chart = false, preview, showAsIcon = false, name } = options, bounds = { ...options.bounds };
		return this.#live().add(session => addObject(session, this.persistId, { data, path, autoUpdate, fileName, chart, preview, icon: showAsIcon, bounds, name }), { bounds, ...(name === undefined ? {} : { name }) });
	}
	/** Add an ActiveX control: one of Microsoft Forms by its type, or one of another library from its class and state. */
	addControl(options: PptControlOptions | PptOtherControlOptions): PptShape {
		if ('classId' in options) {
			const { classId, progId, typeName, state, preview, name } = options, bounds = { ...options.bounds };
			return this.#live().add(session => addOtherControl(session, this.persistId, { classId, progId, typeName, state, preview, bounds, name }), { bounds, ...(name === undefined ? {} : { name }) });
		}
		const { type, name, preview, bounds: { x, y, width, height }, ...change } = options, bounds = { x, y, width, height };
		return this.#live().add(session => addFormControl(session, this.persistId, type, change, { bounds, name, preview }), { bounds, ...(name === undefined ? {} : { name }) });
	}
	/** Add a sound: a WAV file kept in the presentation, or a link to a file. It plays when clicked unless `playback` says otherwise. */
	addSound(options: PptSoundOptions): PptShape { return this.#addMedia(false, options); }
	/** Add a movie, which the presentation only links to. */
	addMovie(options: PptMovieOptions): PptShape { return this.#addMedia(true, options); }
	#addMedia(movie: boolean, options: PptSoundOptions | PptMovieOptions): PptShape {
		const { data, path, fileName, preview, name, playback = {}, bounds: { x, y, width, height } }: PptSoundOptions = options, bounds = { x, y, width, height };
		return this.#live().add(session => addMedia(session, this.persistId, { movie, data, path, fileName, preview, bounds, name, playback: { ...playback } }), { bounds, ...(name === undefined ? {} : { name }) });
	}
	/** Charts on this slide, from Excel or Microsoft Graph. */
	get charts(): readonly PptChart[] { return Object.freeze(this.shapes.flatMap(shape => shape.chart ?? [])); }
	/** Add a chart with its own workbook. The picture shown on the slide is drawn from the data. */
	addChart(options: PptChartOptions): PptShape {
		const { bounds: { x, y, width, height }, name, preview, ...input } = options, bounds = { x, y, width, height };
		const workbook = buildChart(input, width / 8, height / 8);
		const picture = preview ?? drawChart(workbook, { width: width / 8, height: height / 8 });
		return this.addObject({ data: workbook.serialize(), chart: true, preview: picture, bounds, ...(name === undefined ? {} : { name }) });
	}
	addConnector(options: PptConnectorOptions): PptShape {
		const { kind = 'straight', from, to, name, line } = options;
		return this.#live().add(session => {
			const { id, shape } = addConnector(session, this.persistId, kind, from, to, name);
			if (line) writeLine(shape, line);
			return id;
		}, { name });
	}
	/** Group shapes of this slide, or of one group on it. */
	group(shapes: readonly PptShape[], name?: string): PptShape { return this.#live().group(shapes, name); }
	/** The layout the slide names. PowerPoint 2007 and later name every slide 'blank', whatever its placeholders are. */
	get layout(): PptSlideLayout | undefined { return this.#live().view(session => readLayout(slideAtom(session.read(this.persistId)).data!)); }
	/** Review comments as PowerPoint 2002 and 2003 store them. */
	get comments(): readonly PptComment[] { return this.#live().view(session => Object.freeze(readComments(session.read(this.persistId)))); }
	addComment(options: PptCommentOptions): void { this.#live().edit('comment edit', session => addComment(session, session.edit(this.persistId, 'Slide'), { ...options })); }
	/** Change the text or position of a comment. `index` is its position in `comments`. */
	setComment(index: number, change: { readonly text?: string; readonly x?: number; readonly y?: number }): void { this.#live().edit('comment edit', session => editComment(session.edit(this.persistId, 'Slide'), index, { ...change })); }
	removeComment(index: number): void { this.#live().edit('comment edit', session => editComment(session.edit(this.persistId, 'Slide'), index, null)); }
	/** Date, slide number and footer shown on this slide. */
	get headerFooter(): PptHeaderFooter { return this.#live().view(session => readHeaderFooter(session, this.persistId)); }
	/** Items that are left out stay as they are; `null` or `false` turns one off. */
	setHeaderFooter(change: PptHeaderFooterChange): void { this.#live().edit('header and footer edit', session => writeHeaderFooter(session, this.persistId, change)); }
	/** How the show moves to this slide, and when it moves on. */
	get transition(): PptTransition { return this.#live().view(session => readTransition(session.read(this.persistId))); }
	/** Values that are left out stay as they are; `{ effect: 'none' }` removes the effect. */
	setTransition(change: PptTransitionChange): void { this.#live().edit('transition edit', session => writeTransition(session, session.edit(this.persistId, 'Slide'), { ...change })); }
	/** The embedded sound that starts with the transition. */
	get transitionSound(): PptTransitionSound | undefined { return this.#live().view(session => transitionSound(session.document, session.read(this.persistId))); }
	/** Whether the slide show skips this slide. */
	get hidden(): boolean { return this.#live().view(session => isHidden(session.read(this.persistId))); }
	set hidden(value: boolean) { if (value !== this.hidden) this.#live().edit('transition edit', session => setHidden(session.edit(this.persistId, 'Slide'), value)); }
	/** Animation effects in playing order; effects started by clicking a shape come last. */
	get animations(): readonly PptAnimation[] { return this.#live().view(session => Object.freeze(readAnimations(session.read(this.persistId), session.discardMirrors))); }
	addAnimation(shape: PptShape, options: PptAnimationOptions): void {
		if (shape.persistId !== this.persistId) throw new UnsupportedOle2EditError('Animated shape is not on this slide');
		this.#live().edit('animation edit', session => addAnimation(session, this.persistId, shape.shapeId, { ...options }));
	}
	/** Change when an effect starts and how long it takes. `index` is its position in `animations`. */
	setAnimationTiming(index: number, change: PptAnimationTiming): void { this.#live().edit('animation edit', session => retimeAnimation(session, this.persistId, index, { ...change })); }
	moveAnimation(from: number, to: number): void { this.#live().edit('animation edit', session => moveAnimation(session, this.persistId, from, to)); }
	removeAnimation(index: number): void { this.#live().edit('animation edit', session => removeAnimation(session, this.persistId, index)); }
	clearAnimations(): void { this.#live().edit('animation edit', session => clearAnimations(session, this.persistId)); }
	createNotes(text = ''): PptNotes { return this.#live().createNotes(text); }
}

/** One existing inline notes text; body is a validated PT_NotesBody, not a
 * guessed shape index. */
export class PptNoteText {
	readonly shapeId: number;
	#read: () => PptNoteTextAtom; #write: (text: string) => void;
	#host: TextHost | undefined; #runs: RunCache | undefined;
	readonly #headerOffset: number;
	constructor(atom: PptNoteTextAtom, read: () => PptNoteTextAtom, write: (text: string) => void, host?: unknown) {
		this.shapeId = atom.shapeId; this.#headerOffset = atom.headerOffset;
		this.#read = read; this.#write = write; this.#host = host as TextHost | undefined; Object.freeze(this);
	}
	/** Diagnostic stream offset, not an edit identity. */
	get headerOffset(): number { return this.#host ? this.#read().headerOffset : this.#headerOffset; }
	get text(): string { return this.#read().text; }
	set text(value: string) { if (typeof value !== 'string') throw new UnsupportedOle2EditError('Notes replacement must be a string'); this.#write(value); }
	get role(): PptNoteTextAtom['role'] { return this.#read().role; }
	get placeholderId(): number | undefined { return this.#read().placeholderId; }
	get encoding(): PptNoteTextAtom['encoding'] { return this.#read().encoding; }
	get editRefusal(): string | undefined { return this.#read().editRefusal; }
	#live(): TextHost { if (!this.#host) throw new UnsupportedOle2EditError('Notes text has no owning document'); return this.#host; }
	replaceText(start: number, end: number, text: string, options: PptReplaceTextOptions = {}): void {
		if (typeof text !== 'string') throw new UnsupportedOle2EditError('Notes replacement must be a string');
		this.#live().replace(start, end, text, { removeAnchors: options.removeAnchors === true });
	}
	/** Slide numbers, dates, headers and footers in the text. Each one stands for
	 * the single character at its position. */
	get fields(): readonly PptTextField[] { return this.#live().fields(); }
	insertField(position: number, field: PptField): void { this.#live().edit('field edit', body => body.insertField(position, { ...field })); }
	replaceField(position: number, field: PptField): void { this.#live().edit('field edit', body => body.replaceField(position, { ...field })); }
	removeField(position: number): void { this.#live().edit('field edit', body => body.removeField(position)); }
	/** Links and other actions on ranges of the text. */
	get links(): readonly PptTextLink[] { return this.#live().links(); }
	/** Link positions [start, end); `undefined` removes the links there. */
	setLink(start: number, end: number, link: PptLinkChange | undefined, trigger: PptLinkTrigger = 'click'): void {
		this.#live().edit('link edit', (body, session) => writeTextLink(session, body, start, end, link && { ...link }, trigger));
	}
	get runsStatus(): PptTextRunRecord['status'] { return this.#live().runs().status; }
	get runsDiagnostic(): string | undefined { return this.#live().runs().diagnostic; }
	get runs(): readonly PptCharacterRun[] { return (this.#runs = runHandles(this.#live(), this.#runs)).runs; }
	get paragraphs(): readonly PptParagraph[] { return paragraphHandles(this.#live()); }
	characterFormatAt(position: number): PptResolvedCharacterFormat { return formatAt(this.#live(), position); }
	formatCharacters(start: number, end: number, change: PptCharacterChange): void { this.#live().formatCharacters(start, end, change, false); }
	formatParagraphs(start: number, end: number, change: PptParagraphChange): void { this.#live().formatParagraphs(start, end, change); }
}
export class PptNotes {
	readonly slideId: number; readonly slidePersistId: number;
	readonly notesId: number; readonly persistId: number;
	readonly texts: readonly PptNoteText[];
	readonly #shapes: () => readonly PptShape[];
	constructor(record: PptSlideNotes, texts: readonly PptNoteText[], shapes: () => readonly PptShape[] = () => Object.freeze([])) {
		this.slideId = record.slideId; this.slidePersistId = record.slidePersistId;
		this.notesId = record.notesId; this.persistId = record.persistId;
		this.texts = Object.freeze([...texts]); this.#shapes = shapes; Object.freeze(this);
	}
	/** Shapes of the notes page, including the slide image placeholder. */
	get shapes(): readonly PptShape[] { return this.#shapes(); }
}

interface MasterSheet { texts: readonly PptText[]; shapes: readonly PptShape[]; scheme?: readonly string[] }
interface MasterStyles {
	read: (kind: PptMasterTextKind) => readonly PptMasterLevelStyle[];
	write: (kind: PptMasterTextKind, level: number, change: PptMasterStyleChange) => void;
}
interface MasterStructure { duplicate: () => PptMaster; remove: () => void }
export interface PptMasterStyleChange { readonly character?: PptCharacterChange; readonly paragraph?: PptParagraphChange }
/** A main, title, notes or handout master. */
export class PptMaster {
	/** Value of `slide.masterId`; 0 for notes and handout masters. */
	readonly masterId: number; readonly persistId: number; readonly kind: PptMasterKind;
	readonly #sheet: () => MasterSheet;
	readonly #styles: MasterStyles | undefined;
	readonly #structure: MasterStructure | undefined;
	constructor(record: { id: number; persistId: number; kind: PptMasterKind }, sheet: () => MasterSheet, styles?: MasterStyles, structure?: MasterStructure) {
		this.masterId = record.id; this.persistId = record.persistId; this.kind = record.kind; this.#sheet = sheet; this.#styles = styles; this.#structure = structure; Object.freeze(this);
	}
	#live(): MasterStructure { if (!this.#structure) throw new UnsupportedOle2EditError('Only main masters can be copied or deleted'); return this.#structure; }
	/** Add a copy of this main master, which no slide follows yet. */
	duplicate(): PptMaster { return this.#live().duplicate(); }
	/** Remove a main master that no slide follows. */
	delete(): void { this.#live().remove(); }
	get texts(): readonly PptText[] { return this.#sheet().texts; }
	get shapes(): readonly PptShape[] { return this.#sheet().shapes; }
	/** Eight RRGGBB scheme colours, in the order of `PptColor.scheme`. */
	get colorScheme(): readonly string[] | undefined { return this.#sheet().scheme; }
	/** Style of each level as stated by a main master; a level adds to the one above it. */
	textStyle(kind: PptMasterTextKind): readonly PptMasterLevelStyle[] { return this.#styles?.read(kind) ?? Object.freeze([]); }
	/** Change one level (0 to 4) of a text style for every slide that follows this master. */
	formatTextStyle(kind: PptMasterTextKind, level: number, change: PptMasterStyleChange): void {
		if (!this.#styles) throw new UnsupportedOle2EditError('Only main masters hold text styles');
		this.#styles.write(kind, level, change);
	}
}

/** One entry of the picture store. */
export class PptPicture {
	/** One-based store position, the value of `shape.pictureIndex`. */
	readonly index: number;
	readonly #read: () => { format: PptPictureFormat; mime: string; data: Uint8Array; widthPx?: number; heightPx?: number } | undefined;
	readonly #references: () => number; readonly #replace: (data: Uint8Array) => void;
	constructor(index: number, read: PptPicture['image'] extends infer T ? () => T : never, references: () => number, replace: (data: Uint8Array) => void) {
		this.index = index; this.#read = read; this.#references = references; this.#replace = replace; Object.freeze(this);
	}
	/** Decoded image file; undefined for empty, damaged or unknown entries. */
	get image(): { format: PptPictureFormat; mime: string; data: Uint8Array; widthPx?: number; heightPx?: number } | undefined { return this.#read(); }
	/** Reference count stored in the file. */
	get references(): number { return this.#references(); }
	/** Replace the image for every shape that shows it (PNG, JPEG, BMP, EMF or placeable WMF). */
	replace(data: Uint8Array): void { this.#replace(data); }
}

interface ShapeHost {
	texts: () => readonly PptText[];
	view: <T>(read: (found: FoundShape, session: EditSession) => T) => T;
	edit: (what: string, change: (found: FoundShape, session: EditSession) => void) => void;
	text: () => string | undefined;
	setText: (value: string) => void;
	remove: () => void;
	ungroup: () => readonly PptShape[];
	editable: () => boolean;
	chain: (found: FoundShape, session: EditSession) => { chain: ReturnType<typeof propertyChain>; scheme?: readonly string[] };
	discardMirror: () => void;
	table: () => PptTable | undefined;
	object: (shape: PptShape) => PptObject | undefined;
	chart: (shape: PptShape) => PptChart | undefined;
}
/** A preserved OfficeArt shape. Bounds are exact master units (1/8 point),
 * local to coordinateSpace; absoluteBounds are always in slide space. */
export class PptShape {
	readonly slideId: number; readonly persistId: number; readonly shapeId: number;
	readonly #texts: readonly PptText[];
	readonly #host: ShapeHost | undefined;
	#read: () => PptShapeRecord;
	#write: (bounds: PptShapeBounds) => void;
	constructor(identity: { slideId: number; persistId: number }, record: PptShapeRecord, texts: readonly PptText[], read: () => PptShapeRecord, write: (bounds: PptShapeBounds) => void, host?: unknown) {
		this.slideId = identity.slideId; this.persistId = identity.persistId; this.shapeId = record.shapeId;
		this.#texts = Object.freeze([...texts]); this.#read = read; this.#write = write; this.#host = host as ShapeHost | undefined; Object.freeze(this);
	}
	#live(): ShapeHost { if (!this.#host) throw new UnsupportedOle2EditError('Shape has no owning document'); return this.#host; }
	/** Diagnostic stream offset, not an edit identity. */
	get headerOffset(): number { return this.#read().headerOffset; }
	get flags(): number { return this.#read().flags; }
	get shapeType(): number { return this.#read().shapeType; }
	/** Text atoms this shape shows, inline or from the outline. */
	get texts(): readonly PptText[] { return this.#host ? this.#host.texts() : this.#texts; }
	/** Text of the shape: '' for an empty text box, undefined for a shape without one.
	 * Setting it creates the text box when needed. */
	get text(): string | undefined { return this.#live().text(); }
	set text(value: string | undefined) { if (typeof value !== 'string') throw new UnsupportedOle2EditError('PPT text replacement must be a string'); this.#live().setText(value); }
	get kind(): PptShapeRecord['kind'] { return this.#read().kind; }
	/** Name of the preset, such as 'ellipse'; undefined for freeforms, groups and WordArt. */
	get presetType(): string | undefined { const { flags, shapeType } = this.#read(); return flags & FSP.group ? undefined : presetName(shapeType || 0); }
	get name(): string | undefined { return this.#read().name; }
	set name(value: string | undefined) { this.#text(PROP.name, value); }
	/** Alternative text. */
	get description(): string | undefined { return this.#live().view(found => getTextProp(found.shape, PROP.description)); }
	set description(value: string | undefined) { this.#text(PROP.description, value); }
	#text(id: number, value: string | undefined): void { this.#live().edit('Shape', found => { if (value === undefined) setProps(found.shape, new Map([[id, undefined]])); else setTextProp(found.shape, id, checkName(value)); }); }
	get coordinateSpace(): PptShapeRecord['coordinateSpace'] { return this.#read().coordinateSpace; }
	get parentGroupId(): number | undefined { return this.#read().parentGroupId; }
	get anchorKind(): NonNullable<PptShapeRecord['anchor']>['kind'] | undefined { return this.#read().anchor?.kind; }
	/** Whether the shape has an OOXML copy that newer PowerPoint versions prefer. */
	get mirrored(): boolean { return this.#read().mirrored; }
	/** The OOXML copy of this shape: what it holds, such as a table or SmartArt, and the bytes of its package. */
	get ooxmlCopy(): PptOoxmlCopy | undefined { return this.#live().view(found => describeCopy(found.shape)); }
	/** Drop the OOXML copy of this shape, so that the binary records apply. Effects
	 * that only the copy can express are lost. */
	discardOoxmlMirror(): void { this.#live().discardMirror(); }
	get textReference(): PptShapeRecord['textReference'] { return this.#read().textReference; }
	/** Why geometry edits are refused; undefined when they are supported. */
	get geometryRefusal(): string | undefined {
		const record = this.#read();
		return record.structureRefusal ?? (record.mirrored && !this.#host?.editable() ? 'Shape has an OOXML metroBlob mirror' : undefined) ?? (record.anchor ? undefined : 'Shape has no decoded explicit anchor');
	}
	/** Stored field order of a large client anchor. */
	get rawAnchorValues(): readonly number[] | undefined { const values = this.#read().anchor?.rawValues; return values && Object.freeze([...values]); }
	/** Coordinate space of a group's children. */
	get groupBounds(): Readonly<PptShapeBounds> | undefined { const bounds = this.#read().groupBounds; return bounds && Object.freeze({ ...bounds }); }
	/** The stored anchor. A shape turned by about 90 or 270 degrees is stored with
	 * width and height exchanged; `absoluteBounds` undoes that. */
	get bounds(): Readonly<PptShapeBounds> | undefined { const bounds = this.#read().anchor?.bounds; return bounds && Object.freeze({ ...bounds }); }
	set bounds(value: PptShapeBounds) { this.#write(value); }
	/** Unrotated frame on the slide in master units, resolved through all groups. */
	get absoluteBounds(): Readonly<PptShapeBounds> | undefined { return this.#live().view(found => { const placement = placementOf(found); return placement && Object.freeze(placement.frame); }); }
	set absoluteBounds(value: PptShapeBounds | undefined) {
		if (!value) throw new UnsupportedOle2EditError('Missing replacement geometry');
		const frame = { x: value.x, y: value.y, width: value.width, height: value.height };
		this.#write(this.#live().view(found => anchorForFrame(found, frame)));
	}
	/** Clockwise angle on the slide, including the rotation of enclosing groups. */
	get absoluteRotation(): number | undefined { return this.#live().view(found => placementOf(found)?.rotation); }
	#requiredBounds(): PptShapeBounds { const bounds = this.bounds; if (!bounds) throw new UnsupportedOle2EditError('Shape has no decoded explicit anchor'); return bounds; }
	get x(): number { return this.#requiredBounds().x; }
	set x(value: number) { this.bounds = { ...this.#requiredBounds(), x: value }; }
	get y(): number { return this.#requiredBounds().y; }
	set y(value: number) { this.bounds = { ...this.#requiredBounds(), y: value }; }
	get width(): number { return this.#requiredBounds().width; }
	set width(value: number) { this.bounds = { ...this.#requiredBounds(), width: value }; }
	get height(): number { return this.#requiredBounds().height; }
	set height(value: number) { this.bounds = { ...this.#requiredBounds(), height: value }; }
	/** Clockwise degrees of the shape itself, as PowerPoint shows them. Flipping a
	 * turned shape along one axis mirrors its angle, as it does in PowerPoint. */
	get rotation(): number { return this.#host ? this.#host.view(found => rotationOf(found.shape)) : this.#read().rotation; }
	set rotation(value: number) { if (value !== this.rotation) this.#live().edit('Shape', found => { keepTable(found, 'turned'); if (isTable(found.shape)) refuse('A table cannot be turned'); setRotation(found.shape, value, found.groups.length > 0); }); }
	#flip(bit: number, value: boolean): void {
		if (typeof value !== 'boolean') throw new UnsupportedOle2EditError('Flip must be true or false');
		this.#live().edit('Shape', found => setShapeFlags(found.shape, value ? shapeFlags(found.shape) | bit : shapeFlags(found.shape) & ~bit));
	}
	get flipHorizontal(): boolean { return (this.flags & FSP.flipH) !== 0; }
	set flipHorizontal(value: boolean) { this.#flip(FSP.flipH, value); }
	get flipVertical(): boolean { return (this.flags & FSP.flipV) !== 0; }
	set flipVertical(value: boolean) { this.#flip(FSP.flipV, value); }
	/** Fill after master and presentation defaults. */
	get fill(): PptFillFormat { return this.#live().view((found, session) => { const copy = standIn(session, found.shape); if (copy) return readFillXml(copy.properties, copy.style, this.#live().chain(found, session).scheme); const { chain, scheme } = this.#live().chain(found, session); return roundFill(session, found.shape, readFill(chain, scheme, { document: session.document, pictures: session.pkg.pictures })); }); }
	setFill(change: PptFillChange): void { this.#live().edit('Shape', (found, session) => { if (editCopy(session, found.shape, copy => copy.setFill({ ...change }))) return; if (shapeFlags(found.shape) & FSP.group) refuse('A group has no fill of its own'); writeFill(session, found.shape, change); copyFill(session, found, change, item => this.#live().chain(item, session)); }); }
	/** Outline after master and presentation defaults. */
	get line(): PptLineFormat { return this.#live().view((found, session) => { const copy = standIn(session, found.shape); if (copy) return readLineXml(copy.line, copy.style, this.#live().chain(found, session).scheme, themeLines(session, this.persistId)); const { chain, scheme } = this.#live().chain(found, session); return readLine(chain, scheme); }); }
	setLine(change: PptLineChange): void { this.#live().edit('Shape', (found, session) => { if (editCopy(session, found.shape, copy => copy.setLine({ ...change }))) return; if (shapeFlags(found.shape) & FSP.group) refuse('A group has no line of its own'); writeLine(found.shape, change); }); }
	/** Store position of the picture shown by this shape; see `document.pictures`. */
	get pictureIndex(): number | undefined { return this.#live().view(found => getProp(found.shape, PROP.pictureIndex) || undefined); }
	/** Show another image in this picture shape only. Crop and size are kept. */
	replacePicture(data: Uint8Array): void {
		this.#live().edit('Shape', (found, session) => {
			const index = getProp(found.shape, PROP.pictureIndex);
			if (!index) refuse('Shape is not a picture');
			const copy = standIn(session, found.shape);
			if (copy && copy.kind !== 'picture') refuse('Shape is not a picture');
			if (!copy && pictureReferences(session.document, index) <= 1) { replaceStoredPicture(session, index, data); return; }
			setBlip(session, found.shape, PROP.pictureIndex, addStoredPicture(session, data));
		});
	}
	/** Fractions of the image cut from each side; undefined for shapes without a picture. */
	get crop(): PptCrop | undefined { return this.#live().view((found, session) => standIn(session, found.shape)?.crop ?? (getProp(found.shape, PROP.pictureIndex) ? readCrop(found.shape) : undefined)); }
	/** Sides that are left out keep their crop. The frame of the shape does not change. */
	setCrop(crop: Partial<PptCrop>): void { this.#live().edit('Shape', (found, session) => { if (!getProp(found.shape, PROP.pictureIndex)) refuse('Shape is not a picture'); if (!editCopy(session, found.shape, copy => copy.setCrop(checkCrop({ ...copy.crop!, ...crop })))) writeCrop(found.shape, crop); }); }
	/** Stored adjustment handles, in the units of the preset; undefined entries use its default. */
	get adjustments(): readonly (number | undefined)[] { return this.#live().view((found, session) => { const copy = standIn(session, found.shape), size = copy?.size; return Object.freeze(copy ? size && presetOf(copy.properties, size.width, size.height)?.adjustments.slice() || [] : readAdjustments(found.shape)); }); }
	setAdjustments(values: readonly (number | undefined)[]): void {
		this.#live().edit('Shape', (found, session) => {
			const copy = standIn(session, found.shape);
			if (copy) {
				const { size } = copy, preset = size && presetOf(copy.properties, size.width, size.height) || refuse('The OOXML copy has no preset outline that the binary format knows');
				adjustmentProps(values);
				editCopy(session, found.shape, target => target.setGeometry(presetGeometry(presetNumber(preset.type), values, size!, readPreset(target.properties))));
				return;
			}
			if (shapeFlags(found.shape) & FSP.group) refuse('A group has no adjustments');
			setProps(found.shape, new Map([...Array.from({ length: 10 }, (_, i) => [PROP.adjustment + i, undefined] as const), ...adjustmentProps(values)]));
		});
	}
	/** Show the shape as another preset, by its name or MSOSPT number. Place, size, fill, line and text stay. */
	setPresetType(type: string | number, adjustments: readonly (number | undefined)[] = []): void {
		this.#live().edit('Shape', (found, session) => {
			keepTable(found, 'reshaped');
			const value = presetNumber(type), copy = standIn(session, found.shape);
			if (copy) {
				if (copy.kind === 'connector') refuse('A connector cannot take another preset');
				adjustmentProps(adjustments);
				const size = copy.size ?? refuse('The OOXML copy states no size');
				editCopy(session, found.shape, target => target.setGeometry(presetGeometry(value, adjustments, size)));
				return;
			}
			if (shapeFlags(found.shape) & (FSP.group | FSP.connector | FSP.ole) || (!isFreeform(found.shape) && fspOf(found.shape).instance !== 0 && !isPreset(fspOf(found.shape).instance))) refuse('Only freeforms and preset shapes can take another preset');
			changePreset(found.shape, value, adjustments);
		});
	}
	/** Slide positions of the connection sites, in the order that `addConnector` numbers them; undefined when they are not known. */
	get connectionSites(): readonly { readonly x: number; readonly y: number }[] | undefined {
		return this.#live().view(found => { const sites = sitePositions(found); return sites && Object.freeze(sites.map(site => Object.freeze(site))); });
	}
	/** Outline of a freeform in the coordinates of `bounds`, before turning and flipping.
	 * Arcs are given as curves. Undefined for other shapes and for outlines that cannot be read. */
	get path(): readonly PptPathCommand[] | undefined { return this.#live().view(found => { const frame = ownFrame(found.shape); return frame && readPath(found.shape, frame); }); }
	/** The same outline with its arcs as `arc` commands. */
	get pathWithArcs(): readonly PptOutlineCommand[] | undefined { return this.#live().view(found => { const frame = ownFrame(found.shape); return frame && readPath(found.shape, frame, 'arcs'); }); }
	/** Replace the outline of a freeform, or turn a preset shape into one. The shape gets the size of the new outline. */
	setPath(path: readonly PptOutlineCommand[]): void {
		this.#live().edit('Shape', found => {
			const fsp = fspOf(found.shape), preset = presetName(fsp.instance);
			keepTable(found, 'reshaped');
			if (shapeFlags(found.shape) & (FSP.group | FSP.connector | FSP.ole) || (!isFreeform(found.shape) && (!preset || presetType(preset) === undefined))) refuse('Only freeforms and preset shapes can take a new outline');
			if (fsp.instance) setProps(found.shape, new Map(Array.from({ length: 10 }, (_, i) => [PROP.adjustment + i, undefined] as const)));
			fsp.instance = 0;
			const bounds = writePath(found.shape, path);
			writeAnchor(found.shape, storedFrame(found.shape, bounds), found.groups.length > 0);
		});
	}
	/** Text, font and outline of WordArt; undefined for other shapes. */
	get wordArt(): PptWordArt | undefined { return this.#live().view(found => readWordArt(found.shape)); }
	/** Values that are left out stay as they are. */
	setWordArt(change: PptWordArtChange): void { this.#live().edit('Shape', found => { if (!readWordArt(found.shape)) refuse('Shape is not WordArt'); writeWordArt(found.shape, { ...change }); }); }
	/** Embedded or linked object, sound or movie that the shape shows. */
	get object(): PptObject | undefined { return this.#live().object(this); }
	/** The chart of an embedded Excel or Microsoft Graph chart; undefined for other shapes. */
	get chart(): PptChart | undefined { return this.#live().chart(this); }
	/** Nodes of SmartArt, which only the OOXML copy of the shape holds; undefined for other shapes. */
	get smartArt(): PptSmartArt | undefined {
		if (this.#live().view(found => guarded(() => { const copy = copyOf(found.shape); return copy?.kind !== 'smartArt' || !copy.related({ type: 'diagramData' }); }))) return undefined;
		const read = <T>(work: (copy: ShapeCopy) => T): T => this.#live().view(found => guarded(() => work(copyOf(found.shape) ?? refuse('SmartArt has lost its OOXML copy'))));
		const edit = <T>(work: (copy: ShapeCopy, theme: Theme) => T): T => {
			let result!: T;
			this.#live().edit('Shape', (found, session) => {
				if (!session.updateMirrors) refuse("SmartArt exists only in an OOXML copy, which needs ooxmlMirror: 'update'");
				if (found.groups.some(group => hasMirror(group))) refuse('Shape is part of another OOXML copy');
				const copy = copyOf(found.shape) ?? refuse('SmartArt has lost its OOXML copy'), theme = readTheme(session, this.persistId, sheetScheme(session, this.persistId));
				guarded(() => {
					result = work(copy, theme);
					copy.store(found.shape, true);
				});
			});
			return result;
		};
		return new PptSmartArt(this, {
			read: () => read(readSmartArt),
			write: (id, text) => edit((copy, theme) => { checkText(text); writeNodeText(copy, id, text, drawn => textFits(drawn, theme)); layOut(copy, theme, true); }),
			edit: change => edit((copy, theme) => { if (change.kind === 'add') checkText(change.text); const id = editNodes(copy, change); layOut(copy, theme); return id; }),
			definition: look => read(copy => readDefinition(copy, look)),
			define: (look, source) => edit((copy, theme) => { writeLook(copy, look, source); layOut(copy, theme, look !== 'layout'); }),
		});
	}
	/** Rows, columns and cells of a table; undefined for other shapes. */
	get table(): PptTable | undefined { return this.#live().table(); }
	/** Click action of the whole shape. */
	get link(): PptLink | undefined { return this.#live().view((found, session) => readShapeLink(session.document, found.shape, 'click')); }
	/** Mouse-over action of the whole shape. */
	get hoverLink(): PptLink | undefined { return this.#live().view((found, session) => readShapeLink(session.document, found.shape, 'hover')); }
	/** Set the action of the shape, or remove it with `undefined`. Text links are separate; see `PptText.setLink`. */
	setLink(link: PptLinkChange | undefined, trigger: PptLinkTrigger = 'click'): void {
		this.#live().edit('Link', (found, session) => { const owners = linkOwners(session, found), next = link && { ...link }; for (const shape of owners) writeShapeLink(session, shape, next, trigger, owners.length > 1); });
	}
	/** Position among the shapes of the same slide or group, from back (0) to front. */
	get zOrder(): number { return this.#live().view(found => stackIndex(found)); }
	set zOrder(value: number) { this.#live().edit('Shape', found => { keepTable(found, 'moved'); restack(found, value); }); }
	bringToFront(): void { this.zOrder = Infinity; }
	sendToBack(): void { this.zOrder = 0; }
	/** Replace this group by its members, which keep their place, and return them. */
	ungroup(): readonly PptShape[] { return this.#live().ungroup(); }
	/** Remove the shape, or a whole group, together with its text and connections. */
	delete(): void { this.#live().remove(); }
}

/** Indexed active slides with transactional edits. Opaque properties and unknown
 * records stay in the CFB. Handles identify their owner, not a stream offset,
 * and stay valid until that owner is removed. */
export class PptDocument extends Ole2DocumentBase {
	get kind(): 'ppt' { return 'ppt'; }
	get capabilities(): typeof PPT_CAPABILITIES { return PPT_CAPABILITIES; }
	#model: { revision: number; value: PptModel };
	#runsCache: { revision: number; byOffset: Map<string, PptTextRunRecord> } | undefined;
	#reader: { revision: number; session: EditSession } | undefined;
	#sheets: { revision: number; byId: Map<number, SheetRecord> } | undefined;
	#lists: { revision: number; values: Map<string, readonly unknown[]> } | undefined;
	/** The save this session started from; own later edits are folded into one. */
	#baseline: { revision: number; value: PptBaseline } | undefined;
	#mirrorPolicy: PptOoxmlMirrorPolicy = 'refuse';
	/** Asked for the picture that programs without OOXML copies show, where this package cannot draw it. */
	fallbackPicture: PptFallbackPicture | undefined;
	readonly #handles = new Map<string, unknown>();

	constructor(input: Uint8Array, options: PptDocumentOptions = {}) {
		super(input);
		this.#model = { revision: this.revision, value: readModel(this.getBytes()) };
		if (options.ooxmlMirror !== undefined) this.ooxmlMirror = options.ooxmlMirror;
		this.fallbackPicture = options.fallbackPicture;
	}
	/** Policy for edits of shapes that have an OOXML copy; 'refuse' by default. */
	get ooxmlMirror(): PptOoxmlMirrorPolicy { return this.#mirrorPolicy; }
	set ooxmlMirror(value: PptOoxmlMirrorPolicy) {
		if (value !== 'refuse' && value !== 'discard' && value !== 'update') throw new UnsupportedOle2EditError('OOXML mirror policy must be refuse, update or discard');
		if (value !== this.#mirrorPolicy) this.#reader = undefined;
		this.#mirrorPolicy = value;
	}
	get unsupported(): readonly string[] {
		return Object.freeze(['chart-content', ...(this.#current().notesDiagnostic ? ['notes-decoding'] : []),
			...(this.#current().slides.some(slide => slide.shapes.some(shape => shape.textReference === 'unresolved' && shape.outlineIndex === undefined)) ? ['unresolved-outline-shape-text'] : [])]);
	}
	get slides(): readonly PptSlide[] { return this.#list('slides', () => this.#current().slides.map(sheet => this.#slide(sheet))); }
	/** Main and title masters, then the notes and handout masters. */
	get masters(): readonly PptMaster[] {
		return this.#list('masters', () => listMasters(this.#readSession().pkg).map(record => this.#handle(`master:${record.persistId}`, () => new PptMaster(record, () => {
			const sheet = this.#sheet(record.id, record.persistId), scheme = sheetScheme(this.#readSession(), record.persistId);
			return { texts: this.#texts(sheet), shapes: this.#shapes(sheet), ...(scheme ? { scheme: Object.freeze(scheme) } : {}) };
		}, record.kind !== 'main' ? undefined : {
			read: kind => this.#view(session => Object.freeze(readTextStyle(session, record.persistId, kind))),
			write: (kind, level, change) => this.#apply('master edit', session => writeTextStyle(session, record.persistId, kind, level, { ...change })),
		}, record.kind !== 'main' ? undefined : {
			duplicate: () => {
				const persistId = this.#apply('master edit', session => duplicateMaster(session, record.persistId));
				return this.masters.find(master => master.persistId === persistId)!;
			},
			remove: () => { this.#apply('master edit', session => deleteMaster(session, record.persistId)); },
		}))));
	}
	/** Every entry of the picture store. */
	/** Slide width and height in master units. Changing it leaves shapes where they are. */
	get slideSize(): { readonly width: number; readonly height: number } {
		return readSlideSize(this.#readSession().document);
	}
	set slideSize(value: { readonly width: number; readonly height: number }) {
		const { width, height } = value;
		this.#apply('slide size', session => setSlideSize(session, width, height));
	}
	get pictures(): readonly PptPicture[] {
		return this.#list('pictures', () => pictureEntries(this.#readSession().document).map((_entry, i) => this.#handle(`picture:${i + 1}`, () => new PptPicture(i + 1,
			() => {
				const { pkg } = this.#readSession(), image = readPicture(pkg.document, pkg.pictures, i + 1);
				return image && { format: image.format, mime: image.mime, data: image.data, ...(image.widthPx === undefined ? {} : { widthPx: image.widthPx, heightPx: image.heightPx }) };
			},
			() => pictureReferences(this.#readSession().document, i + 1),
			data => this.#apply('picture edit', session => { this.#releasePictureMirrors(session, i + 1, new Uint8Array(data)); replaceStoredPicture(session, i + 1, data); })))));
	}
	/** Names in the font collection. Formatting with another name adds it. */
	get fonts(): readonly string[] { return this.#list('fonts', () => [...readFonts(this.#readSession().document).values()]); }

	/** Named selections of slides that can be shown on their own. */
	get customShows(): readonly PptCustomShow[] {
		return this.#list('shows', () => {
			const byId = new Map(this.slides.map(slide => [slide.slideId, slide]));
			return readNamedShows(this.#readSession().document).map(({ name, slideIds }) => Object.freeze({ name, slides: Object.freeze(slideIds.flatMap(id => byId.get(id) ?? [])) }));
		});
	}
	/** Create a custom show, or replace the slides of the one with this name. A slide can appear more than once. */
	setCustomShow(name: string, slides: readonly PptSlide[]): void {
		const own = this.slides;
		if (slides.some(slide => !own.includes(slide))) throw new UnsupportedOle2EditError('A custom show needs slides of this presentation');
		const ids = slides.map(slide => slide.slideId);
		this.#apply('custom show edit', session => writeNamedShow(session, name, ids));
	}
	removeCustomShow(name: string): void { this.#apply('custom show edit', session => writeNamedShow(session, name, null)); }

	/** Add a slide, at the end unless `index` is given. It is blank unless a `layout` from
	 * `pptSlideLayouts()` gives it empty placeholders, and follows the master of the last
	 * slide unless `masterId` is given. */
	addSlide(options: { readonly index?: number; readonly masterId?: number; readonly layout?: PptSlideLayout } = {}): PptSlide {
		const persistId = this.#apply('slide edit', session => {
			const last = this.#current().slides.at(-1), masters = listEntries(session.document, LIST_MASTERS);
			const master = options.masterId ?? (last ? masterIdOf(session.read(last.persistId)) : masters[0]?.id);
			const layout = options.layout ?? 'blank';
			return addSlide(session, { masterId: master ?? refuse('Presentation has no master'), exact: options.masterId !== undefined || options.layout === undefined, layout }, options.index);
		});
		return this.#slideAt(persistId);
	}
	/** Rewrite the file with only its live objects and pictures. This drops the save
	 * history, including text and slides that were replaced or deleted. */
	compact(): void {
		const revision = this.revision;
		let bytes: Uint8Array;
		try {
			const session = this.#newSession();
			const gone = this.#unreachable(session);
			dropUnusedPictures(session, [...session.pkg.directory.keys()].filter(id => !gone.has(id)).map(id => session.pkg.object(id)));
			packPictures(session);
			const pictures = session.pictures;
			bytes = new PptPackage(session.commit(session.pkg.baseline)).compact(this.#unreachable(session), pictures.length ? pictures : undefined);
			readModel(bytes);
		} catch (error) { throw new UnsupportedOle2EditError(message(error)); }
		if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during compaction');
		this.commitBytes(bytes); this.#baseline = undefined;
	}

	#vba: VbaDocument | undefined;
	/** The macro project of the presentation. Its macros are text here and never run. */
	get vba(): VbaDocument {
		return this.#vba ??= pptVba({ read: () => this.#readSession(), edit: change => this.#apply('macro edit', change), properties: () => this.documentProperties });
	}

	#unreachable(session: EditSession): Set<number> {
		// Deleted slides keep their entry in the persist directory of earlier saves.
		const live = new Set<number>([...this.#current().slides.map(slide => slide.persistId), ...[0, 1, 2].flatMap(kind => listEntries(session.document, kind).map(entry => entry.persistId))]);
		const removed = new Set<number>(unusedStorages(session));
		for (const id of session.pkg.directory.keys()) {
			const type = session.pkg.object(id).type;
			if ((type === 0x03ee || (type === 0x03f0 && !listMasters(session.pkg).some(master => master.persistId === id))) && !live.has(id)) removed.add(id);
		}
		return removed;
	}

	#handle<T>(key: string, create: () => T): T {
		let handle = this.#handles.get(key) as T | undefined;
		if (!handle) { handle = create(); this.#handles.set(key, handle); }
		return handle;
	}
	#list<T>(key: string, build: () => T[]): readonly T[] {
		if (this.#lists?.revision !== this.revision) this.#lists = { revision: this.revision, values: new Map() };
		let list = this.#lists.values.get(key) as readonly T[] | undefined;
		if (!list) { list = Object.freeze(build()); this.#lists.values.set(key, list); }
		return list;
	}
	#current(): PptModel {
		if (this.#model.revision !== this.revision) {
			const revision = this.revision, bytes = this.getBytes();
			let value: PptModel;
			try { value = readModel(bytes); } catch (error) { throw new UnsupportedOle2EditError(message(error)); }
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during model read');
			this.#model = { revision, value };
		}
		return this.#model.value;
	}
	/** Shared read-only view of the current records. */
	#readSession(): EditSession {
		if (this.#reader?.revision !== this.revision) {
			const revision = this.revision, session = this.#newSession();
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during model read');
			this.#reader = { revision, session };
		}
		return this.#reader.session;
	}
	#newSession(): EditSession { return new EditSession(new PptPackage(this.getBytes()), this.#mirrorPolicy === 'discard', this.#mirrorPolicy === 'update'); }
	#view<T>(read: (session: EditSession) => T): T {
		try { return read(this.#readSession()); }
		catch (error) { throw error instanceof PptEditRefusal || error instanceof PptParseError ? new UnsupportedOle2EditError(error.message) : error; }
	}
	/** Run one edit on a private copy, check the result, and only then adopt it. */
	#apply<T>(what: string, change: (session: EditSession) => T): T {
		const revision = this.revision;
		let result: T, bytes: Uint8Array, model: PptModel;
		const baseline = this.#baseline?.revision === revision ? this.#baseline.value : undefined;
		let start: PptBaseline;
		try {
			const session = this.#newSession();
			start = baseline ?? session.pkg.baseline;
			const follow = followControls(session);
			result = change(session);
			follow();
			if (session.updateMirrors) {
				syncCopies(session, new PptPackage(session.pkg.baseline.bytes), (found, persistId) => shapeLineage(session, persistId, found));
				redrawStandIns(session, new PptPackage(session.pkg.baseline.bytes), persistId => sheetScheme(session, persistId), this.fallbackPicture);
			}
			if (!session.discardMirrors) syncTimings(session, () => new PptPackage(session.pkg.baseline.bytes));
			bytes = settleProject(session, session.commit(start));
			model = readModel(bytes);
			const check = new PptPackage(bytes);
			for (const [id, node] of session.changes) {
				const expected = encodeNode(node), actual = encodeNode(check.object(id));
				if (expected.length !== actual.length || expected.some((value, i) => value !== actual[i])) throw new PptParseError('Edited record failed candidate validation');
			}
		} catch (error) {
			if (this.revision !== revision) throw new UnsupportedOle2EditError(`Document changed during ${what}`);
			if (error instanceof PptEditRefusal || error instanceof PptParseError) throw new UnsupportedOle2EditError(error.message);
			throw error;
		}
		if (this.revision !== revision) throw new UnsupportedOle2EditError(`Document changed during ${what}`);
		this.commitBytes(bytes);
		if (this.revision !== revision) {
			this.#model = { revision: this.revision, value: model };
			this.#baseline = { revision: this.revision, value: start };
		}
		return result;
	}
	/** Adopt a fixed-slot patch, which does not move anything. */
	#adopt(bytes: Uint8Array): void {
		const revision = this.revision, baseline = this.#baseline, value = readModel(bytes);
		this.commitBytes(bytes);
		this.#model = { revision: this.revision, value };
		if (baseline?.revision === revision) this.#baseline = { revision: this.revision, value: baseline.value };
	}

	#slideAt(persistId: number): PptSlide {
		const slide = this.slides.find(item => item.persistId === persistId);
		if (!slide) throw new UnsupportedOle2EditError('PPT slide identity no longer matches');
		return slide;
	}
	#slide(sheet: SheetRecord): PptSlide {
		const { id, persistId } = sheet;
		return this.#handle(`slide:${persistId}:${id}`, () => {
			const current = () => {
				const found = this.#current().slides.filter(slide => slide.persistId === persistId && slide.id === id);
				if (found.length !== 1) throw new UnsupportedOle2EditError('PPT slide identity no longer matches');
				return found[0]!;
			};
			const shapeById = (shapeId: number) => this.#shapes(current()).find(shape => shape.shapeId === shapeId)!;
			const host: SlideHost = {
				texts: () => this.#texts(current()), shapes: () => this.#shapes(current()),
				notes: () => { current(); return this.#notes(id, persistId); },
				view: readSlide => { current(); return this.#view(readSlide); },
				edit: (what, change) => { current(); this.#apply(what, change); },
				masterId: () => { current(); return this.#view(session => masterIdOf(session.read(persistId))); },
				index: () => this.#current().slides.indexOf(current()),
				move: index => { current(); this.#apply('slide edit', session => moveSlide(session, persistId, index)); },
				remove: () => { current(); this.#apply('slide edit', session => deleteSlide(session, persistId)); },
				duplicate: index => { current(); return this.#slideAt(this.#apply('slide edit', session => duplicateSlide(session, persistId, index))); },
				add: (create, { bounds, text = '', name }) => {
					current();
					const shapeId = this.#apply('shape edit', session => {
						if (typeof text !== 'string') refuse('Shape text must be a string');
						checkText(text);
						if (name !== undefined) checkName(name);
						if (bounds && !(bounds.width > 0 && bounds.height > 0)) refuse('Geometry must use integer master units and positive extents');
						return create(session);
					});
					return shapeById(shapeId);
				},
				group: (shapes, name) => {
					current();
					if (shapes.some(shape => shape.persistId !== persistId)) throw new UnsupportedOle2EditError('Only shapes of the same slide or group can be grouped');
					return shapeById(this.#apply('shape edit', session => groupShapes(session, persistId, shapes.map(shape => shape.shapeId), name === undefined ? undefined : checkName(name))));
				},
				fallback: () => this.fallbackPicture,
				createNotes: text => {
					current();
					this.#apply('notes edit', session => { if (typeof text !== 'string') refuse('Notes text must be a string'); checkText(text); createNotes(session, persistId, text); });
					const { notes, diagnostic } = this.#notes(id, persistId);
					if (!notes) throw new UnsupportedOle2EditError(diagnostic ?? 'Notes were not created');
					return notes;
				},
			};
			return new PptSlide(id, persistId, [], [], undefined, undefined, host);
		});
	}
	/** Notes pages and masters are read on demand. */
	#sheet(id: number, persistId: number): SheetRecord {
		if (this.#sheets?.revision !== this.revision) this.#sheets = { revision: this.revision, byId: new Map() };
		let sheet = this.#sheets.byId.get(persistId);
		if (!sheet) { sheet = this.#view(session => readSheet(session.pkg, id, persistId)); this.#sheets.byId.set(persistId, sheet); }
		return sheet;
	}
	#findSheet(id: number, persistId: number): SheetRecord {
		return this.#current().slides.find(slide => slide.persistId === persistId) ?? this.#sheet(id, persistId);
	}
	#record(id: number, persistId: number, key: string): TextRecord {
		const record = this.#findSheet(id, persistId).byKey.get(key);
		if (!record) throw new UnsupportedOle2EditError('PPT text identity no longer matches or is ambiguous');
		return record;
	}

	#texts(sheet: SheetRecord): readonly PptText[] {
		return this.#list(`texts:${sheet.persistId}`, () => sheet.texts.map(record => this.#handle(`text:${sheet.id}:${record.key}`, () => {
			const { id, persistId } = sheet, find = () => this.#record(id, persistId, record.key);
			const host = this.#textHost(record.ref, () => { const now = find(); return { ...now.atom, index: now.index }; }, value => this.#editText(find(), value));
			return new PptText({ slideId: id, persistId, textIndex: record.index }, record.atom, (_node, value) => host.setText(value), undefined, undefined, host);
		})));
	}
	#textHost(ref: TextRef, atom: TextHost['atom'], setText: (value: string) => void): TextHost {
		const edit = (what: string, change: (session: EditSession, target: TextTarget) => void) => { atom(); this.#apply(what, session => {
			const target = locateText(session, ref, true);
			change(session, target); commitText(session, target);
			if (target.found && session.dirty) session.releaseMirrors(target.found, TEXT_MIRROR);
		}); };
		let formats: { revision: number; value: TextFormats } | undefined;
		return {
			atom, setText,
			replace: (start, end, text, options) => edit('text edit', (_session, target) => target.body.replace(start, end, text, options)),
			edit: (what, change) => edit(what, (session, target) => change(target.body, session)),
			fields: () => { atom(); return this.#view(session => Object.freeze(locateText(session, ref, false).body.fields())); },
			links: () => { atom(); return this.#view(session => Object.freeze(readTextLinks(session.document, locateText(session, ref, false).body))); },
			runs: () => this.#readRuns(ref, atom()),
			writeRun: (index, run, value) => this.#editRun(ref, atom(), index, run, value, change => edit('character formatting edit', (session, target) => formatCharacters(session, target, run.start, run.start + run.rawCount, change, true))),
			formats: () => {
				if (formats?.revision !== this.revision) { atom(); formats = { revision: this.revision, value: this.#view(session => new TextFormats(session, locateText(session, ref, false))) }; }
				return formats.value;
			},
			formatCharacters: (start, end, change, keepRuns) => edit('character formatting edit', (session, target) => formatCharacters(session, target, start, end, change, keepRuns)),
			formatParagraphs: (start, end, change) => edit('paragraph formatting edit', (session, target) => formatParagraphs(session, target, start, end, change)),
		};
	}
	#readRuns(ref: TextRef, atom: PptTextAtom): PptTextRunRecord {
		if (this.#runsCache?.revision !== this.revision) {
			const revision = this.revision, byOffset = new Map<string, PptTextRunRecord>();
			for (const record of readPptCharacterRuns(this.getBytes())) byOffset.set(`${record.persistId}:${record.headerOffset}`, record);
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during character formatting read');
			this.#runsCache = { revision, byOffset };
		}
		const key = `${ref.persistId}:${atom.headerOffset}`;
		let record = this.#runsCache.byOffset.get(key);
		if (!record) {
			// Masters and notes pages are outside the slide run reader.
			const base = { slideId: ref.slideId, persistId: ref.persistId, headerOffset: atom.headerOffset, text: atom.text };
			try {
				const session = this.#readSession(), { styleOffset } = locateText(session, ref, false).body;
				record = styleOffset === undefined ? { ...base, status: 'absent', runs: [] } : { ...base, status: 'decoded', runs: readPptStyleRuns(session.pkg.stream, styleOffset, atom.text.length) };
			} catch (error) { record = { ...base, status: 'unsupported', diagnostic: message(error), runs: [] }; }
			this.#runsCache.byOffset.set(key, record);
		}
		return record;
	}
	#editRun(ref: TextRef, atom: PptTextAtom, index: number, run: PptCharacterRunRecord, fontSizePoints: number | undefined, general: (change: PptCharacterChange) => void): void {
		if (fontSizePoints === run.directFontSizePoints) return;
		const revision = this.revision;
		// An existing literal size keeps every other byte of the file.
		const result = editPptCharacterFontSize(this.getBytes(), { slideId: ref.slideId, persistId: ref.persistId, headerOffset: atom.headerOffset,
			runOffset: run.runOffset, styleHeaderOffset: run.styleHeaderOffset, start: run.start, end: run.end,
			expectedFontSizePoints: run.directFontSizePoints, fontSizePoints });
		if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during character formatting edit');
		if (result.status === 'edited') this.#adopt(result.bytes);
		else if (result.status === 'unsupported') general({ fontSizePoints: fontSizePoints ?? null });
	}
	#editText(record: TextRecord, value: string): void {
		const { atom, ref, index } = record;
		if (value === atom.text) return;
		const slides = this.#current().slides, slideIndex = slides.findIndex(slide => slide.persistId === ref.persistId);
		const shared = slides.reduce((count, slide) => count + slide.texts.filter(text => text.atom.headerOffset === atom.headerOffset).length, 0) !== 1;
		if (slideIndex >= 0 && !shared && value.length === atom.text.length) {
			const revision = this.revision, result = editPptSlideText(this.getBytes(), { slideIndex, textIndex: index, expectedText: atom.text, text: value });
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during text edit');
			if (result.status === 'edited') { this.#adopt(result.bytes); return; }
		}
		this.#setText(ref, value);
	}
	#setText(ref: TextRef, value: string): void {
		this.#apply('text edit', session => {
			const target = locateText(session, ref, true);
			if (target.found) session.releaseMirrors(target.found, TEXT_MIRROR);
			target.body.setText(value); commitText(session, target);
		});
	}

	#notes(slideId: number, slidePersistId: number): { notes?: PptNotes; diagnostic?: string } {
		const { notes, notesDiagnostic } = this.#current();
		if (notesDiagnostic) return { diagnostic: notesDiagnostic };
		const record = notes.find(note => note.slideId === slideId && note.slidePersistId === slidePersistId);
		if (!record) return {};
		// Texts are fixed per handle, so a page with other texts gets a new one.
		const shape = record.texts.map(text => text.shapeId).join();
		return { notes: this.#handle(`notes:${record.persistId}:${record.notesId}:${shape}`, () => new PptNotes(record, record.texts.map((atom, index) => {
			const read = () => this.#readNote(record, atom, index);
			const setText = (value: string) => this.#editNote(record, read(), value);
			return new PptNoteText(atom, read, setText, this.#textHost({ slideId: record.notesId, persistId: record.persistId, shapeId: atom.shapeId }, () => ({ ...read(), index }), setText));
		}), () => this.#shapes(this.#sheet(record.notesId, record.persistId)))) };
	}
	#readNote(original: PptSlideNotes, atom: PptNoteTextAtom, index: number): PptNoteTextAtom {
		const { notes, notesDiagnostic } = this.#current();
		if (notesDiagnostic) throw new UnsupportedOle2EditError(notesDiagnostic);
		const page = notes.filter(note => note.slideId === original.slideId && note.slidePersistId === original.slidePersistId && note.notesId === original.notesId && note.persistId === original.persistId);
		const text = page.length === 1 ? page[0]!.texts[index] : undefined;
		if (!text || text.shapeId !== atom.shapeId || text.placeholderId !== atom.placeholderId) throw new UnsupportedOle2EditError('PPT notes identity no longer matches or is ambiguous');
		const shape = this.#sheet(original.notesId, original.persistId).shapes.find(item => item.shapeId === text.shapeId);
		return { ...text, editRefusal: page[0]!.texts.filter(item => item.shapeId === text.shapeId).length > 1 ? 'Ambiguous notes text slot'
			: shape?.mirrored && this.#mirrorPolicy === 'refuse' ? 'Notes have an OOXML mirror' : undefined };
	}
	#editNote(note: PptSlideNotes, atom: PptNoteTextAtom, text: string): void {
		if (text === atom.text) return;
		if (atom.editRefusal) throw new UnsupportedOle2EditError(atom.editRefusal);
		if (text.length === atom.text.length) {
			const revision = this.revision, result = editPptNotesText(this.getBytes(), { slideId: note.slideId, slidePersistId: note.slidePersistId, notesId: note.notesId, persistId: note.persistId,
				shapeId: atom.shapeId, expectedHeaderOffset: atom.headerOffset, expectedText: atom.text, text });
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during notes edit');
			if (result.status === 'edited') { this.#adopt(result.bytes); return; }
		}
		this.#setText({ slideId: note.notesId, persistId: note.persistId, shapeId: atom.shapeId }, text);
	}

	#shapes(sheet: SheetRecord): readonly PptShape[] {
		return this.#list(`shapes:${sheet.persistId}`, () => {
			const seen = new Map<number, number>();
			return sheet.shapes.map(record => {
				const copy = seen.get(record.shapeId) ?? 0; seen.set(record.shapeId, copy + 1);
				return this.#handle(`shape:${sheet.id}:${sheet.persistId}:${record.shapeId}:${copy}`, () => this.#shape(sheet.id, sheet.persistId, record));
			});
		});
	}
	#shape(id: number, persistId: number, original: PptShapeRecord): PptShape {
		const { shapeId } = original;
		const read = () => this.#readShape(id, persistId, shapeId);
		const edit: ShapeHost['edit'] = (what, change) => {
			const record = read();
			if (record.structureRefusal) throw new UnsupportedOle2EditError(record.structureRefusal);
			this.#apply(`${what.toLowerCase()} edit`, session => {
				const found = findShape(session.edit(persistId, 'Slide'), shapeId);
				change(found, session);
				if (session.dirty) session.releaseMirrors(found, 'Shape has an OOXML metroBlob mirror');
			});
		};
		const textRef = () => this.#view(session => shapeTextRef(session, id, persistId, shapeId));
		const host: ShapeHost = {
			texts: () => { const record = read(), texts = this.#texts(this.#findSheet(id, persistId)); return this.#list(`shapetexts:${persistId}:${shapeId}`, () => record.textIndexes.map(index => texts[index]!)); },
			view: readFound => { read(); return this.#view(session => readFound(findShape(session.read(persistId), shapeId), session)); },
			edit,
			editable: () => this.#mirrorPolicy !== 'refuse',
			text: () => { read(); const held = this.#view(session => heldText(session, findShape(session.read(persistId), shapeId).shape)); if (held !== undefined) return held; const ref = textRef(); return ref && this.#view(session => locateText(session, ref, false).body.text); },
			setText: value => {
				if (host.view((found, session) => heldText(session, found.shape)) !== undefined) {
					if (host.text() !== value) edit('Text', (found, session) => editCopy(session, found.shape, copy => copy.setText(value)));
					return;
				}
				const texts = host.texts();
				if (texts.length === 1) { texts[0]!.text = value; return; }
				const ref = textRef();
				if (ref) { if (host.text() !== value) this.#setText(ref, value); return; }
				this.#apply('text edit', session => {
					session.releaseMirrors(findShape(session.edit(persistId, 'Text owning'), shapeId), TEXT_MIRROR);
					addTextBody(session, persistId, shapeId);
					const target = locateText(session, { slideId: id, persistId, shapeId }, true);
					target.body.setText(value); commitText(session, target);
				});
			},
			remove: () => { read(); this.#apply('shape edit', session => deleteShape(session, persistId, shapeId)); },
			ungroup: () => {
				read();
				const ids = this.#apply('shape edit', session => {
					const found = findShape(session.read(persistId), shapeId), copy = hasMirror(found.shape) ? copyOf(found.shape) : undefined;
					if (copy?.kind !== 'group' || shapeFlags(found.shape) & FSP.group) return ungroupShape(session, persistId, shapeId);
					if (!session.updateMirrors) refuse("Group exists only in an OOXML copy, which needs ooxmlMirror: 'update'");
					return guarded(() => ungroupCopy(session, persistId, findShape(session.edit(persistId, 'Slide'), shapeId), copy, getComplexProp(found.shape, PROP.metroBlob)!, readTheme(session, persistId, sheetScheme(session, persistId)), this.fallbackPicture));
				});
				return Object.freeze(this.#shapes(this.#findSheet(id, persistId)).filter(shape => ids.includes(shape.shapeId)));
			},
			chain: (found, session) => shapeLineage(session, persistId, found),
			object: shape => {
				if (!host.view((found, session) => objectOf(session.document, found.shape))) return undefined;
				const node = (found: FoundShape, session: EditSession) => objectOf(session.document, found.shape) ?? refuse('Shape has no object');
				return this.#handle(`object:${persistId}:${shapeId}`, () => new PptObject(shape, {
					info: () => host.view((found, session) => describeObject(session, node(found, session))),
					file: () => host.view((found, session) => readObjectFile(session, node(found, session))),
					playback: () => host.view((found, session) => isMediaKind(kindOf(node(found, session))) ? readPlayback(session, persistId, found.shape) : undefined),
					setPlayback: change => edit('Playback', (found, session) => writePlayback(session, persistId, found.shape, change)),
					control: () => host.view((found, session) => readFormControl(session, node(found, session))),
					controlState: () => host.view((found, session) => readControlState(session, node(found, session))),
					setControlState: (state, preview) => edit('Control', (found, session) => {
						writeControlState(session, found.shape, state);
						if (preview) setBlip(session, found.shape, PROP.pictureIndex, addStoredPicture(session, new Uint8Array(preview)));
					}),
					setControl: (change, preview) => {
						const { width, height } = shape.absoluteBounds ?? shape.bounds ?? refuse('PPT shape has no decoded anchor');
						edit('Control', (found, session) => {
							const control = editFormControl(session, found.shape, change);
							const picture = preview ? new Uint8Array(preview) : drawControl(control, width / 8, height / 8);
							setBlip(session, found.shape, PROP.pictureIndex, addStoredPicture(session, picture));
						});
					},
					setPath: path => edit('Object', (found, session) => setObjectPath(session, found.shape, path)),
					replace: (data, { name, preview }) => edit('Object', (found, session) => {
						replaceObjectFile(session, found.shape, data, name);
						if (preview) setBlip(session, found.shape, PROP.pictureIndex, addStoredPicture(session, new Uint8Array(preview)));
					}),
				}));
			},
			chart: shape => {
				const node = (found: FoundShape, session: EditSession) => objectOf(session.document, found.shape);
				const program = () => host.view((found, session) => { const object = node(found, session); return object && chartProgram(object); });
				if (!program()) return undefined;
				return this.#handle(`chart:${persistId}:${shapeId}`, () => new PptChart(shape, {
					program: () => program() ?? refuse('Shape has no chart'),
					revision: () => this.revision,
					open: () => host.view((found, session) => openChart(session, node(found, session) ?? refuse('Shape has no chart'))),
					size: () => {
						const { width, height } = shape.absoluteBounds ?? shape.bounds ?? refuse('PPT shape has no decoded anchor');
						const natural = host.view((found, session) => metafileSize(session.document, session.pictures, getProp(found.shape, PROP.pictureIndex) ?? 0));
						return { width: width / 8, height: height / 8, natural };
					},
					store: (workbook, preview, revision) => {
						if (this.revision !== revision) refuse('Document changed during the chart edit');
						edit('Chart', (found, session) => storeChart(session, found.shape, workbook, preview));
					},
				}));
			},
			table: () => {
				if (!host.view(found => isTable(found.shape))) return undefined;
				return this.#handle(`table:${persistId}:${shapeId}`, () => new PptTable({
					read: view => host.view(found => view(readTable(found))),
					edit: change => { read(); this.#apply('table edit', session => editTable(session, persistId, shapeId, change)); },
					shapeOf: cell => this.#shapes(this.#findSheet(id, persistId)).find(shape => shape.shapeId === cellShapeId(cell))!,
					border: (grid, cell, side) => host.view((_found, session) => {
						const line = borderOf(grid, cell, side);
						if (!line) return undefined;
						const { chain, scheme } = host.chain({ shape: line, unit: line, parent: line, groups: [] }, session);
						return readLine(chain, scheme);
					}),
				}));
			},
			discardMirror: () => { read(); this.#apply('shape edit', session => { const { shape } = findShape(session.edit(persistId, 'Slide'), shapeId); if (hasMirror(shape)) removeMirror(shape); }); },
		};
		return new PptShape({ slideId: id, persistId }, original, [], read, value => this.#editShape(id, persistId, read(), value, edit), host);
	}
	#readShape(id: number, persistId: number, shapeId: number): PptShapeRecord {
		const sheet = this.#findSheet(id, persistId), matches = sheet.id === id ? sheet.shapes.filter(shape => shape.shapeId === shapeId) : [];
		if (matches.length !== 1) throw new UnsupportedOle2EditError('PPT shape identity no longer matches or is ambiguous');
		return matches[0]!;
	}
	#editShape(slideId: number, persistId: number, current: PptShapeRecord, value: PptShapeBounds, edit: ShapeHost['edit']): void {
		const revision = this.revision;
		if (!current.anchor?.bounds) throw new UnsupportedOle2EditError('PPT shape has no decoded anchor');
		if (!value) throw new UnsupportedOle2EditError('Missing replacement or expected geometry');
		// Caller objects can contain accessors; every check must see one value.
		const bounds = { x: value.x, y: value.y, width: value.width, height: value.height };
		if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during the geometry edit');
		const old = current.anchor.bounds;
		if (bounds.x === old.x && bounds.y === old.y && bounds.width === old.width && bounds.height === old.height) return;
		if (current.parentGroupId !== undefined) this.#view(session => keepTable(findShape(session.read(persistId), current.shapeId), 'moved or resized'));
		if (!current.geometryRefusal) {
			const result = editPptShapeBounds(this.getBytes(), { slideId, persistId, shapeId: current.shapeId, expectedHeaderOffset: current.headerOffset, expectedBounds: old, bounds });
			if (this.revision !== revision) throw new UnsupportedOle2EditError('Document changed during the geometry edit');
			if (result.status === 'edited') { this.#adopt(result.bytes); return; }
		}
		edit('Geometry', found => {
			// Only a line can be flat.
			const flat = (shapeFlags(found.shape) & FSP.connector) !== 0 || current.shapeType === 20;
			if (!(flat ? bounds.width >= 0 && bounds.height >= 0 : bounds.width > 0 && bounds.height > 0)) refuse('Geometry must use integer master units and positive extents');
			writeAnchor(found.shape, bounds, found.groups.length > 0);
		});
	}
	/** Shapes that show a stored picture and carry an OOXML copy with the old image. */
	#releasePictureMirrors(session: EditSession, index: number, data: Uint8Array): void {
		const sheets = [...this.#current().slides.map(slide => ({ id: slide.id, persistId: slide.persistId })), ...listMasters(session.pkg)];
		for (const { id, persistId } of sheets) for (const shape of this.#findSheet(id, persistId).shapes) {
			if (!shape.mirrored || !shape.propertyIds.includes(PROP.pictureIndex)) continue;
			const found = findShape(session.read(persistId), shape.shapeId);
			if (getProp(found.shape, PROP.pictureIndex) !== index) continue;
			const edited = findShape(session.edit(persistId, 'Slide'), shape.shapeId);
			if (!session.updateMirrors) session.releaseMirrors(edited, 'Shape has an OOXML metroBlob mirror');
			else if (edited.groups.some(group => hasMirror(group)) || !editCopy(session, edited.shape, copy => copy.setPicture(data))) refuse('Shape has an OOXML metroBlob mirror');
		}
	}
}
