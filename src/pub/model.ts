/** Page, shape and table handles of a publication. Positions are in points. */

import { readDesignObject, readDesignPart, readNavigationBar, setDesignObject, setDesignPart, type PubDesignObject, type PubDesignObjectChange, type PubDesignPart, type PubMonth } from './design-objects.js';
import { addHtmlFragment, isHtmlFragment, readFormSettings, readHtml, setFormSettings, setHtml, type PubFormSettings, type PubFormSettingsChange } from './web-parts.js';
import { addMergeArea, addMergePicture, addToArea, areaItems, areaRepeat, removeArea, setMergeColumn, takeFromArea } from './merge-area.js';
import { mergeColumns } from './merge-source.js';
import { readPicture } from '../ppt/edit/pictures.js';
import { presetName } from '../ppt/edit/shape-presets.js';
import { getProp, getTextProp, PROP, setProps, setTextProp } from '../ppt/edit/shape-props.js';
import { adjustmentProps, readAdjustments, readCrop, writeCrop, type PptCrop } from '../ppt/edit/shape-insert.js';
import type { PptPathCommand } from '../ppt/edit/geometry.js';
import { readWordArt, writeWordArt, type PptWordArt, type PptWordArtChange } from '../ppt/edit/word-art.js';
import { readFill, readLine, writeLine, type PptFillChange, type PptFillFormat, type PptLineChange, type PptLineFormat } from '../ppt/edit/shape-format.js';
import { setCalendarMonth, type PubCalendarOptions } from './calendar.js';
import { inlineShapesOf, leaveText, moveOutOfText, readInlinePlace, setInlineAlignment, type PubInlineAlignment, type PubInlinePlace } from './inline-shapes.js';
import { addNavigationBar, type PubNavigationBarOptions } from './navigation-bars.js';
import { readShapeLink, setShapeLink, type PubShapeLink } from './shape-link.js';
import { addDesign, designOf, redrawDesign, type PubDesignChoice, type PubDesignOptions, type PubNewDesignOptions, type Redraw } from './redraw-design.js';
import { isGroupObject, objectOwner, objectType, PO } from './contents.js';
import type { ArtNode } from './escher.js';
import { fieldOf, FT, longField, numberOf, textField, textOf, withField, wordField } from './fields.js';
import { setFill } from './fill.js';
import { frameOf, pageTurn, setFrame, setRotation, setTurn, shapeType, shownAngle, type Rect } from './geometry.js';
import { refusePub } from './refusal.js';
import { ignoresMaster, isGroup, PAGE, pageName, schemeOf, type PageRecord, type PubPageKind, type PubSession, type ShapeRecord } from './session.js';
import { SHAPE } from './shape-fields.js';
import { addLine, addPicture, addPresetShape, addTable, addTextBox, deleteShape, group, isMergeArea, replacePicture, restack, setFields, ungroup, type Point } from './edit-shapes.js';
import { addFreeform, addWordArt, pathOf, setPath } from './drawn-shapes.js';
import { addFormControl, readFormControl, setFormControl, type PubFormControl, type PubFormControlChange, type PubFormControlType } from './form-controls.js';
import { addOleObject, readOleObject, replaceObjectFile, setObjectPath, type NewOleObject, type PubEmbeddedObject } from './ole-objects.js';
import {
	readBorderArt, readPictureFormat, readWrapDistances, setBorderArt, setPictureFormat, setWrapDistances,
	type PubBorderArt, type PubBorderArtChange, type PubPictureFormat, type PubPictureFormatChange, type PubWrapDistances,
} from './shape-effects.js';
import { read3d, set3d, type Pub3d, type Pub3dChange } from './shape-3d.js';
import { readGlow, readReflection, readSoftEdge, setGlow, setReflection, setSoftEdge, type PubGlow, type PubGlowChange, type PubReflection, type PubReflectionChange } from './shape-glow.js';
import { readSideLines, writeSideLines, type PubSideLines } from './side-lines.js';
import { readShadow, setShadow, type PubShadow, type PubShadowChange } from './shape-shadow.js';
import { linkFrames, unlinkFrames } from './edit-frames.js';
import { deleteBackground, deletePage, duplicatePage, ensureBackground, isMasterHalf, movePage, PAGE_NAME, renameMaster, setMaster } from './edit-pages.js';
import { withoutLayout } from './layout.js';
import { readLayoutGuides, setLayoutGuides, type PubLayoutGuides, type PubLayoutGuidesChange } from './layout-guides.js';
import { sizeInFrame, storeSizes } from './shown-size.js';
import { readHyphenation, readTextFit, setHyphenation, setTextFit, type PubTextFit } from './text-fit.js';
import type { PubMeasureOptions, PubTextMeasure, PubTextSize } from './text-measure.js';
import { PubText, type PubHost } from './text-model.js';
import { PubTable } from './table-model.js';

const EMU = 12700;
const toPoints = (value: number): number => Math.round((value / EMU) * 1000) / 1000;
const toEmu = (value: number): number => {
	if (typeof value !== 'number' || !Number.isFinite(value)) refusePub('Positions and sizes must be finite numbers');
	return Math.round(value * EMU);
};
const emuRect = (rect: PubRect): Rect => ({ x: toEmu(rect.x), y: toEmu(rect.y), width: toEmu(rect.width), height: toEmu(rect.height) });

/** Points from the top left corner of the page, before rotation. */
export interface PubRect {
	readonly x: number;
	readonly y: number;
	readonly width: number;
	readonly height: number;
}
export type PubFill = PptFillFormat;
export type PubFillChange = PptFillChange;
export type PubLine = PptLineFormat;
export type PubLineChange = PptLineChange;
export type PubCrop = PptCrop;
/** One step of a freeform outline, in points on the page. */
export type PubPathCommand = PptPathCommand;
export type PubWordArt = PptWordArt;
export type PubWordArtChange = PptWordArtChange;
/** `object` is an embedded or linked file, `mergeArea` the part of a page that a catalogue merge repeats, `htmlFragment` code for a web page. */
export type PubShapeType = 'textBox' | 'shape' | 'picture' | 'line' | 'group' | 'table' | 'wordArt' | 'object' | 'formControl' | 'mergeArea' | 'htmlFragment' | 'other';
export type PubWrap = 'none' | 'square' | 'tight' | 'through' | 'topAndBottom';
export type PubWrapSide = 'both' | 'left' | 'right' | 'largest';
export type PubVerticalAlignment = 'top' | 'middle' | 'bottom';
export interface PubMargins {
	readonly left: number;
	readonly top: number;
	readonly right: number;
	readonly bottom: number;
}
export interface PubPicture {
	readonly format: string;
	readonly data: Uint8Array;
	/** Path or name of the inserted file, as stored. */
	readonly fileName?: string;
}

/** Type of a shape record, before its Publisher object is considered. */
const ART_TYPE = { textBox: 202, wordArtFirst: 136, wordArtLast: 175, line: 20, connectorFirst: 32, connectorLast: 40 } as const;
const MARGIN_PROPS = [PROP.marginLeft, PROP.marginTop, PROP.marginRight, PROP.marginBottom] as const;
/** Margin of a text box that states none. */
const DEFAULT_MARGINS = [91440, 45720, 91440, 45720];
/** The stored spacing is twice what Publisher shows. */
export const COLUMN_PROPS = { count: 0x8c, spacing: 0x8d } as const;
const WRAPS: readonly PubWrap[] = ['none', 'square', 'tight', 'through'];
/** Text turned by a quarter: field and property. */
const DOWNWARD = 2;
const TEXT_FLOW = 0x88;
const SIDES: readonly PubWrapSide[] = ['both', 'left', 'right', 'largest'];
const WRAP_NEITHER_SIDE = 4;
const WRAP_SET = 0x100;
const VERTICAL: readonly PubVerticalAlignment[] = ['top', 'middle', 'bottom'];

export class PubShape {
	readonly #host: PubHost;
	/** Stays the same while the shape exists; Publisher reports the same number. */
	readonly id: number;
	/** @internal */
	constructor(host: PubHost, id: number) {
		this.#host = host;
		this.id = id;
		Object.freeze(this);
	}
	#read<T>(read: (found: ShapeRecord, session: PubSession) => T): T {
		const session = this.#host.view();
		return read(session.shape(this.id), session);
	}
	#edit<T>(change: (session: PubSession, found: ShapeRecord) => T): T {
		return this.#host.edit((session) => change(session, session.shape(this.id)));
	}
	#field(id: number): number | undefined {
		return this.#read((_found, session) => numberOf(session.fields(this.id), id));
	}
	get type(): PubShapeType {
		return this.#read((found, session) => {
			const object = objectType(session.object(this.id));
			if (object === PO.table) return 'table';
			if (isMergeArea(found)) return 'mergeArea';
			if (isGroupObject(session.object(this.id)) || isGroup(found.unit)) return 'group';
			if (object === PO.control) return 'formControl';
			const type = shapeType(found.shape);
			if (type >= ART_TYPE.wordArtFirst && type <= ART_TYPE.wordArtLast) return 'wordArt';
			if (object === PO.line) return type === ART_TYPE.line || (type >= ART_TYPE.connectorFirst && type <= ART_TYPE.connectorLast) ? 'line' : 'shape';
			if (object !== PO.shape) return 'other';
			if (fieldOf(session.fields(this.id), SHAPE.ole)) return 'object';
			if (isHtmlFragment(found.shape)) return 'htmlFragment';
			if (getProp(found.shape, PROP.pictureIndex)) return 'picture';
			return type === ART_TYPE.textBox ? 'textBox' : 'shape';
		});
	}
	/** Name of the drawn form, such as `ellipse` or `freeform`; undefined for one without a name. */
	get presetType(): string | undefined {
		return this.#read((found) => presetName(shapeType(found.shape)));
	}
	/** Name given to the shape; undefined when Publisher makes one up. */
	get name(): string | undefined {
		return this.#read((found) => getTextProp(found.shape, PROP.name) || undefined);
	}
	set name(value: string | undefined) {
		this.#text(PROP.name, value, 'Name');
	}
	get alternativeText(): string | undefined {
		return this.#read((found) => getTextProp(found.shape, PROP.description) || undefined);
	}
	set alternativeText(value: string | undefined) {
		this.#text(PROP.description, value, 'Alternative text');
	}
	#text(id: number, value: string | undefined, what: string): void {
		if (value !== undefined && (typeof value !== 'string' || value.length > 4096 || /\p{Cc}/u.test(value.replace(/[\r\n\t]/gu, ''))))
			refusePub(`${what} must be text of at most 4096 characters`);
		this.#edit((_session, { shape }) => (value ? setTextProp(shape, id, value) : setProps(shape, new Map([[id, undefined]]))));
	}
	/** Page or master page the shape is on. */
	get pageId(): number {
		return this.#read((_found, session) => {
			let owner = objectOwner(session.object(this.id));
			for (let depth = 0; owner !== undefined && depth < 64; depth++) {
				if (objectType(session.object(owner)) === PO.page) return owner;
				owner = objectOwner(session.object(owner));
			}
			return refusePub('The shape has no page');
		});
	}
	get frame(): PubRect {
		return this.#read((found, session) => {
			const rect = boundsOf(session, found);
			return Object.freeze({ x: toPoints(rect.x), y: toPoints(rect.y), width: toPoints(rect.width), height: toPoints(rect.height) });
		});
	}
	set frame(value: PubRect) {
		this.setFrame(value);
	}
	/** Move or resize; members left out keep their value. */
	setFrame(change: Partial<PubRect>): void {
		this.#edit((session, found) => {
			const old = boundsOf(session, found);
			const pick = (key: keyof PubRect): number => (change[key] === undefined ? old[key] : toEmu(change[key]));
			const next = { x: pick('x'), y: pick('y'), width: pick('width'), height: pick('height') };
			const resized = Math.round(old.width) !== next.width || Math.round(old.height) !== next.height;
			if (resized && this.type === 'table') refusePub('Use the row and column sizes to resize a table');
			setFrame(session, found, next);
			if (resized) this.#resize(session, next);
		});
	}
	#resize(session: PubSession, { width, height }: Rect): void {
		setFields(session, this.id, (fields) => {
			const sized = fieldOf(fields, SHAPE.width) ? withField(fields, SHAPE.width, longField(SHAPE.width, Math.round(width))) : fields;
			return fieldOf(fields, SHAPE.height) ? withField(sized, SHAPE.height, longField(SHAPE.height, Math.round(height))) : sized;
		});
		session.quill = withoutLayout(session.quill);
	}
	/** Clockwise, 0 up to 360, as seen on the page: the rotation of a group counts for its shapes. */
	get rotationDegrees(): number {
		return this.#read((found, session) => shownAngle(pageTurn(session, found)));
	}
	set rotationDegrees(value: number) {
		this.#edit((session, found) => {
			setRotation(session, found, value);
		});
	}
	/** Flipping mirrors what is seen, so a turned shape is turned the other way afterwards. */
	get flipHorizontal(): boolean {
		return this.#read((found, session) => pageTurn(session, found).horizontal);
	}
	set flipHorizontal(value: boolean) {
		this.#flip('horizontal', value);
	}
	get flipVertical(): boolean {
		return this.#read((found, session) => pageTurn(session, found).vertical);
	}
	set flipVertical(value: boolean) {
		this.#flip('vertical', value);
	}
	#flip(axis: 'horizontal' | 'vertical', value: boolean): void {
		if (typeof value !== 'boolean') refusePub('Flip must be true or false');
		this.#edit((session, found) => {
			setTurn(session, found, { ...pageTurn(session, found), [axis]: value });
		});
	}
	/** Shapes of a group, back to front. */
	get children(): readonly PubShape[] {
		return this.#read((found, session) =>
			Object.freeze(isGroup(found.unit) ? session.shapesOf(this.id).map((shape) => new PubShape(this.#host, shape.handle)) : []),
		);
	}
	/** Group the shape belongs to. */
	get parentId(): number | undefined {
		return this.#read((_found, session) => {
			const owner = objectOwner(session.object(this.id))!;
			return isGroupObject(session.object(owner)) ? owner : undefined;
		});
	}
	/** Position in the stacking order of the page or group; 0 is at the back. */
	get zOrder(): number {
		return this.#read((_found, session) =>
			session.shapesOf(objectOwner(session.object(this.id))!).findIndex((shape) => shape.handle === this.id),
		);
	}
	set zOrder(value: number) {
		this.#edit((session, found) => restack(session, found, value));
	}
	get fill(): PubFill {
		return this.#read(({ shape }, session) => readFill([shape], schemeOf(session), { document: session.store.document, pictures: session.pictures }));
	}
	setFill(change: PubFillChange): void {
		this.#edit((session, { shape }) => {
			this.#styled('fill');
			setFill(session, shape, change);
		});
	}
	get line(): PubLine {
		return this.#read(({ shape }, session) => readLine([shape], schemeOf(session)));
	}
	setLine(change: PubLineChange): void {
		this.#edit((_session, { shape }) => {
			this.#styled('line');
			writeSideLines(shape, null);
			writeLine(shape, change);
		});
	}
	/** Lines of a rectangle or text box whose sides differ; undefined for a shape with one line, or none. */
	get sideLines(): PubSideLines | undefined {
		return this.#read(({ shape }, session) => readSideLines(shape, schemeOf(session)));
	}
	/** Give the sides of a rectangle or text box lines of their own. `setLine` makes them one line again. */
	setSideLines(lines: PubSideLines): void {
		this.#edit((_session, { shape }) => {
			if (this.type !== 'textBox' && this.presetType !== 'rectangle') refusePub('Only the sides of rectangles and text boxes have lines of their own');
			writeSideLines(shape, lines);
		});
	}
	#styled(what: string): void {
		const { type } = this;
		if (type === 'group' || type === 'mergeArea') refusePub(`A group has no ${what}; format its shapes`);
		if (type === 'table') refusePub(`Use the table cells to set the ${what} of a table`);
		if (type === 'formControl') refusePub(`A form control has no ${what}`);
	}
	/** How text of other frames flows around the shape. */
	get wrap(): PubWrap {
		if (((this.#field(SHAPE.wrapSide) ?? 0) & 255) === WRAP_NEITHER_SIDE) return 'topAndBottom';
		const value = this.#field(SHAPE.wrap);
		return value === undefined ? 'square' : (WRAPS[value & 255] ?? 'none');
	}
	set wrap(value: PubWrap) {
		const index = WRAPS.indexOf(value);
		if (index < 0 && value !== 'topAndBottom') refusePub('Unknown text wrapping');
		this.#edit((session) => {
			if (this.parentId !== undefined) refusePub('Text wraps around the whole group');
			setFields(session, this.id, (fields) => {
				const kind = index === 0 || index === 2 || index === 3 ? wordField(SHAPE.wrap, WRAP_SET | index, FT.short) : undefined;
				const side = value === 'topAndBottom' ? wordField(SHAPE.wrapSide, WRAP_SET | WRAP_NEITHER_SIDE, FT.short) : undefined;
				return withField(withField(fields, SHAPE.wrap, kind), SHAPE.wrapSide, side);
			});
			session.quill = withoutLayout(session.quill);
		});
	}
	/** Sides of the shape that text runs along. */
	get wrapSide(): PubWrapSide {
		return SIDES[(this.#field(SHAPE.wrapSide) ?? 0) & 255] ?? 'both';
	}
	set wrapSide(value: PubWrapSide) {
		const index = SIDES.indexOf(value);
		if (index < 0) refusePub('Unknown wrapping side');
		this.#edit((session) => {
			if (this.parentId !== undefined) refusePub('Text wraps around the whole group');
			if (this.wrap !== 'square' && this.wrap !== 'tight' && this.wrap !== 'through') refusePub('Only text that runs beside a shape has a side');
			setFields(session, this.id, (fields) => withField(fields, SHAPE.wrapSide, index ? wordField(SHAPE.wrapSide, WRAP_SET | index, FT.short) : undefined));
			session.quill = withoutLayout(session.quill);
		});
	}
	/** Room between the shape and the text around it, in points. */
	get wrapDistances(): PubWrapDistances | 'automatic' {
		return this.#read((found, session) => readWrapDistances(session, found));
	}
	set wrapDistances(value: PubWrapDistances | 'automatic') {
		this.#edit((session, found) => {
			setWrapDistances(session, found, value);
			session.quill = withoutLayout(session.quill);
		});
	}
	/** Undefined for a shape without a shadow. */
	get shadow(): PubShadow | undefined {
		return this.#read(({ shape }, session) => readShadow(shape, schemeOf(session)));
	}
	/** Add or change a shadow; `null` removes it. */
	setShadow(change: PubShadowChange | null): void {
		this.#effect('shadow', (shape) => setShadow(shape, change));
	}
	#effect(what: string, change: (shape: ArtNode) => void): void {
		this.#edit((_session, { shape }) => {
			if (this.type !== 'table') this.#styled(what);
			change(shape);
		});
	}
	/** Undefined for a shape that does not glow. */
	get glow(): PubGlow | undefined {
		return this.#read(({ shape }, session) => readGlow(shape, schemeOf(session)));
	}
	/** Add or change a glow; `null` removes it. */
	setGlow(change: PubGlowChange | null): void {
		this.#effect('glow', (shape) => setGlow(shape, change));
	}
	/** Width in points of the edge that fades out; undefined for a sharp edge. */
	get softEdgePoints(): number | undefined {
		return this.#read(({ shape }) => readSoftEdge(shape));
	}
	set softEdgePoints(value: number | undefined) {
		this.#effect('soft edge', (shape) => setSoftEdge(shape, value));
	}
	/** Undefined for a shape without a mirror image below it. */
	get reflection(): PubReflection | undefined {
		return this.#read(({ shape }) => readReflection(shape));
	}
	/** Add or change a reflection; `null` removes it. */
	setReflection(change: PubReflectionChange | null): void {
		this.#effect('reflection', (shape) => setReflection(shape, change));
	}
	/** Depth, light, bevels and contour; undefined for a flat shape. */
	get threeD(): Pub3d | undefined {
		return this.#read(({ shape }, session) => read3d(shape, schemeOf(session)));
	}
	/** Make the shape solid or change how it looks; `null` makes it flat. */
	setThreeD(change: Pub3dChange | null): void {
		this.#effect('depth', (shape) => {
			if (this.type === 'table' || this.type === 'textBox') refusePub('Publisher does not give text boxes and tables depth');
			set3d(shape, change);
		});
	}
	/** Art drawn along the sides instead of a line. */
	get borderArt(): PubBorderArt | undefined {
		return this.#read((found, session) => readBorderArt(session, found, schemeOf(session)));
	}
	/** Draw art of `publication.borderArts` along the sides, change it, or remove it with `null`. */
	setBorderArt(change: PubBorderArtChange | null): void {
		this.#edit((session, found) => setBorderArt(session, found, change));
	}
	/** Handles of a preset shape in its own units, most of which divide its size by 21600; undefined where the preset decides. */
	get adjustments(): readonly (number | undefined)[] {
		return this.#read(({ shape }) => Object.freeze(readAdjustments(shape)));
	}
	setAdjustments(values: readonly (number | undefined)[]): void {
		this.#edit((_session, { shape }) => {
			if (this.type !== 'shape' && this.type !== 'wordArt') refusePub('Only drawn shapes have adjustments');
			setProps(shape, new Map(adjustmentProps(values)));
		});
	}
	/** Outline of a freeform; undefined for every other shape. */
	get path(): readonly PubPathCommand[] | undefined {
		const { frame } = this;
		return this.#read(({ shape }) => pathOf(shape, frame));
	}
	/** Give a freeform another outline, which also sets its frame. */
	setPath(path: readonly PubPathCommand[]): void {
		if (!this.path) refusePub('Only a freeform has an outline of its own');
		this.#edit((session, found) => setFrame(session, found, setPath(found.shape, path)));
	}
	/** Text of this frame. Linked frames share one text; `linkedShapeIds` lists them. */
	get text(): PubText | undefined {
		const story = this.#field(SHAPE.story);
		return story === undefined || this.type === 'table' ? undefined : new PubText(this.#host, story);
	}
	/**
	 * How the text changes its size with the frame: `shrink` when it is too long, or
	 * `bestFit` to fill the frame. Publisher sets the size when it opens the file;
	 * `text` has the size of the last time.
	 */
	get textFit(): PubTextFit {
		const story = this.#field(SHAPE.story);
		return story === undefined || this.type === 'table' ? 'none' : this.#read((_found, session) => readTextFit(session, story));
	}
	set textFit(value: PubTextFit) {
		this.#edit((session) => {
			const story = this.text?.storyId ?? refusePub('A shape without text cannot fit it');
			setTextFit(session, story, value);
		});
	}
	/** Whether Publisher may divide words at the end of a line. Linked frames share the setting. */
	get hyphenation(): boolean {
		const story = this.#field(SHAPE.story);
		return story !== undefined && this.#read((_found, session) => readHyphenation(session, story));
	}
	set hyphenation(value: boolean) {
		this.#edit((session) => setHyphenation(session, this.#field(SHAPE.story) ?? refusePub('A shape without text has no hyphenation'), value));
	}
	/** Whether the lines run down the frame and follow each other from right to left. */
	get verticalText(): boolean {
		return this.#field(SHAPE.orientation) === DOWNWARD;
	}
	set verticalText(value: boolean) {
		this.#edit((session, { shape }) => {
			if (!this.text) refusePub('Only a frame with text has a direction of text');
			setFields(session, this.id, (fields) => withField(fields, SHAPE.orientation, value ? longField(SHAPE.orientation, DOWNWARD) : undefined));
			setProps(shape, new Map([[TEXT_FLOW, value ? 1 : undefined]]));
			session.quill = withoutLayout(session.quill);
		});
	}
	/**
	 * Work out the lines and height of the text and, with `textFit`, the size that
	 * Publisher shows. `measure` gives the width and line height of a piece of text, in
	 * the font that the caller has. Text goes through columns and linked frames and runs
	 * around the shapes in front of the frame. For tables see `PubTable.measureRows()`.
	 */
	measureText(measure: PubTextMeasure, options: PubMeasureOptions = {}): PubTextSize {
		const text = this.text ?? refusePub('The shape has no text to measure');
		return this.#read((_found, session) => sizeInFrame(session, this.id, text.storyId, text.source, measure, options).size);
	}
	/** Like `measureText()`, and store the size, so that other readers show the text as Publisher does. */
	fitText(measure: PubTextMeasure, options: PubMeasureOptions = {}): PubTextSize {
		const text = this.text ?? refusePub('The shape has no text to measure');
		const { source } = text;
		const { size, resize } = this.#read((_found, session) => sizeInFrame(session, this.id, text.storyId, source, measure, options));
		if (size.fontSizePoints !== undefined) this.#edit((session) => storeSizes(session, text.storyId, source, size, resize));
		return size;
	}
	/** Every frame the text flows through, in reading order. */
	get linkedShapeIds(): readonly number[] {
		return this.#read((_found, session) => {
			const story = numberOf(session.fields(this.id), SHAPE.story);
			return Object.freeze(story === undefined ? [] : session.framesOf(story));
		});
	}
	/**
	 * Let the text continue in another frame, which must be empty. Frames that
	 * are already linked behind that one follow.
	 */
	linkTo(next: PubShape): void {
		this.#edit((session) => linkFrames(session, this.id, session.shape(next.id).handle));
	}
	/** End the text in this frame; the frames that followed become empty. */
	unlink(): void {
		this.#edit((session) => unlinkFrames(session, this.id));
	}
	/** Text and look of WordArt, which is not part of any story. */
	get wordArt(): PubWordArt | undefined {
		return this.#read(({ shape }) => readWordArt(shape));
	}
	/** Change WordArt; `setFill` and `setLine` colour its letters. */
	setWordArt(change: PubWordArtChange): void {
		this.#edit((_session, { shape }) => {
			if (!readWordArt(shape)) refusePub('The shape is not WordArt');
			writeWordArt(shape, { ...change });
		});
	}
	/** The embedded or linked file behind the shape. `picture` is its preview, and `replacePicture` changes that. */
	get object(): PubEmbeddedObject | undefined {
		return this.#read((_found, session) => readOleObject(session, this.id));
	}
	/** Put another file in an embedded object. The preview stays until Publisher or `replacePicture` changes it. */
	replaceObjectFile(data: Uint8Array, options: { readonly fileName?: string } = {}): void {
		this.#edit((session) => replaceObjectFile(session, this.id, data, options.fileName));
	}
	/** Point a linked object at another file. */
	setObjectPath(path: string): void {
		this.#edit((session) => setObjectPath(session, this.id, path));
	}
	/** Settings of a control on a web form. */
	get formControl(): PubFormControl | undefined {
		return this.#read((_found, session) => readFormControl(session, this.id));
	}
	setFormControl(change: PubFormControlChange): void {
		this.#edit((session) => setFormControl(session, this.id, change));
	}
	get margins(): PubMargins {
		return this.#read(({ shape }) => {
			const [left, top, right, bottom] = MARGIN_PROPS.map((id, i) => toPoints(getProp(shape, id) ?? DEFAULT_MARGINS[i]!));
			return Object.freeze({ left: left!, top: top!, right: right!, bottom: bottom! });
		});
	}
	setMargins(change: Partial<PubMargins>): void {
		this.#layout('margins', (session, shape) => {
			const values = [change.left, change.top, change.right, change.bottom];
			const props = new Map<number, number>();
			values.forEach((value, i) => {
				if (value === undefined) return;
				if (!(value >= 0 && value <= 1440)) refusePub('Margins must be 0 to 1440 points');
				props.set(MARGIN_PROPS[i]!, toEmu(value));
			});
			setProps(shape, props);
		});
	}
	#layout(what: string, change: (session: PubSession, shape: ArtNode) => void): void {
		this.#edit((session, { shape }) => {
			if (!this.text) refusePub(`A shape without text has no ${what}`);
			change(session, shape);
			session.quill = withoutLayout(session.quill);
		});
	}
	get columns(): { readonly count: number; readonly spacingPoints: number } {
		return this.#read(({ shape }) =>
			Object.freeze({ count: getProp(shape, COLUMN_PROPS.count) ?? 1, spacingPoints: toPoints((getProp(shape, COLUMN_PROPS.spacing) ?? 0) / 2) }),
		);
	}
	/** Text in 1 to 63 columns. `spacingPoints` is the number that Publisher shows; the gap between two columns is twice as wide. */
	setColumns(count: number, spacingPoints: number = this.columns.spacingPoints): void {
		if (!Number.isInteger(count) || count < 1 || count > 63) refusePub('Text has 1 to 63 columns');
		if (!(spacingPoints >= 0 && spacingPoints <= 1440)) refusePub('The spacing of columns must be 0 to 1440 points');
		this.#layout('columns', (_session, shape) => setProps(shape, new Map([[COLUMN_PROPS.count, count > 1 ? count : undefined], [COLUMN_PROPS.spacing, Math.round(2 * spacingPoints * EMU)]])));
	}
	get verticalAlignment(): PubVerticalAlignment {
		return VERTICAL[this.#field(SHAPE.anchor) ?? 0] ?? 'top';
	}
	set verticalAlignment(value: PubVerticalAlignment) {
		const index = VERTICAL.indexOf(value);
		if (index < 0) refusePub('Unknown vertical alignment');
		this.#layout('vertical alignment', (session) =>
			setFields(session, this.id, (fields) => withField(fields, SHAPE.anchor, index ? longField(SHAPE.anchor, index) : undefined)),
		);
	}
	get picture(): PubPicture | undefined {
		return this.#read(({ shape }, session) => {
			const index = getProp(shape, PROP.pictureIndex);
			const stored = index ? readPicture(session.store.document, session.pictures, index) : undefined;
			if (!stored) return undefined;
			const object = numberOf(session.fields(this.id), SHAPE.picture);
			const fileName = object === undefined ? undefined : textOf(session.fields(object), 3);
			return Object.freeze({ format: stored.format, data: new Uint8Array(stored.data), ...(fileName ? { fileName } : {}) });
		});
	}
	/** Show another image in the same frame. */
	replacePicture(data: Uint8Array, options: { readonly fileName?: string } = {}): void {
		this.#edit((session, found) => replacePicture(session, found, data, fileNameOf(options.fileName)));
	}
	get pictureFormat(): PubPictureFormat | undefined {
		return this.#read(({ shape }, session) => (getProp(shape, PROP.pictureIndex) ? readPictureFormat(shape, schemeOf(session)) : undefined));
	}
	setPictureFormat(change: PubPictureFormatChange): void {
		this.#edit((_session, { shape }) => {
			if (this.type !== 'picture') refusePub('The shape does not show a picture');
			setPictureFormat(shape, change);
		});
	}
	/** Parts of the picture that are cut off, as fractions of its size. */
	get crop(): PubCrop {
		return this.#read(({ shape }) => readCrop(shape));
	}
	setCrop(change: Partial<PubCrop>): void {
		this.#edit((_session, { shape }) => {
			if (this.type !== 'picture') refusePub('The shape does not show a picture');
			writeCrop(shape, change);
		});
	}
	get table(): PubTable | undefined {
		return this.type === 'table' ? new PubTable(this.#host, this.id) : undefined;
	}
	/** Code of an HTML fragment, which is put into a page saved for the web; undefined for every other shape. */
	get html(): string | undefined {
		return this.#read(({ shape }) => readHtml(shape));
	}
	setHtml(html: string): void {
		this.#edit((_session, { shape }) => setHtml(shape, html));
	}
	/** Column of the merge list that a picture shows; see `page.addMergePicture()`. */
	get mergeColumn(): string | undefined {
		return this.#read((_found, session) => {
			const column = numberOf(session.fields(this.id), SHAPE.mergeColumn);
			return column ? mergeColumns(session)[column - 1]?.name : undefined;
		});
	}
	/** Let a picture show a picture column of the merge list, or keep what it shows with undefined. */
	set mergeColumn(name: string | undefined) {
		this.#edit((session) => {
			if (this.type !== 'picture') refusePub('Only pictures can show a merge column; use text.insertField() for text');
			setMergeColumn(session, this.id, name);
		});
	}
	/** What a merge area repeats and how often it fits on the page; undefined for every other shape. */
	get mergeArea(): PubMergeArea | undefined {
		return this.#read((found, session) =>
			isMergeArea(found)
				? Object.freeze({ items: Object.freeze(areaItems(session, this.id).map((shape) => new PubShape(this.#host, shape.handle))), ...areaRepeat(session, this.id) })
				: undefined,
		);
	}
	#area(change: (session: PubSession) => void): void {
		this.#edit((session, found) => {
			if (!isMergeArea(found)) refusePub('The shape is not a merge area');
			change(session);
		});
	}
	/** Repeat a shape of the page with this merge area. It must lie inside the area. */
	addToMergeArea(shape: PubShape): void {
		this.#area((session) => addToArea(session, this.id, session.shape(shape.id).handle));
	}
	/** Take a shape out of this merge area; it stays on the page. */
	removeFromMergeArea(shape: PubShape): void {
		this.#area((session) => takeFromArea(session, this.id, shape.id));
	}
	/** Remove this merge area; its shapes stay on the page. */
	removeMergeArea(): readonly PubShape[] {
		let items: readonly number[] = [];
		this.#area((session) => (items = removeArea(session, this.id)));
		return Object.freeze(items.map((id) => new PubShape(this.#host, id)));
	}
	/** What Publisher remembers about a group from its Design Gallery; undefined for every other shape. */
	get designObject(): PubDesignObject | undefined {
		return this.#read((_found, session) => readDesignObject(session, this.id));
	}
	/** Let Publisher take a group for one of its design objects, or with null for a plain group. The shapes stay as they are. */
	setDesignObject(value: PubDesignObjectChange | null): void {
		this.#edit((session) => setDesignObject(session, this.id, value));
	}
	/** Number of the design of a gallery object, from 1; undefined for wizards whose designs this library does not know. */
	get design(): number | undefined {
		return this.#read((_found, session) => designOf(session, this.id));
	}
	/**
	 * Draw a gallery object again in another design. Texts and pictures stay, and so do shapes
	 * that you added. With `measure` the texts get the size that fits, as with `fitText`;
	 * otherwise a size in proportion. A design with pictures of the gallery needs them in `pictures`.
	 */
	setDesign(design: number, options: PubTextMeasure | PubDesignOptions = {}): void {
		this.#redraw({ design, options: typeof options === 'function' ? { measure: options } : options });
	}
	/**
	 * Change choices beside the design and draw the object again: option 8 with 1 is an advertisement
	 * without a logo, and options 24 and 902 are the picture and the border of a coupon.
	 */
	setDesignOptions(choices: readonly PubDesignChoice[], options: PubDesignOptions = {}): void {
		this.#redraw({ choices, options });
	}
	#redraw(change: Redraw): void {
		this.#edit((session) => {
			const host: PubHost = { view: () => session, edit: (part) => part(session) };
			redrawDesign(session, new PubPage(host, this.pageId), new PubShape(host, this.id), change);
		});
	}
	/** Show another month in a calendar of the Design Gallery. Weeks are added or taken out; the table keeps its height. */
	setCalendarMonth(month: PubMonth, options: PubCalendarOptions = {}): void {
		this.#edit((session) => setCalendarMonth(session, new PubShape({ view: () => session, edit: (change) => change(session) }, this.id), month, options));
	}
	/** The part of a design that this shape is. */
	get designPart(): PubDesignPart | undefined {
		return this.#read((_found, session) => readDesignPart(session, this.id));
	}
	setDesignPart(part: { readonly tag: number; readonly instance?: number } | null): void {
		this.#edit((session) => setDesignPart(session, this.id, part));
	}
	/** Address or page that a click on the shape leads to. Links in its text are in `text.links`. */
	get link(): PubShapeLink | undefined {
		return this.#read(({ shape }) => readShapeLink(shape));
	}
	/** Let the whole shape lead to an address or a page, or with null nowhere. */
	setLink(link: PubShapeLink | null): void {
		this.#edit((session) => {
			const found = session.shape(this.id);
			if (this.type === 'group') refusePub('A group has no link; give one to its shapes');
			setShapeLink(session, found.shape, this.pageId, link);
		});
	}
	/** Name of the set when the group is a web navigation bar. */
	get navigationBar(): string | undefined {
		return this.#read((_found, session) => readNavigationBar(session, this.id));
	}
	/** Break up a group; its shapes stay on the page. */
	ungroup(): readonly PubShape[] {
		return Object.freeze(this.#edit((session) => ungroup(session, this.id)).map((id) => new PubShape(this.#host, id)));
	}
	/** Shapes that stand in the text of this one like a character. They are not in `page.shapes`. */
	get inlineShapes(): readonly PubShape[] {
		return Object.freeze(this.#read((_found, session) => inlineShapesOf(session, [this.id]).map((id) => new PubShape(this.#host, id))));
	}
	/** Where this shape stands in a text; `x` and `y` of its frame then say nothing. */
	get inline(): PubInlinePlace | undefined {
		return this.#read((_found, session) => readInlinePlace(session, this.id));
	}
	/** Let a shape in a text stand between the characters, or at a side with the text around it. */
	setInlineAlignment(alignment: PubInlineAlignment): void {
		this.#edit((session) => setInlineAlignment(session, this.id, alignment));
	}
	/** Put a shape out of the text it stands in, in front of the page; without a place at the corner of the text. */
	moveOutOfText(place?: { readonly x: number; readonly y: number }): void {
		this.#edit((session) => {
			const { x, y } = emuRect({ x: 0, y: 0, ...place, width: 1, height: 1 });
			moveOutOfText(session, this.id, place && { x, y });
		});
	}
	/** Delete the shape, and its text when no other frame shows it. */
	delete(): void {
		this.#edit((session) => {
			session.shape(this.id);
			leaveText(session, this.id);
			deleteShape(session, this.id);
		});
	}
}
/** Frame in EMU. */
function boundsOf(session: PubSession, found: ShapeRecord): Rect {
	const rect = frameOf(session, found);
	if (!rect) refusePub('The shape has no position');
	return rect;
}
function fileNameOf(value: string | undefined): string {
	const name = value ?? 'picture';
	if (typeof name !== 'string' || !name || name.length > 260 || /\p{Cc}/u.test(name)) refusePub('Invalid picture file name');
	return name;
}

export interface PubMergeArea {
	/** Shapes that are repeated, back to front. */
	readonly items: readonly PubShape[];
	/** Places side by side, up to the right margin guide. */
	readonly columns: number;
	/** Places one below the other, up to the bottom margin guide. */
	readonly rows: number;
}
export interface PubPictureOptions extends PubRect {
	/** Name stored with the picture. */
	readonly fileName?: string;
}
export interface PubObjectOptions extends PubRect, NewOleObject {}
export interface PubWordArtOptions extends PubRect, PubWordArtChange {
	readonly text: string;
}
export interface PubTableOptions extends PubRect {
	readonly rows: number;
	readonly columns: number;
	/** Cell texts by row. */
	readonly texts?: readonly (readonly string[])[];
}
const MAX_CELLS = 16384;

export class PubPage {
	readonly #host: PubHost;
	/** Stays the same while the page exists. */
	readonly id: number;
	/** @internal */
	constructor(host: PubHost, id: number) {
		this.#host = host;
		this.id = id;
		Object.freeze(this);
	}
	#record(): PageRecord {
		return this.#host.view().page(this.id);
	}
	get kind(): PubPageKind {
		return this.#record().kind;
	}
	/** Position among the pages, or among the master pages, from 0. */
	get index(): number {
		const { kind } = this.#record();
		return this.#host.view().pages.filter((page) => page.kind === kind).findIndex((page) => page.handle === this.id);
	}
	/** Name given to a page, or the description of a master page. */
	get name(): string | undefined {
		const { fields, kind } = this.#record();
		if (kind !== 'page') return pageName(fields);
		const settings = numberOf(fields, PAGE.web);
		return settings === undefined ? undefined : textOf(this.#host.view().fields(settings), PAGE_NAME) || undefined;
	}
	set name(value: string | undefined) {
		if (value !== undefined && (typeof value !== 'string' || value.length > 255 || /\p{Cc}/u.test(value))) refusePub('A page name must have at most 255 characters');
		this.#host.edit((session) => {
			const { fields, kind } = session.page(this.id);
			if (kind === 'master') return renameMaster(session, this.id, { name: value ?? '' });
			const settings = kind === 'page' ? numberOf(fields, PAGE.web) : undefined;
			if (settings === undefined) refusePub('Only pages can be renamed');
			setFields(session, settings, (list) => withField(list, PAGE_NAME, value ? textField(PAGE_NAME, `${value}\0`) : undefined));
		});
	}
	/** Letter that a master page is shown with. */
	get abbreviation(): string | undefined {
		return textOf(this.#record().fields, PAGE.abbreviation) || undefined;
	}
	set abbreviation(value: string | undefined) {
		this.#host.edit((session) => renameMaster(session, this.id, { abbreviation: value ?? '' }));
	}
	/** True for the halves of a master page for facing pages. They are created, copied and deleted together. */
	get isTwoPageMaster(): boolean {
		return isMasterHalf(this.#record());
	}
	/** Master page whose shapes appear behind the ones of this page. */
	get masterId(): number | undefined {
		return this.#record().kind === 'page' ? numberOf(this.#record().fields, PAGE.master) : undefined;
	}
	/** Show another master page behind this page. */
	setMaster(master: PubPage): void {
		this.#host.edit((session) => setMaster(session, this.id, master.id));
	}
	/** True when the page does not show its master page. */
	get ignoreMaster(): boolean {
		return ignoresMaster(this.#record().fields);
	}
	set ignoreMaster(value: boolean) {
		if (typeof value !== 'boolean') refusePub('ignoreMaster must be true or false');
		this.#host.edit((session) => {
			session.publicationPage(this.id);
			setFields(session, this.id, (fields) => withField(fields, PAGE.ignoreMaster, value ? { id: PAGE.ignoreMaster, type: FT.true, data: new Uint8Array() } : undefined));
		});
	}
	/** Margins, columns and rows that a master page shows as guides; undefined for a page, which shows those of its master page. */
	get layoutGuides(): PubLayoutGuides | undefined {
		return readLayoutGuides(this.#host.view(), this.id);
	}
	/** Change the guides of a master page. What is on the pages stays where it is. */
	setLayoutGuides(change: PubLayoutGuidesChange): void {
		this.#host.edit((session) => setLayoutGuides(session, this.id, change));
	}
	/** Fill behind everything else; undefined when the page has none of its own. */
	get background(): PubFill | undefined {
		const session = this.#host.view();
		const shape = session.backgroundOf(this.id);
		return shape && readFill([shape], schemeOf(session), { document: session.store.document, pictures: session.pictures });
	}
	/** Give the page a background, or change the one it has. */
	setBackground(change: PubFillChange): void {
		this.#host.edit((session) => setFill(session, ensureBackground(session, this.id), change));
	}
	/** Remove the background; the one of the master page shows again. */
	removeBackground(): void {
		this.#host.edit((session) => deleteBackground(session, this.id));
	}
	/** Shapes on the page, back to front. Shapes of the master page are not included. */
	get shapes(): readonly PubShape[] {
		return Object.freeze(this.#host.view().shapesOf(this.id).map((shape) => new PubShape(this.#host, shape.handle)));
	}
	#add(add: (session: PubSession) => number): PubShape {
		return new PubShape(this.#host, this.#host.edit(add));
	}
	addTextBox(frame: PubRect, text = ''): PubShape {
		return this.#add((session) => addTextBox(session, this.id, emuRect(frame), text));
	}
	/** `preset` is a preset name such as `rectangle`, `ellipse` or `rightArrow`. */
	addShape(preset: string, frame: PubRect): PubShape {
		return this.#add((session) => addPresetShape(session, this.id, preset, emuRect(frame)));
	}
	/** Draw an outline of lines and curves; it is filled when it is closed. */
	addFreeform(path: readonly PubPathCommand[]): PubShape {
		return this.#add((session) => addFreeform(session, this.id, path));
	}
	/** Text drawn as a shape. `style` is one of `pptWordArtStyles()`. */
	addWordArt(options: PubWordArtOptions): PubShape {
		const { x, y, width, height, ...change } = options;
		return this.#add((session) => addWordArt(session, this.id, emuRect({ x, y, width, height }), change));
	}
	/** Embed a file with `data`, or link to one with `path`, behind a preview picture. */
	addObject(options: PubObjectOptions): PubShape {
		const { x, y, width, height, ...source } = options;
		return this.#add((session) => addOleObject(session, this.id, emuRect({ x, y, width, height }), source));
	}
	/** Add a control for a publication that is saved as a web page. */
	addFormControl(type: PubFormControlType, frame: PubRect, change: PubFormControlChange = {}): PubShape {
		return this.#add((session) => addFormControl(session, this.id, type, emuRect(frame), change));
	}
	/** Add HTML code to a publication that is saved as a web page. Publisher puts it into the page as it is. */
	addHtmlFragment(html: string, frame: PubRect): PubShape {
		return this.#add((session) => addHtmlFragment(session, this.id, html, emuRect(frame)));
	}
	/** Where the data of the form on this page goes. */
	get formSettings(): PubFormSettings | undefined {
		return readFormSettings(this.#host.view(), this.id);
	}
	setFormSettings(change: PubFormSettingsChange): void {
		this.#host.edit((session) => setFormSettings(session, this.id, change));
	}
	addLine(from: Point, to: Point): PubShape {
		const point = (value: Point): Point => ({ x: toEmu(value.x), y: toEmu(value.y) });
		return this.#add((session) => addLine(session, this.id, point(from), point(to)));
	}
	/** PNG, JPEG, BMP, EMF or WMF file. */
	addPicture(data: Uint8Array, options: PubPictureOptions): PubShape {
		return this.#add((session) => addPicture(session, this.id, data, emuRect(options), fileNameOf(options.fileName)));
	}
	/** Add a frame that shows a picture column of the merge list. It is empty until the publication is merged. */
	addMergePicture(column: string, frame: PubRect): PubShape {
		return this.#add((session) => addMergePicture(session, this.id, column, emuRect(frame)));
	}
	/** Mark the part of a page that a catalogue merge repeats; put shapes in it with `addToMergeArea`. */
	addMergeArea(frame: PubRect): PubShape {
		return this.#add((session) => addMergeArea(session, this.id, emuRect(frame)));
	}
	addTable(options: PubTableOptions): PubShape {
		const { rows, columns, texts = [] } = options;
		if (!Number.isInteger(rows) || !Number.isInteger(columns) || rows < 1 || columns < 1 || rows > 128 || columns > 128 || rows * columns > MAX_CELLS)
			refusePub('A table needs 1 to 128 rows and columns');
		if (texts.length > rows || texts.some((row) => row.length > columns)) refusePub('More texts than table cells');
		const frame = emuRect(options);
		if (frame.width < columns || frame.height < rows) refusePub('The table is too small');
		return this.#add((session) =>
			addTable(session, this.id, {
				rows,
				columns,
				frame,
				texts: Array.from({ length: rows * columns }, (_, i) => texts[Math.floor(i / columns)]?.[i % columns] ?? ''),
			}),
		);
	}
	/**
	 * Draw a gallery object by the number of its wizard: 4 is a logo, 35 and 77 are calendars, 60 is a
	 * coupon, 68 an advertisement, 79 a form, 102 and 105 are mastheads and 106 is a table of contents.
	 * A design with pictures of the gallery needs them in `options.pictures`, and a calendar its month.
	 */
	addDesignObject(wizardId: number, frame: PubRect, design = 1, options: PubNewDesignOptions = {}): PubShape {
		return this.#add((session) => {
			const host = { view: () => session, edit: <T>(change: (part: PubSession) => T): T => change(session) };
			emuRect(frame);
			return addDesign(session, new PubPage(host, this.id), wizardId, design, frame, options);
		});
	}
	/** Draw a bar for web navigation with a button for each link. The button of this page looks chosen and leads nowhere. */
	addNavigationBar(options: PubNavigationBarOptions): PubShape {
		return this.#add((session) => {
			const { x, y, width = 1 } = options;
			emuRect({ x, y, width, height: 1 });
			const host: PubHost = { view: () => session, edit: (change) => change(session) };
			return addNavigationBar(session, this.id, options, (id) => new PubPage(host, id));
		});
	}
	/** Put at least two shapes of this page, or of one group on it, into a group. */
	group(shapes: readonly PubShape[]): PubShape {
		return this.#add((session) => {
			if (shapes.some((shape) => shape.pageId !== this.id)) refusePub('The shapes are not on this page');
			return group(session, shapes.map((shape) => shape.id));
		});
	}
	/** Copy the page or master page with its shapes and texts; the copy comes right behind it. */
	duplicate(): PubPage {
		return new PubPage(this.#host, this.#host.edit((session) => duplicatePage(session, this.id)));
	}
	/** Give the page another place among the pages, from 0. */
	move(index: number): void {
		this.#host.edit((session) => movePage(session, this.id, index));
	}
	/** Delete the page with its shapes. Pages that used a deleted master page get the first one. */
	delete(): void {
		this.#host.edit((session) => deletePage(session, this.id));
	}
}
