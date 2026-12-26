/**
 * Write the content of a Publisher 98 or 2000 file into a new publication of
 * the current format. The text stream is carried over; pages, shapes, tables
 * and pictures are made again from what the reader finds.
 *
 * @module pub/upgrade98
 */

import { readCompoundFileStream } from '../ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from '../ole2-tree-write.js';
import type { PptPatternName } from '../ppt/edit/fill-effects.js';
import { colorRef } from '../ppt/edit/shape-colors.js';
import { PROP, setComplexProp, setProps } from '../ppt/edit/shape-props.js';
import { borderPicture } from './border-picture.js';
import { buildPublication } from './create.js';
import { setColorScheme } from './edit-scheme.js';
import { addMaster, addPage, deletePage, linkMaster, renameMaster } from './edit-pages.js';
import { insertDrawn } from './drawn-shapes.js';
import { ART, type ArtNode } from './escher.js';
import { addForm, addFrame, addStoryTable, cellField, group, numberFrames } from './edit-shapes.js';
import { CELL } from './edit-table.js';
import { deleteStory } from './edit-text.js';
import { FT, longField, PubFormatError, viewOf, withField, wordField, type PubField } from './fields.js';
import { addFormControl } from './form-controls.js';
import { setFrame } from './geometry.js';
import { setLayoutGuides } from './layout-guides.js';
import { COLUMN_PROPS, PubPage, PubShape, type PubRect } from './model.js';
import { readObjectStorage, storageNumbers } from './object-storage.js';
import { addStorage } from './ole-objects.js';
import { storedDrawing, type StoredDrawing } from './publisher98-drawing.js';
import { OUTLINED, outlineOf } from './publisher98-forms.js';
import { EMU, pictureOf, readItems, readPalette } from './publisher98-shapes.js';
import type { Pub98Arrow, Pub98Cell, Pub98Color, Pub98Line, Pub98Page, Pub98Publication, Pub98Shape } from './publisher98-types.js';
import { parseQuill, type PubQuill } from './quill.js';
import { PubSession } from './session.js';
import { borderArtNames, putArt, setBorderArt } from './shape-effects.js';
import { setTertiary } from './shape-look.js';
import { oldShadow, writeShadow } from './shape-shadow.js';
import { PUB_SIDES, writeSideLines, type PubSideLines } from './side-lines.js';
import type { PubColor } from './text-format.js';
import type { PubHost } from './text-model.js';
import { hasTextTables, relinkPages, upgradeText } from './upgrade98-text.js';

const PROPERTY_STREAMS = ['\u0005SummaryInformation', '\u0005DocumentSummaryInformation'];
const FULL_TURN = 360;
const turned = (degrees: number): number => ((degrees % FULL_TURN) + FULL_TURN) % FULL_TURN;
const emu = (points: number): number => Math.round(points * EMU);

class Upgrade {
	readonly session: PubSession;
	readonly lost: Set<string>;
	/** Entries of the old file, among them the storages of embedded files. */
	readonly nodes: readonly CompoundFileNode[];
	readonly #host: PubHost;
	readonly #stories: ReadonlySet<number>;
	/** Frames of each story with their place in the chain. */
	readonly #frames = new Map<number, { handle: number; order: number }[]>();
	readonly #tables = new Set<number>();

	constructor(session: PubSession, lost: Set<string>, nodes: readonly CompoundFileNode[]) {
		this.nodes = nodes;
		this.session = session;
		this.lost = lost;
		this.#host = { view: () => session, edit: (change) => change(session) };
		this.#stories = new Set(session.quill.stories.map((story) => story.id));
	}
	page(handle: number): PubPage {
		return new PubPage(this.#host, handle);
	}
	shapes(page: Pub98Page, handle: number): void {
		for (const shape of page.shapes) this.#add(shape, handle);
	}
	/** Add a shape with everything known about it; undefined when it has no counterpart. */
	#add(old: Pub98Shape, page: number): PubShape | undefined {
		for (const item of old.notRead) if (NOT_READ[item]) this.lost.add(NOT_READ[item]);
		const frame = { ...old.frame, width: Math.max(old.frame.width, 0), height: Math.max(old.frame.height, 0) };
		if (old.type === 'group') return this.#group(old, page);
		const handle = this.#make(old, page, frame);
		if (handle === undefined) return undefined;
		const shape = new PubShape(this.#host, handle);
		if (old.alternativeText) shape.alternativeText = old.alternativeText.replace(/[^\P{Cc}\t\r\n]/gu, ' ').slice(0, 4096);
		if (shape.wrap !== old.wrap) shape.wrap = old.wrap;
		if (old.type === 'table') return shape;
		if (old.rotationDegrees) shape.rotationDegrees = turned(shape.rotationDegrees + old.rotationDegrees);
		if (old.notRead.includes('shadow')) writeShadow(this.session.shape(handle).shape, oldShadow);
		if (old.borderArt) this.#art(old.borderArt, handle);
		linkColors(this.session.shape(handle).shape, old);
		return shape;
	}
	#make(old: Pub98Shape, page: number, frame: PubRect): number | undefined {
		const target = this.page(page);
		switch (old.type) {
			case 'textBox': {
				const shape = new PubShape(this.#host, this.#textFrame(old, page, frame));
				this.#look(old, shape);
				if (old.margins) shape.setMargins(old.margins);
				if (old.verticalAlignment && old.verticalAlignment !== 'top') shape.verticalAlignment = old.verticalAlignment;
				if (old.columns)
					setProps(this.session.shape(shape.id).shape, new Map([...(old.columns.count > 1 ? [[COLUMN_PROPS.count, old.columns.count] as const] : []), [COLUMN_PROPS.spacing, 2 * emu(old.columns.spacingPoints)]]));
				return shape.id;
			}
			case 'table':
				return this.#table(old, page, frame);
			case 'line': {
				const { x, y, width, height } = frame;
				const [from, to] = old.flipHorizontal ? [{ x: x + width, y }, { x, y: y + height }] : [{ x, y }, { x: x + width, y: y + height }];
				const shape = target.addLine(from, to);
				this.#look(old, shape);
				if (old.start) shape.setLine({ start: this.#arrow(old.start) });
				if (old.end) shape.setLine({ end: this.#arrow(old.end) });
				return shape.id;
			}
			case 'picture': {
				const drawing = old.picture && storedDrawing(old.picture.data);
				if (drawing) return this.#drawing(drawing, page, frame);
				if (!old.picture) this.lost.add('pictures of an unknown kind, now empty frames');
				const shape = old.picture ? target.addPicture(old.picture.data, { ...frame, fileName: `picture.${old.picture.format}` }) : target.addShape('rectangle', frame);
				if (!old.picture) shape.setFill({ visible: false });
				if (old.crop) shape.setCrop(old.crop);
				return shape.id;
			}
			case 'rectangle':
			case 'ellipse':
			case 'shape': {
				const preset = old.type === 'shape' ? old.presetType : old.type;
				const shape = preset ? target.addShape(preset, frame) : new PubShape(this.#host, this.#outlined(old, page, frame));
				if (old.flipHorizontal) shape.flipHorizontal = true;
				if (old.flipVertical) shape.flipVertical = true;
				if (old.adjustments) setProps(this.session.shape(shape.id).shape, new Map(old.adjustments.map((value, i) => [PROP.adjustment + i, value])));
				this.#look(old, shape);
				return shape.id;
			}
			case 'object':
				return this.#object(old, page, frame);
			case 'formControl': {
				if (!old.formControl) return this.#unknown();
				const { type, maximumLength, ...settings } = old.formControl;
				const limit = maximumLength !== undefined && maximumLength >= 1 && maximumLength <= 255 ? { maximumLength } : {};
				return addFormControl(this.session, page, type, emuRect(frame), { ...settings, ...limit }, {});
			}
			default:
				return this.#unknown();
		}
	}
	#unknown(): undefined {
		this.lost.add('special objects of an unknown kind');
		return undefined;
	}
	/** A form that only the old versions have, with the outline that Publisher gives it. */
	#outlined({ form, strands }: Pub98Shape, page: number, frame: PubRect): number {
		const outline = form === undefined ? undefined : outlineOf(form, strands);
		if (!outline) this.lost.add('forms of an unknown kind, now rectangles');
		const handle = addForm(this.session, page, outline ? OUTLINED : 1, emuRect(frame));
		const { shape } = this.session.shape(handle);
		for (const [id, value] of outline ?? []) {
			if (typeof value === 'number') setProps(shape, new Map([[id, value]]));
			else setComplexProp(shape, id, Uint8Array.from(value.match(/../g) ?? [], (byte) => parseInt(byte, 16)));
		}
		return handle;
	}
	/** A form that the old file only holds as a picture, drawn again from the original inside that picture. */
	#drawing({ type, flips, properties, size, middle, extent, plainFill }: StoredDrawing, page: number, box: PubRect): number {
		if (plainFill) this.lost.add('pictures and patterns inside drawings that are stored as pictures');
		// A picture that was scaled in the old version scales the form with it.
		const [across, down] = extent ? [box.width / extent.width, box.height / extent.height].map((scale) => (Math.abs(scale - 1) < 0.02 ? 1 : scale)) as [number, number] : [1, 1];
		const [width, height] = size ? [size.width * across, size.height * down] : [box.width, box.height];
		const drawn = DRAWN.some(([from, to]) => type >= from && type <= to);
		const place = middle && size && across === 1 && down === 1 ? this.#place(middle, size, box) : undefined;
		const frame = emuRect({ ...(place ?? { x: box.x + (box.width - width) / 2, y: box.y + (box.height - height) / 2 }), width, height });
		const handle = drawn ? insertDrawn(this.session, page, type, frame) : addForm(this.session, page, type, frame);
		const { shape } = this.session.shape(handle);
		const info = shape.children!.find((node) => node.type === ART.info)!;
		viewOf((info.data = new Uint8Array(info.data!))).setUint32(4, viewOf(info.data).getUint32(4, true) | flips, true);
		shape.children = shape.children!.map((node) => (node.type === ART.properties ? properties : node));
		// The anchor depends on the rotation that has just come in.
		setFrame(this.session, this.session.shape(handle), frame);
		// The old picture is the box around what is seen, which an outline can overhang on one side.
		if (!place && (Math.abs(width - box.width) > 4 || Math.abs(height - box.height) > 4)) this.lost.add('exact position of forms that are stored as pictures');
		return handle;
	}
	/** Corner of a stored drawing on its page, unless the picture was moved or scaled after it was saved. */
	#place(middle: { x: number; y: number }, { width, height }: { width: number; height: number }, box: PubRect): { x: number; y: number } | undefined {
		const page = this.session.pageSize;
		const [x, y] = [page.width / EMU / 2 + middle.x, page.height / EMU / 2 + middle.y];
		const inside = x > box.x && x < box.x + box.width && y > box.y && y < box.y + box.height;
		return inside ? { x: x - width / 2, y: y - height / 2 } : undefined;
	}
	#object(old: Pub98Shape, page: number, frame: PubRect): number | undefined {
		const storage = old.object && readObjectStorage(this.nodes, old.object.number);
		if (!old.object || !storage) return this.#unknown();
		const preview = presentationOf(storage, frame);
		if (!preview) this.lost.add('preview pictures of embedded files, which Publisher draws again when they are opened');
		return addStorage(this.session, page, emuRect(frame), storage, old.object.linked, preview);
	}
	#art(art: NonNullable<Pub98Shape['borderArt']>, handle: number): void {
		const name = art.name.replace(/\p{Cc}/gu, ' ').slice(0, 64);
		if (!borderArtNames(this.session).includes(name)) putArt(this.session, { name, widths: art.widthsPoints.map(emu), pictures: art.pictures.map(borderPicture), parts: art.parts });
		const widthPoints = Math.min(250, Math.max(1, art.widthPoints));
		setBorderArt(this.session, this.session.shape(handle), { name, widthPoints, ...(art.color ? { color: plain(art.color) } : {}) });
	}
	/** True when the pattern or gradient has a counterpart. */
	#pattern(old: Pub98Shape, shape: PubShape): boolean {
		const { pattern = 0, patternColor, patternBackColor } = old;
		if (!patternColor || !patternBackColor) return false;
		const [color, backColor] = [plain(patternColor), plain(patternBackColor)];
		const gradient = pattern < FIRST_GRADIENT ? undefined : (GRADIENTS[pattern] ?? GRADIENTS[FIRST_GRADIENT]);
		if (gradient) {
			const [type, angle, focus, ...to] = gradient;
			const values: [number, number | undefined][] = [
				[PROP.fillType, type], [PROP.fillColor, colorRef(color)], [PROP.fillBackColor, colorRef(backColor)], [PROP.fillAngle, angle || undefined], [PROP.fillFocus, focus],
				...to.map((value, i): [number, number | undefined] => [PROP.fillToLeft + i, value || undefined]), [PROP.fillFlags, 0x100010],
			];
			setProps(this.session.shape(shape.id).shape, new Map(values));
			return true;
		}
		const name = PATTERNS[pattern];
		if (!name) return false;
		shape.setFill({ pattern: name, color, backColor });
		return true;
	}
	#look(old: Pub98Shape, shape: PubShape): void {
		if (old.type !== 'line' && (old.fillColor !== undefined || !this.#pattern(old, shape))) {
			// Publisher shows other patterns in one colour, the first of them in the one behind it.
			const color = old.fillColor ?? (old.pattern === 1 ? old.patternBackColor : old.patternColor);
			if (old.fillColor === undefined && !color) this.lost.add('colours of an unknown kind');
			if (old.fillColor === null) shape.setFill({ visible: false });
			else if (color) shape.setFill({ type: 'solid', color: plain(color) });
		}
		const { line } = old;
		if (old.sideLines) {
			const sides = old.sideLines.map((side) => side && { widthPoints: side.widthPoints, color: this.#lineColor(side) });
			writeSideLines(this.session.shape(shape.id).shape, Object.fromEntries(PUB_SIDES.map((side, i) => [side, sides[i] ?? null])) as PubSideLines);
		} else if (!line) shape.setLine({ visible: false });
		else shape.setLine({ visible: true, widthPoints: line.widthPoints, color: this.#lineColor(line) });
	}
	#lineColor(line: Pub98Line): PubColor {
		if (!line.color) this.lost.add('colours of an unknown kind');
		return line.color ? plain(line.color) : { rgb: '000000' };
	}
	#arrow(end: Pub98Arrow): Required<Pub98Arrow> {
		return { type: end.type ?? 'triangle', width: end.width ?? 'medium', length: end.length ?? 'medium' };
	}
	#textFrame(old: Pub98Shape, page: number, frame: PubRect): number {
		const story = old.storyId;
		if (story === undefined || !this.#stories.has(story)) return this.page(page).addTextBox(frame).id;
		if (this.#tables.has(story)) throw new PubFormatError('A Publisher table and a text box share one text');
		const handle = addFrame(this.session, page, { x: emu(frame.x), y: emu(frame.y), width: emu(frame.width), height: emu(frame.height) }, story);
		this.#frames.set(story, [...(this.#frames.get(story) ?? []), { handle, order: old.chainIndex ?? 0 }]);
		return handle;
	}
	#table(old: Pub98Shape, page: number, frame: PubRect): number | undefined {
		const { table, storyId } = old;
		if (!table || storyId === undefined) {
			this.lost.add('tables without text');
			return undefined;
		}
		if (this.#tables.has(storyId) || this.#frames.has(storyId)) throw new PubFormatError('Two Publisher shapes share the text of a table');
		this.#tables.add(storyId);
		const cells = [...table.cells].sort((a, b) => a.start - b.start);
		const [widths, heights] = [table.columnWidths.map(emu), table.rowHeights.map(emu)];
		const handle = addStoryTable(this.session, page, {
			storyId,
			widths,
			heights,
			frame: { x: emu(frame.x), y: emu(frame.y), width: widths.reduce((sum, width) => sum + width, 0), height: heights.reduce((sum, height) => sum + height, 0) },
			cells: cells.map(cellRecord),
		});
		const made = new PubShape(this.#host, handle).table!;
		for (const cell of cells) {
			const target = made.cell(cell.row, cell.column);
			if (cell.fillColor) target.fillColor = plain(cell.fillColor);
			else if (cell.fillColor === undefined) this.lost.add('patterns in table cells');
			for (const side of ['left', 'top', 'right', 'bottom'] as const) {
				const line = cell.borders[side];
				if (line) target.setBorder(side, { widthPoints: line.widthPoints, color: this.#lineColor(line) });
			}
		}
		return handle;
	}
	/**
	 * Shapes of a turned group are stored as they are seen. They are turned back
	 * before they are grouped, and the group then turns them again.
	 */
	#group(old: Pub98Shape, page: number): PubShape | undefined {
		const members = old.children.flatMap((child) => this.#add(child, page) ?? []);
		const taken = members.filter((shape) => shape.type !== 'table');
		if (taken.length !== members.length) this.lost.add('tables in groups, now beside them');
		if (taken.length < 2) return taken[0];
		const angle = old.rotationDegrees;
		const seen = taken[0]!.frame;
		if (angle) {
			const [x, y] = [old.frame.x + old.frame.width / 2, old.frame.y + old.frame.height / 2];
			const radians = (-angle * Math.PI) / 180;
			for (const shape of taken) {
				const { frame } = shape;
				if (shape.type === 'line') {
					// Lines are stored as they are seen, so only their ends are turned back.
					const back = (px: number, py: number): readonly [number, number] => [x + (px - x) * Math.cos(radians) - (py - y) * Math.sin(radians), y + (px - x) * Math.sin(radians) + (py - y) * Math.cos(radians)];
					const [near, far] = [frame.x, frame.x + frame.width];
					const [from, to] = [back(shape.flipHorizontal ? far : near, shape.flipVertical ? frame.y + frame.height : frame.y), back(shape.flipHorizontal ? near : far, shape.flipVertical ? frame.y : frame.y + frame.height)];
					shape.flipHorizontal = to[0] < from[0];
					shape.flipVertical = to[1] < from[1];
					shape.setFrame({ x: Math.min(from[0], to[0]), y: Math.min(from[1], to[1]), width: Math.abs(to[0] - from[0]), height: Math.abs(to[1] - from[1]) });
					continue;
				}
				const [dx, dy] = [frame.x + frame.width / 2 - x, frame.y + frame.height / 2 - y];
				shape.setFrame({
					x: x + dx * Math.cos(radians) - dy * Math.sin(radians) - frame.width / 2,
					y: y + dx * Math.sin(radians) + dy * Math.cos(radians) - frame.height / 2,
				});
				shape.rotationDegrees = turned(shape.rotationDegrees - angle);
			}
		}
		const made = new PubShape(this.#host, group(this.session, taken.map((shape) => shape.id)));
		if (angle) {
			made.rotationDegrees = angle;
			// The group turns around its own middle, so it has to move until its shapes are back in place.
			const [now, frame] = [taken[0]!.frame, made.frame];
			made.setFrame({ x: frame.x + seen.x - now.x, y: frame.y + seen.y - now.y });
		}
		return made;
	}
	/** Order the frames of each text and drop the texts that nothing shows. */
	finish(): void {
		for (const frames of this.#frames.values()) numberFrames(this.session, frames.sort((a, b) => a.order - b.order).map((frame) => frame.handle));
		for (const id of this.#stories) {
			if (this.#frames.has(id) || this.#tables.has(id)) continue;
			this.session.quill = deleteStory(this.session.quill, this.session.storyIndex(id));
		}
	}
}
const plain = ({ scheme, rgb }: Pub98Color): PubColor => (scheme === undefined ? { rgb } : { scheme });
/** Properties that tell which colour is mixed, each before the one that tells how ([MS-ODRAW] 2.3.7.13 and following). */
const MIXED = { fill: 414, back: 418, line: 473, sides: [1369, 1433, 1497, 1561] } as const;
const [TO_BLACK, TO_WHITE] = [0x01f4, 0x02f4];
/** Mixed colours of the scheme change with it when Publisher knows what they are made of. */
function linkColors(shape: ArtNode, old: Pub98Shape): void {
	const changes = new Map<number, number>();
	const link = (id: number, color: Pub98Color | null | undefined): void => {
		if (!color?.mix) return;
		const { scheme, rgb, amount, toward } = color.mix;
		changes.set(id, colorRef(scheme === undefined ? { rgb } : { scheme }));
		changes.set(id + 2, 0x10000000 | (Math.round(amount * 255) << 16) | (toward === 'black' ? TO_BLACK : TO_WHITE));
	};
	if (old.type !== 'line') {
		link(MIXED.fill, old.fillColor ?? (old.pattern === 1 ? old.patternBackColor : old.patternColor));
		if (old.fillColor === undefined) link(MIXED.back, old.pattern === 1 ? old.patternColor : old.patternBackColor);
	}
	link(MIXED.line, old.line?.color);
	old.sideLines?.forEach((side, i) => link(MIXED.sides[i]!, side?.color));
	if (changes.size) setTertiary(shape, changes);
}
/** What the reader notes about a shape, as an entry of the list of what is lost. */
const NOT_READ: Readonly<Record<string, string>> = {
	'border art': 'damaged border art',
};
/** Forms whose object is a drawing without text: freeforms, arcs, lines, connectors and WordArt. */
const DRAWN = [[0, 0], [19, 20], [32, 40], [136, 175]] as const;
const FIRST_GRADIENT = 128;
/** Fill type, angle, focus and the four sides of the middle, by the number of the gradient. Publisher takes other numbers for the first one. */
const GRADIENTS: Readonly<Record<number, readonly [number, number, number, ...number[]]>> = {
	128: [6, 0, 100, 0x8000, 0x8000, 0x8000, 0x8000], 129: [5, 0, 100], 130: [5, 0, 100, 0x10000, 0, 0x10000, 0], 131: [5, 0, 100, 0x10000, 0x10000, 0x10000, 0x10000],
	132: [5, 0, 100, 0, 0x10000, 0, 0x10000], 134: [7, 0xff790000, 100], 135: [7, 0xffd30000, 0], 136: [7, 0xff790000, 0], 137: [7, 0xffd30000, 100],
	138: [7, 0, 100], 139: [7, 0, 0], 140: [7, 0xffa60000, 100], 141: [7, 0xffa60000, 0], 142: [7, 0, -50], 143: [7, 0xffa60000, 50], 144: [7, 0xffd30000, -50], 145: [7, 0xff790000, -50], 146: [7, 0xffd30000, 0], 147: [7, 0xff790000, 100],
};
/** The patterns of the old formats as Publisher opens them. It saves several of its own under one old number. */
const PATTERNS: Readonly<Record<number, PptPatternName>> = {
	9: 'smallCheckerBoard', 10: 'smallGrid', 11: 'percent30', 12: 'lightDownwardDiagonal', 13: 'lightUpwardDiagonal', 14: 'lightVertical', 15: 'darkDownwardDiagonal',
	16: 'darkUpwardDiagonal', 17: 'darkVertical', 18: 'lightHorizontal', 19: 'darkHorizontal', 20: 'dottedGrid', 21: 'horizontalBrick', 22: 'diagonalBrick', 23: 'weave',
};
const PRESENTATION = '\u0002OlePres000';
const METAFILE = 3;
/** Picture of an object in its storage ([MS-OLEDS] 2.3.4), when it is a Windows metafile. */
function presentationOf(storage: Uint8Array, frame: PubRect): Uint8Array | undefined {
	const data = readCompoundFileStream(storage, [PRESENTATION]);
	if (!data || data.length < 12) return undefined;
	const view = viewOf(data);
	if (view.getUint32(0, true) !== 0xffffffff || view.getUint32(4, true) !== METAFILE) return undefined;
	const at = 8 + view.getUint32(8, true) + 24;
	if (at + 4 > data.length) return undefined;
	const size = view.getUint32(at, true);
	return size > 18 && size <= data.length - at - 4 ? pictureOf(data.subarray(at + 4, at + 4 + size), frame)?.data : undefined;
}
const emuRect = ({ x, y, width, height }: PubRect): PubRect => ({ x: emu(x), y: emu(y), width: emu(width), height: emu(height) });
function cellRecord(cell: Pub98Cell): PubField {
	const field = cellField(cell.row, cell.column, cell.row + cell.rowSpan - 1, cell.column + cell.columnSpan - 1);
	const { left, right, top, bottom } = cell.margins;
	const vertical = ['top', 'middle', 'bottom'].indexOf(cell.verticalAlignment);
	const changes = [
		...[left, right, top, bottom].map((side, i) => longField(CELL.margins + i, emu(side))),
		...(vertical > 0 ? [wordField(CELL.vertical, vertical, FT.short)] : []),
	];
	return { ...field, fields: changes.reduce((fields, change) => withField(fields, change.id, change), field.fields!) };
}

/** Build the pages; two master pages of an old file are the halves of one spread, used in turn. */
function addPages(upgrade: Upgrade, publication: Pub98Publication): void {
	const { session, lost } = upgrade;
	const first = session.pages.find((page) => page.kind === 'page')!.handle;
	const plain = session.pages.find((page) => page.kind === 'master')!.handle;
	const masters = publication.pages.filter((page) => page.kind === 'master');
	const handles = new Map<number, number>();
	let pair = 0;
	if (masters.length === 2) {
		const left = addMaster(session, { twoPages: true });
		const known = session.pages.filter((page) => page.kind === 'master').map((page) => page.handle);
		const right = known[known.indexOf(left) + 1]!;
		pair = left;
		upgrade.shapes(masters[0]!, left);
		upgrade.shapes(masters[1]!, right);
		handles.set(masters[0]!.id, left).set(masters[1]!.id, right);
	} else
		masters.forEach((master, i) => {
			const handle = i ? addMaster(session, {}) : plain;
			upgrade.shapes(master, handle);
			handles.set(master.id, handle);
		});
	for (const { id, layoutGuides } of masters) if (layoutGuides) setLayoutGuides(session, handles.get(id)!, layoutGuides);
	const pages = publication.pages.filter((page) => page.kind === 'page');
	if (!pages.length) throw new PubFormatError('The publication has no pages');
	let last = upgrade.page(first);
	pages.forEach((old, i) => {
		if (i) last = upgrade.page(addPage(session, last.id, undefined));
		const master = old.masterId === undefined ? undefined : handles.get(old.masterId);
		handles.set(old.id, last.id);
		if (master !== undefined) linkMaster(session, last.id, master);
		if (old.name) last.name = old.name.replace(/\p{Cc}/gu, ' ').slice(0, 255);
		if (old.ignoreMaster) last.ignoreMaster = true;
		upgrade.shapes(old, last.id);
	});
	if (pair) {
		deletePage(session, plain);
		renameMaster(session, pair, { abbreviation: 'A', name: 'Master Page A' });
	}
	session.quill = relinkPages(session.quill, handles, lost);
	if (masters.length > 2) lost.add('master pages of each page');
	if (publication.pages.some((page) => page.kind === 'other' && page.shapes.length)) lost.add('shapes beside the pages');
}

const withMembers = (shapes: readonly Pub98Shape[]): Pub98Shape[] => shapes.flatMap((shape) => [shape, ...withMembers(shape.children)]);
/** The new file and what the old one holds that it does not. */
export function upgradePublication(bytes: Uint8Array, publication: Pub98Publication, text: Uint8Array): { bytes: Uint8Array; lost: string[] } {
	const lost = new Set<string>();
	const session = new PubSession(buildPublication(publication.pageSize));
	const old: PubQuill = parseQuill(text);
	if (hasTextTables(old)) session.quill = upgradeText(old, session.quill, readPalette(readItems(readCompoundFileStream(bytes, ['Contents'])!)), lost);
	else if (old.stories.length) throw new PubFormatError('The publication has no text styles or fonts');
	const { colorScheme } = publication;
	if (colorScheme.some((color) => color === undefined) || colorScheme.length < 8) lost.add('scheme colours of an unknown kind');
	const known = colorScheme.map((color, i) => (color !== undefined && color !== (session.scheme[i] ?? '000000') ? color : undefined));
	if (known.some((color) => color)) setColorScheme(session, known, 'Custom');
	const all = publication.pages.flatMap((page) => withMembers(page.shapes));
	const { nodes } = listCompoundFile(bytes);
	const used = new Set(all.flatMap((shape) => (shape.object ? [shape.object.number] : [])));
	// Publisher turns a link without a picture into a rectangle in these versions and leaves its storage behind.
	if (storageNumbers(nodes).some((number) => !used.has(number))) lost.add('embedded or linked files that no shape shows');
	const upgrade = new Upgrade(session, lost, nodes);
	addPages(upgrade, publication);
	upgrade.finish();
	return { bytes: withProperties(session.encode(), bytes), lost: [...lost].sort() };
}
/** Document properties have the same form in every version. */
function withProperties(next: Uint8Array, old: Uint8Array): Uint8Array {
	const source = listCompoundFile(old).nodes;
	const { nodes, options } = listCompoundFile(next);
	return buildCompoundFile(
		nodes.map((node) => {
			const name = node.path[0]!;
			const data = node.path.length === 1 && PROPERTY_STREAMS.includes(name) ? source.find((other) => other.path.length === 1 && other.path[0] === name)?.data : undefined;
			return data ? { ...node, data } : node;
		}),
		options,
	);
}
