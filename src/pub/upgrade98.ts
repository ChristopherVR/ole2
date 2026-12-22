/**
 * Write the content of a Publisher 98 or 2000 file into a new publication of
 * the current format. The text stream is carried over; pages, shapes, tables
 * and pictures are made again from what the reader finds.
 *
 * @module pub/upgrade98
 */

import { buildCompoundFile, listCompoundFile } from '../ole2-tree-write.js';
import { setProps } from '../ppt/edit/shape-props.js';
import { buildPublication } from './create.js';
import { setColorScheme } from './edit-scheme.js';
import { addMaster, addPage, deletePage, linkMaster, renameMaster } from './edit-pages.js';
import { addFrame, addStoryTable, cellField, group, numberFrames } from './edit-shapes.js';
import { CELL } from './edit-table.js';
import { deleteStory } from './edit-text.js';
import { FT, longField, PubFormatError, withField, wordField, type PubField } from './fields.js';
import { COLUMN_PROPS, PubPage, PubShape, type PubRect } from './model.js';
import { EMU } from './publisher98-shapes.js';
import type { Pub98Arrow, Pub98Cell, Pub98Line, Pub98Page, Pub98Publication, Pub98Shape } from './publisher98-types.js';
import { parseQuill, type PubQuill } from './quill.js';
import { PubSession } from './session.js';
import type { PubHost } from './text-model.js';
import { hasTextTables, relinkPages, upgradeText } from './upgrade98-text.js';

const PROPERTY_STREAMS = ['\u0005SummaryInformation', '\u0005DocumentSummaryInformation'];
const FULL_TURN = 360;
const turned = (degrees: number): number => ((degrees % FULL_TURN) + FULL_TURN) % FULL_TURN;
const emu = (points: number): number => Math.round(points * EMU);

class Upgrade {
	readonly session: PubSession;
	readonly lost: Set<string>;
	readonly #host: PubHost;
	readonly #stories: ReadonlySet<number>;
	/** Frames of each story with their place in the chain. */
	readonly #frames = new Map<number, { handle: number; order: number }[]>();
	readonly #tables = new Set<number>();

	constructor(session: PubSession, lost: Set<string>) {
		this.session = session;
		this.lost = lost;
		this.#host = { view: () => session, edit: (change) => change(session) };
		this.#stories = new Set(session.quill.stories.map((story) => story.id));
	}
	page(handle: number): PubPage {
		return new PubPage(this.#host, handle);
	}
	shapes(page: Pub98Page, handle: number, shift = 0): void {
		for (const shape of page.shapes) this.#add(shape, handle, shift);
	}
	/** Add a shape with everything known about it; undefined when it has no counterpart. */
	#add(old: Pub98Shape, page: number, shift: number): PubShape | undefined {
		for (const item of old.notRead) this.lost.add(NOT_READ[item] ?? item);
		const frame = { ...old.frame, x: old.frame.x + shift, width: Math.max(old.frame.width, 0), height: Math.max(old.frame.height, 0) };
		if (old.type === 'group') return this.#group(old, page, shift);
		const handle = this.#make(old, page, frame);
		if (handle === undefined) return undefined;
		const shape = new PubShape(this.#host, handle);
		if (old.alternativeText) shape.alternativeText = old.alternativeText.replace(/[^\P{Cc}\t\r\n]/gu, ' ').slice(0, 4096);
		if (old.type === 'table') return shape;
		if (old.rotationDegrees) shape.rotationDegrees = old.rotationDegrees;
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
				if (!old.picture) this.lost.add('pictures of an unknown kind, now empty frames');
				const shape = old.picture ? target.addPicture(old.picture.data, { ...frame, fileName: `picture.${old.picture.format}` }) : target.addShape('rectangle', frame);
				if (!old.picture) shape.setFill({ visible: false });
				return shape.id;
			}
			case 'rectangle':
			case 'ellipse':
			case 'shape': {
				const preset = old.type === 'shape' ? old.presetType : old.type;
				if (!preset) this.lost.add('forms of an unknown kind, now rectangles');
				const shape = target.addShape(preset ?? 'rectangle', frame);
				if (old.flipHorizontal) shape.flipHorizontal = true;
				if (old.flipVertical) shape.flipVertical = true;
				this.#look(old, shape);
				return shape.id;
			}
			default:
				this.lost.add('embedded objects, WordArt and other special objects');
				return undefined;
		}
	}
	#look(old: Pub98Shape, shape: PubShape): void {
		if (old.type !== 'line') {
			const color = old.fillColor ?? old.patternColor;
			if (old.fillColor === undefined) this.lost.add('patterns and gradients, now one colour');
			if (old.fillColor === null) shape.setFill({ visible: false });
			else if (color) shape.setFill({ type: 'solid', color });
		}
		let line = old.line;
		if (old.sideLines) {
			this.lost.add('different lines on the sides of a shape, now one line');
			line = old.sideLines.find((side) => side) ?? null;
		}
		if (!line) shape.setLine({ visible: false });
		else shape.setLine({ visible: true, widthPoints: line.widthPoints, color: this.#lineColor(line) });
	}
	#lineColor(line: Pub98Line): NonNullable<Pub98Line['color']> {
		if (!line.color) this.lost.add('colours of an unknown kind');
		return line.color ?? { rgb: '000000' };
	}
	#arrow(end: Pub98Arrow): Required<Pub98Arrow> {
		if (!end.type) this.lost.add('arrowheads of an unknown kind, now triangles');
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
			if (cell.fillColor) target.fillColor = cell.fillColor;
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
	#group(old: Pub98Shape, page: number, shift: number): PubShape | undefined {
		const members = old.children.flatMap((child) => this.#add(child, page, shift) ?? []);
		const taken = members.filter((shape) => shape.type !== 'table');
		if (taken.length !== members.length) this.lost.add('tables in groups, now beside them');
		if (taken.length < 2) return taken[0];
		const angle = old.rotationDegrees;
		const seen = taken[0]!.frame;
		if (angle) {
			const [x, y] = [old.frame.x + shift + old.frame.width / 2, old.frame.y + old.frame.height / 2];
			const radians = (-angle * Math.PI) / 180;
			for (const shape of taken) {
				const { frame } = shape;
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
/** What the reader notes about a shape, as an entry of the list of what is lost. */
const NOT_READ: Readonly<Record<string, string>> = {
	shadow: 'shadows',
	'border art': 'border art',
	'stored drawing': 'drawn forms that the file holds as pictures, which stay pictures',
	'adjusted form': 'proportions of adjustable forms, now those of a new shape',
};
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
		const half = publication.pageSize.width / 2;
		upgrade.shapes(masters[0]!, left, half);
		upgrade.shapes(masters[1]!, right, -half);
		handles.set(masters[0]!.id, left).set(masters[1]!.id, right);
	} else
		masters.forEach((master, i) => {
			const handle = i ? addMaster(session, {}) : plain;
			upgrade.shapes(master, handle);
			handles.set(master.id, handle);
		});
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

/** The new file and what the old one holds that it does not. */
export function upgradePublication(bytes: Uint8Array, publication: Pub98Publication, text: Uint8Array): { bytes: Uint8Array; lost: string[] } {
	const lost = new Set<string>(['margin guides']);
	const session = new PubSession(buildPublication(publication.pageSize));
	const old: PubQuill = parseQuill(text);
	if (hasTextTables(old)) session.quill = upgradeText(old, session.quill, lost);
	else if (old.stories.length) throw new PubFormatError('The publication has no text styles or fonts');
	const { colorScheme } = publication;
	if (colorScheme.some((color) => color === undefined) || colorScheme.length < 8) lost.add('scheme colours of an unknown kind');
	const known = colorScheme.map((color, i) => (color !== undefined && color !== (session.scheme[i] ?? '000000') ? color : undefined));
	if (known.some((color) => color)) setColorScheme(session, known, 'Custom');
	const types = new Set(publication.pages.flatMap((page) => page.shapes.map((shape) => shape.type)));
	if (types.has('picture')) lost.add('cropping of pictures');
	if (types.has('textBox') && types.size > 1) lost.add('changed text wrapping around shapes');
	const upgrade = new Upgrade(session, lost);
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
