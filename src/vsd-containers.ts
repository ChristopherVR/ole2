/** Containers: shapes that know what lies in them, through the `Relationships` cell of both. */
import {
	readVsdNamedCell,
	setVsdFormula,
	storeVsdNamedFormula,
	vsdBoundsIn,
	vsdFormulaIn,
} from './vsd-cell-edit.js';
import { followVsdGlue, readVsdGlue } from './vsd-connections.js';
import type { VsdBounds } from './vsd-formula-eval.js';
import { parseVsdFormula, type VsdFormulaNode } from './vsd-formula-text.js';
import { VsdError, type VsdTransform } from './vsd-reader.js';
import { joinBytes, u32 } from './vsd-records.js';
import { setVsdUserRow } from './vsd-rows.js';
import { applyVsdCellEdits, editVsdSheets, type VsdPageSheets } from './vsd-shape-edit.js';
import { VSD_OBJECT_SECTION, VSD_ROW_ENDPOINTS, VSD_ROW_TRANSFORM } from './vsd-formula.js';
import type { VsdSheet } from './vsd-sheet.js';
import { addVsdHeadedBox, addVsdShape, reorderVsdShape } from './vsd-structure.js';

const LAYOUT = 0xbf;
const RELATIONSHIPS = 3;
/** Kinds of `DEPENDSON`: shapes in this container, and containers that this shape is in. */
const MEMBERS = 1;
const CONTAINERS = 4;
const MARGIN = 0.125;
const HEADING = 0.3125;

interface Relation {
	readonly kind: number;
	readonly shapes: readonly number[];
}

/** `SUM(DEPENDSON(1,Sheet.2!SheetRef(),…),…)`; undefined for any other formula. */
function relationsOf(formula: Uint8Array): Relation[] | undefined {
	let node: VsdFormulaNode;
	try {
		node = parseVsdFormula(formula);
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
	if (node.kind !== 'call' || node.name !== 'SUM') return undefined;
	const relations: Relation[] = [];
	for (const item of node.arguments) {
		if (item.kind !== 'call' || item.name !== 'DEPENDSON') return undefined;
		const [kind, ...rest] = item.arguments;
		if (kind?.kind !== 'number') return undefined;
		const shapes = rest.flatMap((shape) => (shape.kind === 'sheet' ? [shape.sheet] : []));
		if (shapes.length !== rest.length) return undefined;
		relations.push({ kind: kind.value, shapes });
	}
	return relations;
}

function encodeRelations(relations: readonly Relation[]): Uint8Array {
	const call = (count: number, fn: number): Uint8Array =>
		joinBytes([Uint8Array.of(0x81), u32(count), Uint8Array.of(fn, 0, 0, 0x40)]);
	return joinBytes([
		...relations.flatMap(({ kind, shapes }) => [
			Uint8Array.of(0x62, kind, 0),
			...shapes.map((id) =>
				joinBytes([Uint8Array.of(0x76, 0, 4), u32(0, id, 0xffffffff), Uint8Array.of(0xff, 0xff, 0)]),
			),
			call(shapes.length + 1, 0x7a),
		]),
		call(relations.length, 8),
		Uint8Array.of(0xfe),
	]);
}

/** A relationship formula without some shapes, as Visio keeps it when they are deleted. */
export function dropVsdRelations(
	type: number,
	cell: number,
	formula: Uint8Array,
	gone: ReadonlySet<number>,
): Uint8Array | undefined {
	if (type !== LAYOUT || cell !== RELATIONSHIPS) return undefined;
	const relations = relationsOf(formula);
	return (
		relations &&
		encodeRelations(
			relations.map(({ kind, shapes }) => ({ kind, shapes: shapes.filter((id) => !gone.has(id)) })),
		)
	);
}

function read(sheet: VsdSheet): Relation[] {
	const chunk = sheet.first(LAYOUT);
	const formula = chunk && vsdFormulaIn(LAYOUT, sheet.data(sheet.record(chunk)), RELATIONSHIPS);
	if (!formula) return [];
	const relations = relationsOf(formula);
	if (!relations) throw new VsdError('unsupported-relationships');
	return relations;
}

const related = (sheet: VsdSheet, kind: number): number[] =>
	read(sheet).flatMap((item) => (item.kind === kind ? item.shapes : []));

export const readVsdMembers = (sheet: VsdSheet): readonly number[] => Object.freeze(related(sheet, MEMBERS));
export const readVsdContainers = (sheet: VsdSheet): readonly number[] =>
	Object.freeze(related(sheet, CONTAINERS));

function relate(sheets: VsdPageSheets, id: number, kind: number, other: number, on: boolean): void {
	const relations = read(sheets.get(id));
	const found = relations.find((item) => item.kind === kind);
	const shapes = (found?.shapes ?? []).filter((shape) => shape !== other);
	const next = { kind, shapes: on ? [other, ...shapes] : shapes };
	const all = found ? relations.map((item) => (item === found ? next : item)) : [...relations, next];
	const text = all.map((item) => `DEPENDSON(${[item.kind, ...item.shapes.map((shape) => `Sheet.${shape}!SheetRef()`)]})`);
	storeVsdNamedFormula(sheets, id, 'Relationships', `SUM(${text})`);
}

/** Whether a shape is one that Visio treats as a container. */
export function isVsdContainer(structure: unknown): boolean {
	return structure === 'Container' || structure === 'List';
}

type Edges = Pick<VsdBounds, 'left' | 'right' | 'bottom' | 'top'>;

const union = (boxes: readonly Edges[]): Edges => ({
	left: Math.min(...boxes.map((box) => box.left)),
	right: Math.max(...boxes.map((box) => box.right)),
	bottom: Math.min(...boxes.map((box) => box.bottom)),
	top: Math.max(...boxes.map((box) => box.top)),
});
const grown = ({ left, right, bottom, top }: Edges, by: number): Edges => ({
	left: left - by,
	right: right + by,
	bottom: bottom - by,
	top: top + by,
});

/** The box that is needed, but the old one on each side where others reach as far as what is new. */
const within = (needed: Edges, wanted: Edges, others: Edges, old: Edges): Edges => ({
	left: others.left <= wanted.left ? old.left : needed.left,
	right: others.right >= wanted.right ? old.right : needed.right,
	bottom: others.bottom <= wanted.bottom ? old.bottom : needed.bottom,
	top: others.top >= wanted.top ? old.top : needed.top,
});

/** Box around the corners of a shape whose outline cannot be calculated. */
function cornersOf(transform: VsdTransform): Edges {
	const { pinX, pinY, width, height, localPinX, localPinY, angle, flipX, flipY } = transform;
	return union([[0, 0], [width, 0], [0, height], [width, height]].map(([x, y]) => {
		const dx = (x! - localPinX) * (flipX ? -1 : 1);
		const dy = (y! - localPinY) * (flipY ? -1 : 1);
		const px = pinX + dx * Math.cos(angle) - dy * Math.sin(angle);
		const py = pinY + dx * Math.sin(angle) + dy * Math.cos(angle);
		return { left: px, right: px, bottom: py, top: py };
	}));
}

function boundsOf(sheets: VsdPageSheets, ids: readonly number[], loose = false): Edges {
	return union(ids.map((id) => {
		const sheet = sheets.get(id);
		const box = vsdBoundsIn(sheets, sheet) ?? (loose && sheet.shape.transform ? cornersOf(sheet.shape.transform) : undefined);
		if (!box) throw new VsdError('unsupported-member-outline');
		return box;
	}));
}

/** Value of a user cell; undefined when the shape has no such row. */
function setting(sheets: VsdPageSheets, id: number, name: string): unknown {
	try {
		return readVsdNamedCell(sheets, id, `User.${name}`).value;
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
}

/** Room that the headings in a container take from each side of it. */
function headingRoom(sheets: VsdPageSheets, id: number, width: number, height: number): Edges {
	const room = { left: 0, right: 0, bottom: 0, top: 0 };
	for (const child of sheets.shapes) {
		if (child.parentId !== id || setting(sheets, child.id, 'msvStructureType') !== 'Heading') continue;
		// The name of the side of the heading that faces what lies in the container.
		const edge = setting(sheets, child.id, 'msvSDContainerHeadingEdge');
		const box = boundsOf(sheets, [child.id]);
		if (edge === 'Bottom') room.top = Math.max(room.top, height - box.bottom);
		if (edge === 'Top') room.bottom = Math.max(room.bottom, box.top);
		if (edge === 'Right') room.left = Math.max(room.left, box.right);
		if (edge === 'Left') room.right = Math.max(room.right, width - box.left);
	}
	return room;
}

/** Give a container the size that its members need, as Visio's own command does. With `keep`, it
 * only grows, by what `shapeIds` need. */
export function resizeVsdContainer(
	input: Uint8Array,
	pageId: number,
	containerId: number,
	keep: boolean,
	shapeIds?: readonly number[],
): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(containerId);
		const members = shapeIds ?? related(sheet, MEMBERS);
		if (!members.length) return;
		const at = (cell: number): number =>
			sheet.read({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell });
		// Visio leaves a turned container as it is.
		if (Math.abs(Math.sin(at(6))) > 1e-9 || Math.cos(at(6)) < 0) return;
		if (at(7) || at(8)) throw new VsdError('flipped-container');
		const margin = setting(sheets, containerId, 'msvSDContainerMargin') ?? 0;
		if (typeof margin !== 'number') throw new VsdError('invalid-container');
		const wanted = boundsOf(sheets, members);
		const inner = grown(wanted, margin);
		// Where another member already lies as far out, Visio makes no room.
		const others = keep ? related(sheet, MEMBERS).filter((id) => !members.includes(id)) : [];
		const beyond = others.length ? boundsOf(sheets, others) : undefined;
		const old = keep ? boundsOf(sheets, [containerId]) : undefined;
		const put = (values: readonly (readonly [cell: number, value: number])[]): void =>
			applyVsdCellEdits(sheets, containerId, values
				.filter(([cell, value]) => Math.abs(at(cell) - value) > 1e-12)
				.map(([cell, value]) => ({ address: { section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell }, value })));
		const size = (needed: Edges): Edges => {
			const box = old ? union([old, beyond ? within(needed, wanted, beyond, old) : needed]) : needed;
			put([[2, box.right - box.left], [3, box.top - box.bottom]]);
			return box;
		};
		// Headings follow the size of the container, so that comes first when it is fitted.
		if (!keep) size(inner);
		const room = headingRoom(sheets, containerId, at(2), at(3));
		const box = size({
			left: inner.left - room.left,
			right: inner.right + room.right,
			bottom: inner.bottom - room.bottom,
			top: inner.top + room.top,
		});
		// The place of the pin in the shape can follow its size.
		put([[0, box.left + at(4)], [1, box.bottom + at(5)]]);
		followVsdGlue(sheets, containerId);
	});
}

/** Move a container and everything in it, as when someone drags it in Visio. */
export function moveVsdContainer(
	input: Uint8Array,
	pageId: number,
	containerId: number,
	x: number,
	y: number,
): Uint8Array {
	if (![x, y].every(Number.isFinite)) throw new VsdError('invalid-container');
	return editVsdSheets(input, pageId, (sheets) => {
		const all = new Set([containerId]);
		for (const id of all) for (const member of related(sheets.get(id), MEMBERS)) all.add(member);
		for (const id of all) {
			const sheet = sheets.get(id);
			const flat = sheet.isOneDimensional();
			// Glued ends follow the shapes that they are glued to.
			const cells = (flat ? [0, 1, 2, 3] : [0, 1]).map((cell) => ({
				section: VSD_OBJECT_SECTION,
				row: flat ? VSD_ROW_ENDPOINTS : VSD_ROW_TRANSFORM,
				cell,
			}));
			const glued = new Set(readVsdGlue(sheet).map(({ end }) => end));
			const edits = cells
				.filter(({ cell }) => !flat || !glued.has(cell < 2 ? 'begin' : 'end'))
				.map((address) => ({ address, value: sheet.read(address) + (address.cell % 2 ? y : x) }));
			applyVsdCellEdits(sheets, id, edits);
		}
		for (const id of all) followVsdGlue(sheets, id);
	});
}

/** Put a shape into a container, or take it out. */
export function editVsdMember(
	input: Uint8Array,
	pageId: number,
	containerId: number,
	shapeId: number,
	inside: boolean,
	resize?: 'setting' | 'expand',
): Uint8Array {
	const bytes = editVsdSheets(input, pageId, (sheets) => {
		const [container, shape] = [sheets.get(containerId), sheets.get(shapeId)];
		if (inside) {
			// Nothing may contain itself, directly or not.
			const seen = new Set([shapeId]);
			for (const id of seen) {
				if (id === containerId) throw new VsdError('circular-container');
				for (const member of related(sheets.get(id), MEMBERS)) seen.add(member);
			}
			if (container.shape.parentId !== shape.shape.parentId) throw new VsdError('container-member-owner');
		} else if (!related(container, MEMBERS).includes(shapeId)) throw new VsdError('missing-container-member');
		relate(sheets, containerId, MEMBERS, shapeId, inside);
		relate(sheets, shapeId, CONTAINERS, containerId, inside);
	});
	if (!inside || !resize) return bytes;
	let mode = 0;
	editVsdSheets(bytes, pageId, (sheets) => {
		mode = Number(setting(sheets, containerId, 'msvSDContainerResize') ?? 0);
	});
	if (mode === FIT) return resizeVsdContainer(bytes, pageId, containerId, false);
	if (mode !== EXPAND && resize !== 'expand') return bytes;
	return resizeVsdContainer(bytes, pageId, containerId, true, [shapeId]);
}

export interface VsdNewContainer {
	/** Space between the frame and the shapes in it, in inches. */
	readonly margin?: number;
	readonly text?: string;
	/** A title of its own along the top, as Visio's containers have, in place of `text`. */
	readonly heading?: string;
	/** Height of the heading in inches; 0.3125 when it is left out, enough for a line of 12 points. */
	readonly headingHeight?: number;
	/** What the container does when Visio adds or deletes a member: nothing, grow, or fit. */
	readonly resize?: VsdContainerResize;
	/** Master of a container in this drawing, such as one of Visio's gallery that `addMasterFrom` took from
	 * another drawing. The container is an instance of it, with the size and the settings of the master. */
	readonly masterId?: number;
	/** Style of the heading of such a master, as Visio numbers them in `User.msvSDHeadingStyle`. */
	readonly headingStyle?: number;
}

export type VsdContainerResize = 'none' | 'expand' | 'fit';
const [EXPAND, FIT] = [1, 2];
/** What `User.msvSDContainerResize` counts. */
export const VSD_CONTAINER_RESIZE: readonly VsdContainerResize[] = ['none', 'expand', 'fit'];

/** Draw a frame around shapes, behind them, and make it their container. */
export function addVsdContainer(
	input: Uint8Array,
	pageId: number,
	shapeIds: readonly number[],
	{ margin = MARGIN, text, heading, headingHeight = HEADING, headingStyle, resize = 'none' }: VsdNewContainer = {},
): { bytes: Uint8Array; id: number } {
	const members = [...new Set(shapeIds)];
	if (headingStyle !== undefined || !members.length || !Number.isFinite(margin) || margin < 0) throw new VsdError('invalid-container');
	const mode = VSD_CONTAINER_RESIZE.indexOf(resize);
	if (mode < 0 || !(headingHeight > 0 && Number.isFinite(headingHeight))) throw new VsdError('invalid-container');
	let around: Edges | undefined;
	editVsdSheets(input, pageId, (sheets) => {
		if (members.some((id) => sheets.get(id).shape.parentId)) throw new VsdError('container-member-owner');
		around = grown(boundsOf(sheets, members, true), margin);
	});
	const { left, right, bottom } = around!;
	const top = around!.top + (heading === undefined ? 0 : headingHeight);
	const frame = { pinX: (left + right) / 2, pinY: (bottom + top) / 2, width: right - left, height: top - bottom };
	const { bytes, id } =
		heading === undefined
			? addVsdShape(input, pageId, { kind: 'rectangle', ...frame, ...(text === undefined ? {} : { text }) })
			: addVsdHeadedBox(input, pageId, frame, headingHeight, heading);
	let next = reorderVsdShape(bytes, pageId, id, 0);
	const settings = { msvStructureType: 'Container', msvSDContainerMargin: margin, msvSDContainerResize: mode };
	for (const [name, value] of Object.entries(settings)) {
		next = setVsdUserRow(next, pageId, id, name, { value });
	}
	// The title stands at the top, clear of what lies in the middle.
	if (heading === undefined) next = setVsdFormula(next, pageId, id, 'VerticalAlign', '0');
	else {
		const title = id + 1;
		// The frame lies behind the heading.
		next = setVsdFormula(next, pageId, id, 'DisplayMode', '1');
		for (const [cell, formula] of Object.entries({
			Width: `GUARD(Sheet.${id}!Width)`,
			Height: `GUARD(${headingHeight} in)`,
			PinX: `GUARD(Sheet.${id}!Width*0.5)`,
			PinY: `GUARD(Sheet.${id}!Height)`,
			LocPinY: 'GUARD(Height)',
		})) {
			next = setVsdFormula(next, pageId, title, cell, formula);
		}
		next = setVsdUserRow(next, pageId, title, 'msvStructureType', { value: 'Heading' });
		next = setVsdUserRow(next, pageId, title, 'msvSDContainerHeadingEdge', { value: 'Bottom' });
	}
	for (const member of members) next = editVsdMember(next, pageId, id, member, true);
	return { bytes: next, id };
}

