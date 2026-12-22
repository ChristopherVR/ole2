/** Containers: shapes that know what lies in them, through the `Relationships` cell of both. */
import { setVsdFormula, storeVsdNamedFormula, vsdFormulaIn } from './vsd-cell-edit.js';
import { parseVsdFormula, type VsdFormulaNode } from './vsd-formula-text.js';
import { VsdError } from './vsd-reader.js';
import { joinBytes, u32 } from './vsd-records.js';
import { setVsdUserRow } from './vsd-rows.js';
import { editVsdSheets, type VsdPageSheets } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';
import { addVsdShape, reorderVsdShape } from './vsd-structure.js';

const LAYOUT = 0xbf;
const RELATIONSHIPS = 3;
/** Kinds of `DEPENDSON`: shapes in this container, and containers that this shape is in. */
const MEMBERS = 1;
const CONTAINERS = 4;
const MARGIN = 0.125;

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

/** Put a shape into a container, or take it out. */
export function editVsdMember(
	input: Uint8Array,
	pageId: number,
	containerId: number,
	shapeId: number,
	inside: boolean,
): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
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
}

export interface VsdNewContainer {
	/** Space between the frame and the shapes in it, in inches. */
	readonly margin?: number;
	readonly text?: string;
}

/** Draw a frame around shapes, behind them, and make it their container. */
export function addVsdContainer(
	input: Uint8Array,
	pageId: number,
	shapeIds: readonly number[],
	{ margin = MARGIN, text }: VsdNewContainer = {},
): { bytes: Uint8Array; id: number } {
	const members = [...new Set(shapeIds)];
	if (!members.length || !Number.isFinite(margin) || margin < 0) throw new VsdError('invalid-container');
	const xs: number[] = [];
	const ys: number[] = [];
	editVsdSheets(input, pageId, (sheets) => {
		for (const id of members) {
			const { shape } = sheets.get(id);
			const { transform, parentId } = shape;
			if (parentId || !transform) throw new VsdError('container-member-owner');
			const { pinX, pinY, width, height, localPinX, localPinY, angle, flipX, flipY } = transform;
			for (const [x, y] of [[0, 0], [width, 0], [0, height], [width, height]] as const) {
				const dx = (x - localPinX) * (flipX ? -1 : 1);
				const dy = (y - localPinY) * (flipY ? -1 : 1);
				xs.push(pinX + dx * Math.cos(angle) - dy * Math.sin(angle));
				ys.push(pinY + dx * Math.sin(angle) + dy * Math.cos(angle));
			}
		}
	});
	const [left, right] = [Math.min(...xs) - margin, Math.max(...xs) + margin];
	const [bottom, top] = [Math.min(...ys) - margin, Math.max(...ys) + margin];
	const { bytes, id } = addVsdShape(input, pageId, {
		kind: 'rectangle',
		pinX: (left + right) / 2,
		pinY: (bottom + top) / 2,
		width: right - left,
		height: top - bottom,
		...(text === undefined ? {} : { text }),
	});
	let next = reorderVsdShape(bytes, pageId, id, 0);
	const settings = { msvStructureType: 'Container', msvSDContainerMargin: margin, msvSDContainerResize: 0 };
	for (const [name, value] of Object.entries(settings)) {
		next = setVsdUserRow(next, pageId, id, name, { value });
	}
	// The title stands at the top, clear of what lies in the middle.
	next = setVsdFormula(next, pageId, id, 'VerticalAlign', '0');
	for (const member of members) next = editVsdMember(next, pageId, id, member, true);
	return { bytes: next, id };
}

