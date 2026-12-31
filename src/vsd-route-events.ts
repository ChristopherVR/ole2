/** Edits of shapes after which Visio leads connectors anew that are glued to others. */
import { readVsdNamedCell, setVsdFormula, type VsdFormulaResult } from './vsd-cell-edit.js';
import { avoidedVsdPlace, clearVsdJumpsOver, leadVsdConnectors, orderVsdJumps, unusualVsdLines, type VsdAvoidedPlace } from './vsd-connections.js';
import { noteVsdLineOrder } from './vsd-routing.js';
import { editVsdSheets } from './vsd-shape-edit.js';
import { reorderVsdShape, vsdShapeTree } from './vsd-structure.js';

/** Lead connectors as Visio does after a shape that they avoid was deleted. */
export function leadAfterVsdDeletion(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	remove: (input: Uint8Array) => Uint8Array,
): Uint8Array {
	let before: VsdAvoidedPlace | undefined;
	const ready = editVsdSheets(input, pageId, (sheets) => {
		before = avoidedVsdPlace(sheets, shapeId, true);
		clearVsdJumpsOver(sheets, new Set(vsdShapeTree(sheets.page, shapeId).map(({ id }) => id)));
	});
	const bytes = remove(ready);
	return before ? editVsdSheets(bytes, pageId, (sheets) => leadVsdConnectors(sheets, [], { before, reach: 'node' })) : bytes;
}

/** Lead connectors as Visio does after a shape was added. */
export function leadAroundVsdShape(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) =>
		leadVsdConnectors(sheets, [], { after: avoidedVsdPlace(sheets, shapeId), added: new Set([shapeId]) }));
}

/** Lead connectors as Visio does when shapes get their first connector, which it draws only then. */
export function leadBeforeVsdConnector(input: Uint8Array, pageId: number, shapeIds: readonly number[]): Uint8Array {
	return shapeIds.reduce((bytes, id, i) => editVsdSheets(bytes, pageId, (sheets) => {
		const before = new Set(shapeIds.slice(0, i));
		if (!sheets.shapes.some((shape) => shape.id === id) || avoidedVsdPlace(sheets, id, false, before)) return;
		const joined = new Set([...before, id]);
		leadVsdConnectors(sheets, [], { after: avoidedVsdPlace(sheets, id, false, joined), joined });
	}), input);
}

/** Change a cell of a shape. The cell `ObjType` decides whether connectors avoid the shape, so Visio leads
 * those near it anew as if it came or went. */
export function setVsdShapeFormula(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	name: string,
	text: string,
	result?: VsdFormulaResult,
): Uint8Array {
	const edit = (bytes: Uint8Array): Uint8Array => setVsdFormula(bytes, pageId, shapeId, name, text, result);
	if (!/^objtype$/i.test(name.trim())) return edit(input);
	const placeIn = (bytes: Uint8Array): VsdAvoidedPlace | undefined => {
		let place: VsdAvoidedPlace | undefined;
		editVsdSheets(bytes, pageId, (sheets) => {
			if (sheets.shapes.some(({ id }) => id === shapeId)) place = avoidedVsdPlace(sheets, shapeId);
		});
		return place;
	};
	const before = placeIn(input);
	const bytes = edit(input);
	const after = placeIn(bytes);
	if (!before === !after) return bytes;
	return editVsdSheets(bytes, pageId, (sheets) =>
		leadVsdConnectors(sheets, [], before ? {
			before, reach: Number(readVsdNamedCell(sheets, shapeId, 'ObjType').value) === 0 ? 'avenue' : 'node',
		} : { after, added: new Set([shapeId]) }));
}

/** Give a shape another place among the others. Where the order of lines says which one jumps over another,
 * Visio draws a connector again that is moved this way, even to the place that it has. */
export function leadAfterVsdReorder(input: Uint8Array, pageId: number, shapeId: number, index: number): Uint8Array {
	let unusual: ReadonlySet<number> | undefined;
	const ready = editVsdSheets(input, pageId, (sheets) => {
		unusual = unusualVsdLines(sheets, shapeId);
	});
	const bytes = reorderVsdShape(ready, pageId, shapeId, index);
	if (!unusual) return bytes;
	noteVsdLineOrder(pageId);
	return editVsdSheets(bytes, pageId, (sheets) => orderVsdJumps(sheets, shapeId, unusual!));
}
