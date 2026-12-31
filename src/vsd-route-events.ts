/** Edits of shapes after which Visio leads connectors anew that are glued to others. */
import { readVsdNamedCell, setVsdFormula, type VsdFormulaResult } from './vsd-cell-edit.js';
import { avoidedVsdPlace, clearVsdJumpsOver, leadVsdConnectors, movedVsdPlace, orderVsdJumps, unusualVsdLines, type VsdAvoidedPlace } from './vsd-connections.js';
import { noteVsdLineOrder, reportVsdRoute } from './vsd-routing.js';
import { VsdError } from './vsd-reader.js';
import { editVsdSheets } from './vsd-shape-edit.js';
import { reorderVsdShape, vsdShapeTree } from './vsd-structure.js';

/** Lead connectors as Visio does after a shape was deleted. */
export function leadAfterVsdDeletion(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	remove: (input: Uint8Array) => Uint8Array,
): Uint8Array {
	let before: VsdAvoidedPlace | undefined;
	const ready = editVsdSheets(input, pageId, (sheets) => {
		before = movedVsdPlace(sheets, shapeId, true);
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

/** Lead connectors as Visio does before it draws a new one between two shapes: those that these have already, and
 * those near one of the two. */
export function leadBeforeVsdConnector(input: Uint8Array, pageId: number, shapeIds: readonly [number, number]): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		if (shapeIds.some((id) => !sheets.shapes.some((shape) => shape.id === id))) return;
		const joined = new Set(shapeIds);
		const [after, beside] = shapeIds.map((id) => avoidedVsdPlace(sheets, id, false, joined));
		const joining = shapeIds.filter((id) => !avoidedVsdPlace(sheets, id)).flatMap((id) => avoidedVsdPlace(sheets, id, false, joined) ?? []);
		leadVsdConnectors(sheets, [], { after, beside, joined, joining });
	});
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
			if (sheets.shapes.some(({ id }) => id === shapeId)) place = movedVsdPlace(sheets, shapeId, false);
		});
		return place;
	};
	const before = placeIn(input);
	const bytes = edit(input);
	const after = placeIn(bytes);
	if (!before && !after || before && after && before.isPassed === after.isPassed) return bytes;
	const isLeaving = !after || before && !before.isPassed;
	return editVsdSheets(bytes, pageId, (sheets) =>
		leadVsdConnectors(sheets, [], isLeaving ? {
			before, reach: Number(readVsdNamedCell(sheets, shapeId, 'ObjType').value) === 0 ? 'avenue' : 'node',
		} : { after, added: new Set([shapeId]) }));
}

/** Lead a connector as Visio does when it gets another place in the order. Where its path is not known it stays. */
function leadReordered(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	try {
		return editVsdSheets(input, pageId, (sheets) => leadVsdConnectors(sheets, [], { reordered: shapeId }));
	} catch (error) {
		if (!(error instanceof VsdError) || (error.reason !== 'glued-connector' && error.reason !== 'obstructed-connector')) throw error;
		reportVsdRoute(pageId, shapeId, error.reason);
		return input;
	}
}

/** Give a shape another place among the others. Where the order of lines says which one jumps over another,
 * Visio draws a connector again that is moved this way, even to the place that it has. */
export function leadAfterVsdReorder(input: Uint8Array, pageId: number, shapeId: number, index: number): Uint8Array {
	let unusual: ReadonlySet<number> | undefined;
	const ready = editVsdSheets(input, pageId, (sheets) => {
		unusual = unusualVsdLines(sheets, shapeId);
	});
	const moved = reorderVsdShape(ready, pageId, shapeId, index);
	const bytes = moved === ready ? moved : leadReordered(moved, pageId, shapeId);
	if (!unusual) return bytes;
	noteVsdLineOrder(pageId);
	return editVsdSheets(bytes, pageId, (sheets) => orderVsdJumps(sheets, shapeId, unusual!));
}
