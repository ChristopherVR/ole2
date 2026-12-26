/** Edits of shapes after which Visio leads connectors anew that are glued to others. */
import { avoidedVsdPlace, clearVsdJumpsOver, leadVsdConnectors, type VsdAvoidedPlace } from './vsd-connections.js';
import { editVsdSheets } from './vsd-shape-edit.js';
import { vsdShapeTree } from './vsd-structure.js';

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
	return before ? editVsdSheets(bytes, pageId, (sheets) => leadVsdConnectors(sheets, [], { before })) : bytes;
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
