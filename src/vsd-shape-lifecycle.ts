/** Copying and deleting shapes with what other parts of the drawing keep about them. */
import { setVsdFormula, readVsdNamedCell } from './vsd-cell-edit.js';
import { dataView } from './vsd-chunks.js';
import { copyVsdShapeComments, deleteVsdShapeComments } from './vsd-comments.js';
import { VsdEdit } from './vsd-edit.js';
import { readVsdRecordLinks } from './vsd-records.js';
import { editVsdSheets, type VsdPageSheets } from './vsd-shape-edit.js';
import { VSD_ROW_ALIGN } from './vsd-sheet.js';
import { copyVsdShape, deleteVsdShape, vsdShapeTree, type VsdPoint } from './vsd-structure.js';

const ACROSS = ['AlignLeft', 'AlignCenter', 'AlignRight'] as const;
const UP = ['AlignTop', 'AlignMiddle', 'AlignBottom'] as const;

interface Aligned {
	readonly shapeId: number;
	readonly guideId: number;
	readonly x: { readonly name: string; readonly value: number };
	readonly y: { readonly name: string; readonly value: number };
}

/** Shapes that hang on a deleted guide and on one that stays. */
function heldByAnother(sheets: VsdPageSheets, gone: ReadonlySet<number>): Aligned[] {
	return sheets.shapes.flatMap((shape): Aligned[] => {
		if (gone.has(shape.id)) return [];
		const record = sheets.get(shape.id).own({ section: 1, row: VSD_ROW_ALIGN, cell: 0 });
		if (!record) return [];
		const formulas = readVsdRecordLinks(record.chunk.type, record.data)?.formulas ?? [];
		const guides = new Set(
			formulas.flatMap(({ bytes, sheets: at }) => at.map((offset) => dataView(bytes).getUint32(offset, true))),
		);
		const guideId = [...guides].find((id) => !gone.has(id));
		if (guideId === undefined || ![...guides].some((id) => gone.has(id))) return [];
		const glued = formulas.filter((item) => item.sheets.length).map((item) => item.cell);
		const cells = [ACROSS, UP].map((names, axis) => {
			const name = names.find((_, i) => glued.includes(axis * 3 + i));
			return name && { name, value: Number(readVsdNamedCell(sheets, shape.id, name).value) };
		});
		const [x, y] = cells;
		return x && y ? [{ shapeId: shape.id, guideId, x, y }] : [];
	});
}

/** Delete a shape. Shapes glued to a deleted guide stay where they are, on the guide that is left if
 * there were two. */
export function deleteVsdShapeOrGuide(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	const tree = vsdShapeTree(new VsdEdit(input).page(pageId), shapeId);
	const gone = new Set(tree.map((shape) => shape.id));
	let bytes = input;
	if (tree.some((shape) => shape.kind === 'guide')) {
		let held: Aligned[] = [];
		editVsdSheets(input, pageId, (sheets) => {
			held = heldByAnother(sheets, gone);
		});
		for (const { shapeId: id, guideId, x, y } of held) {
			const guide = `Sheet.${guideId}!`;
			const line = `${guide}PinX,${guide}PinY,${guide}Angle`;
			const point = `${x.value} in,${y.value} in,${guide}Angle+90 deg`;
			bytes = setVsdFormula(bytes, pageId, id, x.name, `INTERSECTX(${line},${point})`);
			bytes = setVsdFormula(bytes, pageId, id, y.name, `INTERSECTY(${line},${point})`);
		}
	}
	return deleteVsdShape(deleteVsdShapeComments(bytes, pageId, gone), pageId, shapeId);
}

/** Copy a shape with the comments on it. */
export function duplicateVsdShapeWithComments(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	offset: VsdPoint,
): { bytes: Uint8Array; id: number } {
	const { bytes, id } = copyVsdShape(input, pageId, shapeId, offset);
	const tree = vsdShapeTree(new VsdEdit(input).page(pageId), shapeId);
	const copies = new Map(tree.map((shape, i) => [shape.id, id + i]));
	return { bytes: copyVsdShapeComments(bytes, pageId, copies), id };
}
