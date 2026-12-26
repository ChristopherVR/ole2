/** Containers that are instances of a master, such as those of the gallery of Visio. */
import { readVsdNamedCell, setVsdFormula } from './vsd-cell-edit.js';
import { editVsdMember, resizeVsdContainer, VSD_CONTAINER_RESIZE, type VsdNewContainer } from './vsd-containers.js';
import { joinVsdMasterLayers } from './vsd-layers.js';
import { VsdError } from './vsd-reader.js';
import { editVsdSheets, refreshVsdTextReaders } from './vsd-shape-edit.js';
import { addVsdMasterInstance, reorderVsdShape } from './vsd-structure.js';
import { replaceVsdShapeText } from './vsd-writer.js';

/** Put an instance of a container master around shapes, behind them. */
export function addVsdMasterContainer(
	input: Uint8Array,
	pageId: number,
	shapeIds: readonly number[],
	masterId: number,
	{ margin, text, heading, headingHeight, headingStyle, resize }: VsdNewContainer,
): { bytes: Uint8Array; id: number } {
	const members = [...new Set(shapeIds)];
	if (!members.length || headingHeight !== undefined) throw new VsdError('invalid-container');
	let pin = { x: 0, y: 0 };
	editVsdSheets(input, pageId, (sheets) => {
		if (members.some((id) => sheets.get(id).shape.parentId)) throw new VsdError('container-member-owner');
		const { pinX = 0, pinY = 0 } = sheets.get(members[0]!).shape.transform ?? {};
		pin = { x: pinX, y: pinY };
	});
	const added = addVsdMasterInstance(input, pageId, masterId, pin);
	const { id } = added;
	let bytes = reorderVsdShape(joinVsdMasterLayers(added, pageId).bytes, pageId, id, 0);
	const set = (name: string, value: number, unit = ''): void => {
		if (!Number.isFinite(value) || value < 0) throw new VsdError('invalid-container');
		bytes = setVsdFormula(bytes, pageId, id, `User.${name}`, `${value}${unit}`);
	};
	let title: number | undefined;
	let known = false;
	editVsdSheets(bytes, pageId, (sheets) => {
		const kind = (shape: number): unknown => {
			try {
				return readVsdNamedCell(sheets, shape, 'User.msvStructureType').value;
			} catch (error) {
				if (error instanceof VsdError) return undefined;
				throw error;
			}
		};
		known = kind(id) === 'Container' || kind(id) === 'List';
		title = sheets.shapes.find((shape) => shape.parentId === id && kind(shape.id) === 'Heading')?.id;
	});
	if (!known) throw new VsdError('not-a-container');
	if (margin !== undefined) set('msvSDContainerMargin', margin, ' in');
	if (resize !== undefined) set('msvSDContainerResize', VSD_CONTAINER_RESIZE.indexOf(resize));
	if (headingStyle !== undefined) set('msvSDHeadingStyle', headingStyle);
	for (const [shape, value] of [[title, heading], [id, text]] as const) {
		if (value === undefined) continue;
		if (shape === undefined) throw new VsdError('missing-container-heading');
		bytes = refreshVsdTextReaders(replaceVsdShapeText(bytes, pageId, shape, value.endsWith('\n') ? value : `${value}\n`), pageId, shape);
	}
	for (const member of members) bytes = editVsdMember(bytes, pageId, id, member, true);
	return { bytes: resizeVsdContainer(bytes, pageId, id, false), id };
}
