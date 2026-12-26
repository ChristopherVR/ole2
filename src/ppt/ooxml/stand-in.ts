/**
 * Shapes whose binary records only stand in for the OOXML copy: PowerPoint stores
 * a picture of the shape, or a group of such a picture and a text box. Their
 * fill, line and picture are read from and written to the copy.
 *
 * @module ppt/ooxml/stand-in
 */

import { OA, RT } from '../record-types.js';
import { entryOf, LIST_MASTERS, listEntries } from '../edit/outline.js';
import { childOf, type PptNode } from '../edit/record-node.js';
import type { EditSession } from '../edit/session.js';
import { hasMirror } from '../edit/shape-props.js';
import { FSP, fspOf, shapeFlags, type FoundShape } from '../edit/shape-tree.js';
import { masterIdOf } from '../edit/slide-structure.js';
import { copyOf, guarded, isStandIn, PICTURE_FRAME, type ShapeCopy } from './shape-copy.js';
import { attribute, child, elements, parseXml } from './xml.js';
import { ZipPackage } from './zip.js';

const RT_THEME = 0x040e;

/** Copy that decides how a shape looks; undefined unless this session keeps copies in step. */
export function standIn(session: EditSession, shape: PptNode): ShapeCopy | undefined {
	if (!session.updateMirrors || !hasMirror(shape)) return undefined;
	const copy = copyOf(shape);
	return isStandIn(shape, copy) ? copy : undefined;
}
/** Change the copy of a stand-in. False when the shape is not one. */
export function editCopy(session: EditSession, shape: PptNode, change: (copy: ShapeCopy) => void): boolean {
	const copy = standIn(session, shape);
	if (!copy) return false;
	// The binary records stay as they are, so the checksum still fits.
	guarded(() => {
		change(copy);
		copy.store(shape, false);
	});
	return true;
}
/** Text that only the copy holds, because the binary shape is a picture. */
export const heldText = (session: EditSession, shape: PptNode): string | undefined => (shapeFlags(shape) & FSP.group ? undefined : standIn(session, shape)?.text);

/** Shapes that take the link of a shape. PowerPoint also gives that of a stand-in group to its picture. */
export function linkOwners(session: EditSession, { shape, unit }: FoundShape): PptNode[] {
	if (!(shapeFlags(shape) & FSP.group) || !standIn(session, shape)) return [shape];
	return [shape, ...unit.children!.filter((node) => node.type === OA.SpContainer && fspOf(node).instance === PICTURE_FRAME)];
}

/** Line widths in EMU that the theme of a sheet defines. */
export function themeLines(session: EditSession, persistId: number): number[] {
	try {
		const sheet = session.read(persistId);
		const entry = sheet.type === RT.MainMaster ? entryOf(session.document, LIST_MASTERS, persistId) : listEntries(session.document, LIST_MASTERS).find((item) => item.id === masterIdOf(sheet));
		const data = entry && childOf(session.read(entry.persistId), RT_THEME)?.data;
		if (!data) return [];
		const theme = new ZipPackage(data);
		const name = theme.names.find((item) => /\/theme\d*\.xml$/.test(item));
		const { root } = parseXml(new TextDecoder().decode(theme.read(name ?? '')));
		const lines = child(child(child(root, 'a:themeElements'), 'a:fmtScheme'), 'a:lnStyleLst');
		return lines ? elements(lines).map((line) => Number(attribute(line, 'w') ?? 9525)) : [];
	} catch {
		return [];
	}
}
