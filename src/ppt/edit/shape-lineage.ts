/**
 * Where a shape takes the properties it does not state: its master shape and the
 * defaults of the presentation, with the colours of its sheet.
 *
 * @module ppt/edit/shape-lineage
 */

import { listMasters } from './model.js';
import type { PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { propertyChain } from './shape-format.js';
import { getProp, PROP } from './shape-props.js';
import { findShape, FSP, shapeFlags, type FoundShape } from './shape-tree.js';
import { sheetScheme } from './text-access.js';

export function shapeLineage(session: EditSession, persistId: number, { shape }: FoundShape): { chain: PptNode[]; scheme?: readonly string[] } {
	const masterId = shapeFlags(shape) & FSP.hasMaster ? getProp(shape, PROP.masterShape) : undefined;
	const scheme = sheetScheme(session, persistId);
	let master: PptNode | undefined;
	if (masterId)
		for (const sheet of listMasters(session.pkg)) {
			try {
				master = findShape(session.read(sheet.persistId), masterId).shape;
				break;
			} catch {
				/* another master owns the shape */
			}
		}
	return { chain: propertyChain(shape, session.document, master), ...(scheme ? { scheme } : {}) };
}
