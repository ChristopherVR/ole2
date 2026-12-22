/**
 * Copying and deleting main masters, and moving slides from one to another.
 *
 * @module ppt/edit/masters
 */

import { OA, RT } from '../record-types.js';
import { allShapes } from './drawing-ids.js';
import { entryOf, insertEntry, LIST_MASTERS, LIST_SLIDES, listEntries, persistAtom, type ListEntry } from './outline.js';
import { childOf, cloneNode, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getProp, PROP, setProps } from './shape-props.js';
import { drawingOf, FSP } from './shape-tree.js';
import { cloneSheet, dropSheet, masterIdOf, slideAtom } from './slide-structure.js';
import { refuse } from './text-body.js';

const FIRST_MASTER_ID = 0x80000000;
/** Identity of a master among those of newer versions, which store every layout as a master of its own. */
const RT_ORIGINAL_ID = 0x041c;
const RT_COMPOSITE_ID = 0x041d;
const RT_CONTENT_INFO = 0x041e;
/** Layout a slide of a newer version uses. */
const RT_CONTENT_ID = 0x0422;
const MASTER_REF = 12;
const FLAGS = 20;
const FOLLOW_SCHEME = 2;
/** Placeholders of a master that can stand in for each other: a title and a centred one, a text and a subtitle. */
const SAME_ROLE: Readonly<Record<number, number>> = { 1: 3, 3: 1, 2: 4, 4: 2 };

const without = (sheet: PptNode, types: readonly number[]): void => {
	sheet.children = sheet.children!.filter((node) => !types.includes(node.type));
};
const number = (sheet: PptNode, type: number): number | undefined => {
	const data = childOf(sheet, type)?.data;
	return data && data.length >= 4 ? viewOf(data).getUint32(0, true) : undefined;
};
const isMain = (session: EditSession, entry: ListEntry): boolean => session.read(entry.persistId).type === RT.MainMaster;
/** Sheets that follow a master: slides and title masters. */
const followers = (session: EditSession, id: number): number =>
	[LIST_SLIDES, LIST_MASTERS]
		.flatMap((kind) => listEntries(session.document, kind))
		.filter((entry) => childOf(session.read(entry.persistId), RT.SlideAtom) && session.read(entry.persistId).type === RT.Slide && masterIdOf(session.read(entry.persistId)) === id).length;

export function duplicateMaster(session: EditSession, persistId: number): number {
	const document = session.editDocument();
	const source = entryOf(document, LIST_MASTERS, persistId);
	const entries = listEntries(document, LIST_MASTERS);
	const id = entries.reduce((most, entry) => Math.max(most, entry.id + 1), FIRST_MASTER_ID);
	if (id > 0xffffffff) refuse('Presentation has no free master identifiers');
	const copy = cloneSheet(session, document, session.read(source.persistId), id);
	without(copy, [RT_ORIGINAL_ID, RT_COMPOSITE_ID, RT_CONTENT_INFO]);
	const copyId = session.create(copy);
	insertEntry(document, LIST_MASTERS, [persistAtom(copyId, id, 0)], entries[entries.length - 1]);
	return copyId;
}

export function deleteMaster(session: EditSession, persistId: number): void {
	const document = session.editDocument();
	const own = entryOf(document, LIST_MASTERS, persistId);
	const original = number(session.read(persistId), RT_ORIGINAL_ID);
	const main = listEntries(document, LIST_MASTERS).filter((entry) => isMain(session, entry));
	// The layouts of a master go with it.
	const layouts = original === undefined ? [] : main.filter((entry) => entry !== own && entry.persistId !== persistId && number(session.read(entry.persistId), RT_COMPOSITE_ID) === original);
	const removed = [own, ...layouts];
	if (removed.some((entry) => followers(session, entry.id))) refuse('Master is followed by a slide or a title master');
	if (removed.length >= main.length) refuse('A presentation needs a main master');
	for (const { persistId: id } of removed) dropSheet(session, document, entryOf(document, LIST_MASTERS, id));
}

/** Placeholder a master's shape stands for. */
function roleOf(shape: PptNode): number | undefined {
	const client = childOf(shape, OA.ClientData);
	return client && childOf(client, RT.OEPlaceholderAtom)?.data?.[4];
}
const idOf = (shape: PptNode): number => viewOf(childOf(shape, OA.FSP)!.data!).getUint32(0, true);

export function followMaster(session: EditSession, slidePersistId: number, masterId: number): void {
	const masters = listEntries(session.document, LIST_MASTERS);
	const target = masters.find((entry) => entry.id === masterId) ?? refuse('Master is not part of the presentation');
	const slide = session.edit(slidePersistId, 'Slide');
	const old = masterIdOf(slide);
	if (old === masterId) return;
	const source = masters.find((entry) => entry.id === old);
	const sheet = session.read(target.persistId);
	const bases = new Map(source ? [...allShapes(drawingOf(session.read(source.persistId)))].map((shape) => [idOf(shape), shape]) : []);
	const places = new Map([...allShapes(drawingOf(sheet))].flatMap((shape) => (roleOf(shape) === undefined ? [] : [[roleOf(shape)!, shape] as const])));
	for (const shape of allShapes(drawingOf(slide))) {
		const base = getProp(shape, PROP.masterShape);
		if (!base) continue;
		const before = bases.get(base);
		const role = before && roleOf(before);
		const next = role === undefined ? undefined : (places.get(role) ?? places.get(SAME_ROLE[role] ?? -1));
		setProps(shape, new Map([[PROP.masterShape, next && idOf(next)]]));
		// One that sits where its old master puts it moves to where the new one does.
		const [own, old, target] = [shape, before, next].map((node) => node && childOf(node, OA.ClientAnchor));
		if (own?.data && old?.data && target?.data && own.data.length === old.data.length && own.data.every((byte, i) => byte === old.data![i])) own.data = new Uint8Array(target.data);
		if (next === undefined) patched(childOf(shape, OA.FSP)!, (view) => view.setUint32(4, view.getUint32(4, true) & ~FSP.hasMaster, true));
	}
	patched(slideAtom(slide), (view) => view.setUint32(MASTER_REF, masterId, true));
	without(slide, [RT_CONTENT_ID]);
	// A slide that follows the scheme of its master keeps a copy of it.
	const isScheme = (node: PptNode): boolean => node.type === RT.ColorSchemeAtom && node.instance === 1;
	const scheme = sheet.children!.find(isScheme);
	const at = slide.children!.findIndex(isScheme);
	if (scheme && at >= 0 && viewOf(slideAtom(slide).data!).getUint16(FLAGS, true) & FOLLOW_SCHEME) slide.children![at] = cloneNode(scheme);
}
