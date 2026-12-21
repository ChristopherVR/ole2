/**
 * The slide, master and notes lists of the document container and the outline
 * texts stored between their entries ([MS-PPT] 2.4.14).
 *
 * @module ppt/edit/outline
 */

import { PptParseError } from '../record-stream.js';
import { OA, RT } from '../record-types.js';
import { atom, childrenOf, container, patched, viewOf, type PptNode } from './record-node.js';
import { dropOutlineProps } from './prog-tags.js';
import { shapesOf } from './shape-tree.js';
import { refuse, textGroupEnd } from './text-body.js';

export const LIST_SLIDES = 0;
export const LIST_MASTERS = 1;
export const LIST_NOTES = 2;

export interface ListEntry {
	list: PptNode;
	persistAtom: PptNode;
	persistId: number;
	/** Slide, master or notes identifier, depending on the list. */
	id: number;
}
export function listEntries(document: PptNode, kind: number): ListEntry[] {
	const entries: ListEntry[] = [];
	for (const list of childrenOf(document, RT.SlideListWithText)) {
		if (list.instance !== kind) continue;
		for (const node of childrenOf(list, RT.SlidePersistAtom)) {
			if (node.data?.length !== 20) throw new PptParseError('Invalid slide persist atom');
			const view = viewOf(node.data);
			entries.push({
				list,
				persistAtom: node,
				persistId: view.getUint32(0, true),
				id: view.getUint32(12, true),
			});
		}
	}
	return entries;
}
export function entryOf(document: PptNode, kind: number, persistId: number): ListEntry {
	const found = listEntries(document, kind).filter((entry) => entry.persistId === persistId);
	if (found.length !== 1) refuse('Slide identity is missing or ambiguous');
	return found[0]!;
}
/** An entry's persist atom and the outline records that follow it. */
export function entryRecords(entry: ListEntry): PptNode[] {
	const records = entry.list.children!;
	const start = records.indexOf(entry.persistAtom);
	let end = start + 1;
	while (end < records.length && records[end]!.type !== RT.SlidePersistAtom) end++;
	return records.slice(start, end);
}
export function removeEntry(document: PptNode, entry: ListEntry): PptNode[] {
	const records = entryRecords(entry);
	entry.list.children = entry.list.children!.filter((node) => !records.includes(node));
	// A list without entries must not exist.
	if (!entry.list.children.length)
		document.children = document.children!.filter((node) => node !== entry.list);
	return records;
}
/** Insert records after an entry, or at the start of the list without one. */
export function insertEntry(
	document: PptNode,
	kind: number,
	records: readonly PptNode[],
	after: ListEntry | undefined,
): void {
	if (after) {
		const list = after.list.children!;
		const last = entryRecords(after).pop()!;
		list.splice(list.indexOf(last) + 1, 0, ...records);
		return;
	}
	const existing = childrenOf(document, RT.SlideListWithText).find((node) => node.instance === kind);
	if (existing?.children) {
		existing.children.unshift(...records);
		return;
	}
	const children = document.children!;
	// Masters, slides and notes come in this order after the drawing group.
	const before = (type: number, instances: readonly number[]): number => {
		let at = -1;
		children.forEach((node, index) => {
			if (node.type === type && (type !== RT.SlideListWithText || instances.includes(node.instance)))
				at = index;
		});
		return at;
	};
	let at = kind === LIST_NOTES ? before(RT.SlideListWithText, [LIST_SLIDES]) : -1;
	if (at < 0) at = before(RT.HeadersFooters, []);
	if (at < 0) at = before(RT.List, []);
	if (at < 0) at = before(RT.SlideListWithText, [LIST_MASTERS]);
	if (at < 0) throw new PptParseError('Presentation has no master list');
	children.splice(at + 1, 0, container(RT.SlideListWithText, [...records], kind));
}
export function persistAtom(persistId: number, id: number, texts: number): PptNode {
	const data = new Uint8Array(20);
	const view = viewOf(data);
	view.setUint32(0, persistId, true);
	view.setUint32(4, 4, true); // fNonOutlineData
	view.setInt32(8, texts, true);
	view.setUint32(12, id, true);
	return atom(RT.SlidePersistAtom, data);
}

/** The n-th outline text header of a slide. */
export function outlineHeader(entry: ListEntry, index: number): PptNode | undefined {
	return entryRecords(entry).filter((node) => node.type === RT.TextHeaderAtom)[index];
}
export function outlineReference(shape: PptNode): PptNode | undefined {
	for (const box of childrenOf(shape, OA.ClientTextbox)) {
		const reference = box.children?.find((node) => node.type === RT.OutlineTextRefAtom);
		if (reference) {
			if (reference.data?.length !== 4) throw new PptParseError('Invalid outline text reference');
			return reference;
		}
	}
	return undefined;
}
/** Remove one outline text and renumber the texts and references after it. */
export function removeOutlineText(
	document: PptNode,
	sheet: PptNode,
	entry: ListEntry,
	index: number,
): void {
	const header = outlineHeader(entry, index);
	if (!header) return;
	const records = entry.list.children!;
	const at = records.indexOf(header);
	records.splice(at, textGroupEnd(records, at) - at);
	const left = entryRecords(entry).filter((node) => node.type === RT.TextHeaderAtom);
	left.forEach((node, i) => {
		if (i >= index && node.instance > 0) node.instance--;
	});
	patched(entry.persistAtom, (view) => view.setInt32(8, left.length, true));
	for (const { shape } of shapesOf(sheet)) {
		const reference = outlineReference(shape);
		if (!reference) continue;
		const value = viewOf(reference.data!).getUint32(0, true);
		if (value > index) patched(reference, (view) => view.setUint32(0, value - 1, true));
	}
	dropOutlineProps(document, (slideId, i) =>
		slideId !== entry.id ? i : i === index ? undefined : i > index ? i - 1 : i,
	);
}
