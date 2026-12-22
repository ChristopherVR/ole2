/**
 * Custom shows: named selections of slides ([MS-PPT] 2.6.2-2.6.5).
 *
 * @module ppt/edit/named-shows
 */

import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { LIST_SLIDES, listEntries } from './outline.js';
import { atom, childOf, childrenOf, container, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { refuse } from './text-body.js';

const RT_SHOWS = 0x0410;
const RT_SHOW = 0x0411;
const RT_SLIDES = 0x0412;
const RT_END = 0x03ea;

export interface NamedShow {
	name: string;
	slideIds: number[];
}
function nameOf(show: PptNode): string {
	const data = childOf(show, RT.CString)?.data ?? new Uint8Array();
	const view = viewOf(data);
	return Array.from({ length: data.length >> 1 }, (_, i) => String.fromCharCode(view.getUint16(i * 2, true))).join('');
}
const showsOf = (document: PptNode): PptNode[] => {
	const list = childOf(document, RT_SHOWS);
	return list?.children ? childrenOf(list, RT_SHOW) : [];
};
/** Custom shows; slides that no longer exist are left out. */
export function readNamedShows(document: PptNode): NamedShow[] {
	const known = new Set(listEntries(document, LIST_SLIDES).map((entry) => entry.id));
	return showsOf(document).map((show) => {
		const data = childOf(show, RT_SLIDES)?.data ?? new Uint8Array();
		const view = viewOf(data);
		const ids = Array.from({ length: data.length >> 2 }, (_, i) => view.getUint32(i * 4, true));
		return { name: nameOf(show), slideIds: ids.filter((id) => known.has(id)) };
	});
}
const slideList = (ids: readonly number[]): PptNode => {
	const w = new ByteWriter();
	for (const id of ids) w.u32(id);
	return atom(RT_SLIDES, w.toBytes());
};
/** Create or replace a show, or remove it when there are no slides given. */
export function writeNamedShow(session: EditSession, name: string, slideIds: readonly number[] | null): void {
	if (typeof name !== 'string' || !name || name.length > 255 || /[\0-\x1f]/.test(name)) refuse('Custom show names have 1 to 255 printable characters');
	const document = session.editDocument();
	const matches = showsOf(document).filter((show) => nameOf(show) === name);
	let list = childOf(document, RT_SHOWS);
	if (!slideIds) {
		if (!matches.length) refuse('Presentation has no custom show of this name');
		list!.children = list!.children!.filter((node) => !matches.includes(node));
		if (!list!.children.length) document.children = document.children!.filter((node) => node !== list);
		return;
	}
	const known = new Set(listEntries(document, LIST_SLIDES).map((entry) => entry.id));
	if (!slideIds.length || slideIds.length > 10000 || !slideIds.every((id) => known.has(id))) refuse('A custom show needs slides of this presentation');
	if (matches.length) {
		const show = matches[0]!;
		show.children = [...show.children!.filter((node) => node.type !== RT_SLIDES), slideList(slideIds)];
		return;
	}
	if (!list?.children) {
		list = container(RT_SHOWS, []);
		const siblings = document.children!;
		// Shows follow the slide and notes lists.
		const after = siblings.map((node) => node.type).lastIndexOf(RT.SlideListWithText);
		const end = siblings.findIndex((node) => node.type === RT_END);
		siblings.splice(after >= 0 ? after + 1 : end >= 0 ? end : siblings.length, 0, list);
	}
	list.children!.push(container(RT_SHOW, [atom(RT.CString, new ByteWriter().utf16(name).toBytes()), slideList(slideIds)]));
}
