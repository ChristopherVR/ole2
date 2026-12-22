/**
 * Versioned extension records kept in ProgBinaryTag blobs ([MS-PPT] 2.4.23,
 * 2.5.19-2.5.24, 2.7.14-2.7.20).
 *
 * @module ppt/edit/prog-tags
 */

import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import {
	atom,
	childOf,
	childrenOf,
	cloneNode,
	container,
	encodeNodes,
	parseNodes,
	patched,
	viewOf,
	type PptNode,
} from './record-node.js';
import type { Prop9Store } from './text-body.js';

const RT_STYLE_TEXT_PROP9 = 0x0fac;
const RT_OUTLINE_TEXT_PROPS9 = 0x0fae;
const RT_OUTLINE_TEXT_HEADER9 = 0x0faf;
/** Tags of the document that hold properties of outline texts, by slide. */
const OUTLINE_TAGS = [
	['___PPT9', RT_OUTLINE_TEXT_PROPS9],
	['___PPT10', 0x0fb3],
	['___PPT11', 0x0fb5],
] as const;
export const PPT9 = '___PPT9';
export const PPT10 = '___PPT10';

function tagName(node: PptNode): string {
	const data = node.data ?? new Uint8Array();
	const view = viewOf(data);
	let name = '';
	for (let at = 0; at + 1 < data.length; at += 2) name += String.fromCharCode(view.getUint16(at, true));
	return name;
}
function findTag(owner: PptNode | undefined, name: string): PptNode | undefined {
	for (const tags of owner ? childrenOf(owner, RT.ProgTags) : [])
		for (const tag of childrenOf(tags, RT.ProgBinaryTag)) {
			const label = childOf(tag, RT.CString);
			if (label && tagName(label) === name) return tag;
		}
	return undefined;
}
/** Records inside a named binary tag; undefined when absent or not framed. */
export function readTag(owner: PptNode | undefined, name: string): PptNode[] | undefined {
	const tag = findTag(owner, name);
	const blob = tag && childOf(tag, RT.BinaryTagDataBlob);
	return blob?.data ? parseNodes(blob.data) : undefined;
}
/** Replace or create a named binary tag. `insert` places a new ProgTags container. */
export function writeTag(
	owner: PptNode,
	name: string,
	records: readonly PptNode[],
	insert: (tags: PptNode) => void = (tags) => owner.children!.push(tags),
): void {
	const data = encodeNodes(records);
	const existing = findTag(owner, name);
	const blob = existing && childOf(existing, RT.BinaryTagDataBlob);
	if (blob) {
		blob.data = data;
		return;
	}
	const tag = container(RT.ProgBinaryTag, [
		atom(RT.CString, new ByteWriter().utf16(name).toBytes()),
		atom(RT.BinaryTagDataBlob, data),
	]);
	const tags = childOf(owner, RT.ProgTags);
	if (tags?.children) tags.children.push(tag);
	else insert(container(RT.ProgTags, [tag]));
}

/** Extended text properties of a shape's own text. */
export function shapeProp9(shape: PptNode, clientData: () => PptNode): Prop9Store {
	const records = (): PptNode[] | undefined =>
		readTag(shape.children!.find((child) => child.type === 0xf011), PPT9);
	return {
		read: () => records()?.find((node) => node.type === RT_STYLE_TEXT_PROP9)?.data,
		write: (data) => {
			const next = records() ?? [];
			const existing = next.find((node) => node.type === RT_STYLE_TEXT_PROP9);
			if (existing) existing.data = data;
			else next.unshift(atom(RT_STYLE_TEXT_PROP9, data));
			writeTag(clientData(), PPT9, next);
		},
	};
}
/** The document information list, added after the master list when the file has none. */
export function documentList(document: PptNode): PptNode {
	const existing = childOf(document, RT.List);
	if (existing?.children) return existing;
	const list = container(RT.List, []);
	const siblings = document.children!;
	const masters = siblings.findIndex((node) => node.type === RT.SlideListWithText && node.instance === 1);
	siblings.splice(masters < 0 ? siblings.length - 1 : masters + 1, 0, list);
	return list;
}
/** Extended text properties of an outline text, kept in the document's tag. */
export function outlineProp9(
	document: PptNode,
	slideId: number,
	index: number,
	textType: number,
): Prop9Store {
	const list = childOf(document, RT.List);
	const load = (): { records: PptNode[]; entry?: PptNode } => {
		const records = readTag(list, PPT9) ?? [];
		const children = records.find((node) => node.type === RT_OUTLINE_TEXT_PROPS9)?.children ?? [];
		const at = children.findIndex(
			(node) =>
				node.type === RT_OUTLINE_TEXT_HEADER9 &&
				node.instance === index &&
				node.data!.length >= 4 &&
				viewOf(node.data!).getUint32(0, true) === slideId,
		);
		const entry = at < 0 ? undefined : children[at + 1];
		return { records, entry: entry?.type === RT_STYLE_TEXT_PROP9 ? entry : undefined };
	};
	return {
		read: () => load().entry?.data,
		write: (data) => {
			const { records, entry } = load();
			if (entry) entry.data = data;
			else {
				let props = records.find((node) => node.type === RT_OUTLINE_TEXT_PROPS9);
				if (!props) records.push((props = container(RT_OUTLINE_TEXT_PROPS9, [])));
				const header = new ByteWriter().u32(slideId).u32(textType).toBytes();
				props.children!.push(
					atom(RT_OUTLINE_TEXT_HEADER9, header, index),
					atom(RT_STYLE_TEXT_PROP9, data),
				);
			}
			writeTag(documentList(document), PPT9, records);
		},
	};
}
/** Keep outline extension entries in step with removed outline texts. */
export function dropOutlineProps(
	document: PptNode,
	keep: (slideId: number, index: number) => number | undefined,
): void {
	const list = childOf(document, RT.List);
	for (const [name, type] of OUTLINE_TAGS) {
		const records = readTag(list, name);
		const props = records?.find((node) => node.type === type);
		if (!list || !records || !props?.children) continue;
		const next: PptNode[] = [];
		for (let i = 0; i < props.children.length; i++) {
			const node = props.children[i]!;
			if (node.type === RT_OUTLINE_TEXT_HEADER9 && (node.data?.length ?? 0) >= 4) {
				const index = keep(viewOf(node.data!).getUint32(0, true), node.instance);
				if (index === undefined) {
					i++;
					continue;
				}
				node.instance = index;
			}
			next.push(node);
		}
		props.children = next;
		writeTag(list, name, records);
	}
}
/** Give a copied slide its own outline extension entries. */
export function copyOutlineProps(document: PptNode, from: number, to: number): void {
	const list = childOf(document, RT.List);
	for (const [name, type] of OUTLINE_TAGS) {
		const records = readTag(list, name);
		const props = records?.find((node) => node.type === type);
		if (!list || !records || !props?.children) continue;
		const added: PptNode[] = [];
		props.children.forEach((node, i) => {
			if (node.type !== RT_OUTLINE_TEXT_HEADER9 || (node.data?.length ?? 0) < 4) return;
			if (viewOf(node.data!).getUint32(0, true) !== from) return;
			const header = cloneNode(node);
			patched(header, (view) => view.setUint32(0, to, true));
			const value = props.children![i + 1];
			if (value) added.push(header, cloneNode(value));
		});
		if (!added.length) continue;
		props.children.push(...added);
		writeTag(list, name, records);
	}
}
