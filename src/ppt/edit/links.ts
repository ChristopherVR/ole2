/**
 * Click and mouse-over actions of shapes and text ranges, and the external
 * hyperlinks they use ([MS-PPT] 2.6.4-2.6.7, 2.10.16-2.10.18, 2.4.23.5).
 *
 * @module ppt/edit/links
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { LIST_MASTERS, LIST_NOTES, LIST_SLIDES, listEntries } from './outline.js';
import { PPT9, readTag, writeTag } from './prog-tags.js';
import { atom, childOf, childrenOf, container, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { FSP, shapeFlags } from './shape-tree.js';
import { refuse, type TextBody } from './text-body.js';

/** What starts a link: a click, or moving the pointer over it. */
export type PptLinkTrigger = 'click' | 'hover';
export type PptShowAction = 'nextSlide' | 'previousSlide' | 'firstSlide' | 'lastSlide' | 'lastSlideViewed' | 'endShow';
export type PptLinkTarget =
	| { readonly type: 'url'; readonly url: string }
	| { readonly type: 'email'; readonly address: string; readonly subject?: string }
	/** A document, relative to the presentation or absolute. */
	| { readonly type: 'file'; readonly path: string; readonly location?: string }
	| { readonly type: 'slide'; readonly slideId: number }
	| { readonly type: 'action'; readonly action: PptShowAction }
	| { readonly type: 'program'; readonly path: string }
	| { readonly type: 'macro'; readonly name: string }
	| { readonly type: 'customShow'; readonly name: string };
/** A link to set. `tooltip` works for url, email, file and slide links. */
export type PptLinkChange = PptLinkTarget & { readonly tooltip?: string };
/** A link as read; 'other' covers object verbs and unknown actions. */
export type PptLink = PptLinkChange | { readonly type: 'other'; readonly action: number; readonly tooltip?: undefined };
export type PptTextLink = PptLink & {
	readonly start: number;
	readonly end: number;
	readonly trigger: PptLinkTrigger;
};

const RT_HYPERLINK9 = 0x0fe4;
const RT_HYPERLINK_FLAGS = 0x1018;
const ACTION = { none: 0, macro: 1, program: 2, jump: 3, hyperlink: 4, customShow: 7 } as const;
const LINK = { slide: 7, url: 8, presentation: 9, file: 10, none: 0xff, customShow: 6 } as const;
const JUMPS: readonly PptShowAction[] = ['nextSlide', 'previousSlide', 'firstSlide', 'lastSlide', 'lastSlideViewed', 'endShow'];
const MAX_TARGET = 8192;

const stringOf = (node: PptNode | undefined): string | undefined => {
	if (!node?.data) return undefined;
	const view = viewOf(node.data);
	let text = '';
	for (let at = 0; at + 1 < node.data.length; at += 2) text += String.fromCharCode(view.getUint16(at, true));
	return text;
};
const text = (instance: number, value: string): PptNode =>
	atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance);
const idOf = (node: PptNode, type: number): number | undefined => {
	const data = childOf(node, type)?.data;
	return data && data.length >= 4 ? viewOf(data).getUint32(0, true) : undefined;
};

/** Container of external objects and hyperlinks, which share one identifier seed. */
export function externalObjects(document: PptNode): PptNode {
	const existing = childOf(document, RT.ExternalObjectList);
	if (existing?.children) return existing;
	const list = container(RT.ExternalObjectList, [atom(RT.ExternalObjectListAtom, new Uint8Array(4))]);
	document.children!.splice(document.children!.findIndex((node) => node.type === RT.DocumentAtom) + 1, 0, list);
	return list;
}
/** Reserve the next external object identifier. */
export function newExternalId(document: PptNode): number {
	const list = externalObjects(document);
	let seed = childOf(list, RT.ExternalObjectListAtom);
	if (seed?.data?.length !== 4) {
		seed = atom(RT.ExternalObjectListAtom, new Uint8Array(4));
		list.children!.unshift(seed);
	}
	let id = viewOf(seed.data!).getInt32(0, true);
	for (const { node } of walk(list)) {
		const at = ({ [RT.ExternalHyperlinkAtom]: 0, [RT.ExternalOleObjectAtom]: 8, [RT.ExternalMediaAtom]: 0 } as Record<number, number>)[node.type];
		if (at !== undefined && node.data && node.data.length >= at + 4) id = Math.max(id, viewOf(node.data).getInt32(at, true));
	}
	if (id < 0 || id >= 0x7fffffff) refuse('Presentation has no free external object identifiers');
	patched(seed, (view) => view.setInt32(0, id + 1, true));
	return id + 1;
}
const hyperlinks = (document: PptNode): PptNode[] => {
	const list = childOf(document, RT.ExternalObjectList);
	return list ? childrenOf(list, RT.ExternalHyperlink) : [];
};

interface Interaction {
	hyperlink: number;
	action: number;
	jump: number;
	kind: number;
}
function readInteraction(info: PptNode): Interaction | undefined {
	const data = childOf(info, RT.InteractiveInfoAtom)?.data;
	if (!data || data.length < 16) return undefined;
	return { hyperlink: viewOf(data).getUint32(4, true), action: data[8]!, jump: data[10]!, kind: data[12]! };
}
function parseEmail(url: string): PptLinkTarget {
	const [address = '', query = ''] = url.slice(7).split('?', 2);
	const subject = /(?:^|&)subject=([^&]*)/i.exec(query)?.[1];
	const decode = (value: string): string => {
		try {
			return decodeURIComponent(value);
		} catch {
			return value;
		}
	};
	// Other mail headers have no field of their own; the full link stays a URL.
	if (query && subject === undefined) return { type: 'url', url };
	if (query.includes('&')) return { type: 'url', url };
	return { type: 'email', address: decode(address), ...(subject === undefined ? {} : { subject: decode(subject) }) };
}
function readLink(document: PptNode, info: PptNode): PptLink | undefined {
	const found = readInteraction(info);
	if (!found || found.action === ACTION.none) return undefined;
	const label = stringOf(childOf(info, RT.CString)) ?? '';
	if (found.action === ACTION.macro) return { type: 'macro', name: label };
	if (found.action === ACTION.program) return { type: 'program', path: label };
	if (found.action === ACTION.customShow) return { type: 'customShow', name: label };
	if (found.action === ACTION.jump) {
		const action = JUMPS[found.jump - 1];
		return action ? { type: 'action', action } : { type: 'other', action: found.action };
	}
	const node = hyperlinks(document).find((item) => idOf(item, RT.ExternalHyperlinkAtom) === found.hyperlink);
	if (found.action !== ACTION.hyperlink || !node) return { type: 'other', action: found.action };
	const [friendly, target, location] = [0, 1, 3].map((instance) => stringOf(childOf(node, RT.CString, instance)));
	const extra = readTag(childOf(document, RT.List), PPT9)?.find(
		(item) => item.type === RT_HYPERLINK9 && idOf(item, RT.ExternalHyperlinkAtom) === found.hyperlink,
	);
	const tip = extra && stringOf(childOf(extra, RT.CString));
	const tooltip = tip ? { tooltip: tip } : {};
	if (!target && location !== undefined) {
		const slideId = Number.parseInt(location, 10);
		return Number.isInteger(slideId) ? { type: 'slide', slideId, ...tooltip } : { type: 'other', action: found.action };
	}
	const address = target ?? friendly ?? '';
	if (found.kind === LINK.file || found.kind === LINK.presentation)
		return { type: 'file', path: address, ...(location ? { location } : {}), ...tooltip };
	if (/^mailto:/i.test(address)) return { ...parseEmail(address), ...tooltip } as PptLink;
	return { type: 'url', url: location ? `${address}#${location}` : address, ...tooltip };
}

function checked(value: unknown, what: string): string {
	if (typeof value !== 'string' || !value || value.length > MAX_TARGET || /[\0-\x1f]/.test(value))
		refuse(`${what} must be a nonempty string without control characters`);
	return value;
}
/** Records of a new link; an external hyperlink is added to the document as needed. */
function buildLink(session: EditSession, change: PptLinkChange, trigger: PptLinkTrigger): PptNode {
	if (typeof change !== 'object' || change === null) refuse('Link must be an object');
	const document = session.editDocument();
	const make = (fields: Partial<Interaction>, label?: string): PptNode =>
		container(
			RT.InteractiveInfo,
			[
				atom(
					RT.InteractiveInfoAtom,
					new ByteWriter()
						.u32(0)
						.u32(fields.hyperlink ?? 0)
						.u8(fields.action ?? 0)
						.u8(0)
						.u8(fields.jump ?? 0)
						.u8(0)
						.u32(fields.kind ?? LINK.none)
						.toBytes(),
				),
				...(label === undefined ? [] : [text(2, label)]),
			],
			trigger === 'hover' ? 1 : 0,
		);
	const external = (kind: number, friendly: string, target: string | undefined, location: string | undefined): PptNode => {
		const id = newExternalId(document);
		const idAtom = (): PptNode => atom(RT.ExternalHyperlinkAtom, new ByteWriter().u32(id).toBytes());
		externalObjects(document).children!.push(
			container(RT.ExternalHyperlink, [
				idAtom(),
				text(0, friendly),
				...(target === undefined ? [] : [text(1, target)]),
				...(location === undefined ? [] : [text(3, location)]),
			]),
		);
		if (change.tooltip !== undefined && change.tooltip !== '') {
			const list = childOf(document, RT.List) ?? refuse('Presentation cannot store a link tooltip');
			writeTag(list, PPT9, [
				...(readTag(list, PPT9) ?? []),
				container(RT_HYPERLINK9, [idAtom(), text(0, checked(change.tooltip, 'Tooltip')), atom(RT_HYPERLINK_FLAGS, new Uint8Array(4))]),
			]);
		}
		return make({ hyperlink: id, action: ACTION.hyperlink, kind });
	};
	const web = (url: string): PptNode => {
		const at = url.indexOf('#');
		return at > 0 ? external(LINK.url, url, url.slice(0, at), url.slice(at + 1)) : external(LINK.url, url, url, undefined);
	};
	const plain = (): void => {
		if (change.tooltip !== undefined) refuse('This kind of link has no tooltip');
	};
	switch (change.type) {
		case 'url':
			return web(checked(change.url, 'Link URL'));
		case 'email': {
			const address = checked(change.address, 'Email address').replace(/[%?&#\s]/g, encodeURIComponent);
			return web(`mailto:${address}${change.subject === undefined ? '' : `?subject=${encodeURIComponent(checked(change.subject, 'Email subject'))}`}`);
		}
		case 'file': {
			const path = checked(change.path, 'File path');
			return external(LINK.file, path, path, change.location === undefined ? undefined : checked(change.location, 'Link location'));
		}
		case 'slide': {
			const index = listEntries(document, LIST_SLIDES).findIndex((entry) => entry.id === change.slideId);
			if (index < 0) refuse('Linked slide is not part of the presentation');
			const title = `Slide ${index + 1}`;
			return external(LINK.slide, title, undefined, `${change.slideId},${index + 1},${title}`);
		}
		case 'action': {
			plain();
			const jump = JUMPS.indexOf(change.action) + 1;
			if (!jump) refuse('Unknown slide show action');
			return make({ action: ACTION.jump, jump });
		}
		case 'program':
			plain();
			return make({ action: ACTION.program }, checked(change.path, 'Program path'));
		case 'macro':
			plain();
			return make({ action: ACTION.macro }, checked(change.name, 'Macro name'));
		case 'customShow':
			plain();
			return make({ action: ACTION.customShow, kind: LINK.customShow }, checked(change.name, 'Custom show name'));
		default:
			refuse('Unknown link type');
	}
}

/** Hyperlink identifiers used below some records. */
function usedLinks(root: PptNode): number[] {
	const ids: number[] = [];
	for (const { node } of walk(root))
		if (node.type === RT.InteractiveInfoAtom && (node.data?.length ?? 0) >= 8 && node.data![8] === ACTION.hyperlink)
			ids.push(viewOf(node.data!).getUint32(4, true));
	return ids;
}
/** Drop the external hyperlinks of removed records that nothing else uses. */
export function releaseLinks(session: EditSession, removed: readonly PptNode[]): void {
	const candidates = new Set(removed.flatMap(usedLinks));
	if (!candidates.size) return;
	const document = session.editDocument();
	const sheets = [LIST_SLIDES, LIST_MASTERS, LIST_NOTES].flatMap((kind) => listEntries(document, kind));
	const data = childOf(document, RT.DocumentAtom)?.data;
	const special = data && data.length >= 32 ? [24, 28].map((at) => viewOf(data).getUint32(at, true)) : [];
	for (const id of new Set([...sheets.map((entry) => entry.persistId), ...special]))
		if (id && session.has(id)) for (const link of usedLinks(session.read(id))) candidates.delete(link);
	for (const link of usedLinks(document)) candidates.delete(link);
	if (!candidates.size) return;
	const gone = (node: PptNode): boolean => {
		const id = idOf(node, RT.ExternalHyperlinkAtom);
		return id !== undefined && candidates.has(id);
	};
	const list = childOf(document, RT.ExternalObjectList);
	if (list) list.children = list.children!.filter((node) => node.type !== RT.ExternalHyperlink || !gone(node));
	const owner = childOf(document, RT.List);
	const tags = readTag(owner, PPT9);
	if (owner && tags?.some((node) => node.type === RT_HYPERLINK9 && gone(node)))
		writeTag(owner, PPT9, tags.filter((node) => node.type !== RT_HYPERLINK9 || !gone(node)));
}

const instanceOf = (trigger: PptLinkTrigger): number => {
	if (trigger !== 'click' && trigger !== 'hover') refuse('Link trigger must be click or hover');
	return trigger === 'hover' ? 1 : 0;
};
const shapeInfo = (shape: PptNode, trigger: PptLinkTrigger): PptNode | undefined => {
	const client = childOf(shape, OA.ClientData);
	return client && childOf(client, RT.InteractiveInfo, instanceOf(trigger));
};
export function readShapeLink(document: PptNode, shape: PptNode, trigger: PptLinkTrigger): PptLink | undefined {
	const info = shapeInfo(shape, trigger);
	return info && Object.freeze(readLink(document, info));
}
export function writeShapeLink(session: EditSession, shape: PptNode, change: PptLinkChange | undefined, trigger: PptLinkTrigger, group = false): void {
	const old = shapeInfo(shape, trigger);
	if (!old && !change) return;
	if (change && !group && shapeFlags(shape) & FSP.group) refuse('A group cannot have a link; link its members instead');
	const next = change && buildLink(session, change, trigger);
	const client = clientData(shape);
	const records = client.children!;
	if (old) {
		// Keep the sound and highlight settings that this model does not cover.
		if (next) keepEffects(old, next);
		records.splice(records.indexOf(old), 1, ...(next ? [next] : []));
	} else insertClientRecord(client, next!);
	if (!records.length) shape.children = shape.children!.filter((node) => node !== client);
	if (old) releaseLinks(session, [old]);
}
function keepEffects(old: PptNode, next: PptNode): void {
	const from = childOf(old, RT.InteractiveInfoAtom)?.data;
	if (!from || from.length < 16) return;
	patched(childOf(next, RT.InteractiveInfoAtom)!, (view) => {
		view.setUint32(0, viewOf(from).getUint32(0, true), true);
		view.setUint8(11, from[11]!);
	});
}

/** ClientData of a shape, created in front of its text box when missing. */
export function clientData(shape: PptNode): PptNode {
	const existing = childOf(shape, OA.ClientData);
	if (existing) return existing.children ? existing : refuse('Shape has unreadable client data');
	const node = container(OA.ClientData, []);
	const at = shape.children!.findIndex((child) => child.type === OA.ClientTextbox);
	shape.children!.splice(at < 0 ? shape.children!.length : at, 0, node);
	return node;
}
/** Order of the records in OfficeArtClientData ([MS-PPT] 2.7.3). */
const CLIENT_ORDER: readonly number[] = [0x0bdb, 0x0bdc, RT.ExternalObjectRefAtom, 0x1014, RT.InteractiveInfo, RT.OEPlaceholderAtom, 0x0fe7];
export function insertClientRecord(client: PptNode, record: PptNode): void {
	const rank = (node: PptNode): number => {
		const at = CLIENT_ORDER.indexOf(node.type);
		return (at < 0 ? CLIENT_ORDER.length : at) * 2 + (node.type === RT.InteractiveInfo ? node.instance : 0);
	};
	const at = client.children!.findIndex((node) => rank(node) > rank(record));
	client.children!.splice(at < 0 ? client.children!.length : at, 0, record);
}

export function readTextLinks(document: PptNode, body: TextBody): PptTextLink[] {
	return body.interactions().flatMap(({ info, begin, end, instance }) => {
		const link = readLink(document, info);
		return link ? [Object.freeze({ start: begin, end, trigger: instance === 1 ? 'hover' : 'click', ...link } as PptTextLink)] : [];
	});
}
/** Link [start, end), or clear the links there. Links that reach outside the range keep the rest. */
export function writeTextLink(session: EditSession, body: TextBody, start: number, end: number, change: PptLinkChange | undefined, trigger: PptLinkTrigger): void {
	const instance = instanceOf(trigger);
	if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end > body.text.length || end <= start)
		refuse('Link needs a nonempty range inside the text');
	const others = body.interactions().filter((item) => item.instance !== instance);
	const touched = body.interactions().filter((item) => item.instance === instance);
	const kept = touched.flatMap((item) => {
		if (item.end <= start || item.begin >= end) return [item];
		return [
			...(item.begin < start ? [{ ...item, end: start }] : []),
			...(item.end > end ? [{ ...item, begin: end }] : []),
		];
	});
	const next = change ? [{ info: buildLink(session, change, trigger), begin: start, end, instance }] : [];
	if (!change && kept.length === touched.length && kept.every((item, i) => item === touched[i])) return;
	body.setInteractions([...others, ...kept, ...next].sort((a, b) => a.begin - b.begin || a.instance - b.instance));
	releaseLinks(session, touched.map((item) => item.info));
}
