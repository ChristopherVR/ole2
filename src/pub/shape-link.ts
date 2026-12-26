/**
 * The hyperlink of a whole shape: the `pihlShape` property of the drawing format
 * holds an address, or for a page a short text that names it by its number.
 *
 * @module pub/shape-link
 */

import { getComplexProp, setComplexProp, setProps } from '../ppt/edit/shape-props.js';
import type { ArtNode } from './escher.js';
import { joinBytes, u16, u32, utf16Of, viewOf } from './fields.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

const LINK = 0x382;
const POSITIONS = { first: 'first', last: 'last', next: 'next', back: 'previous' } as const;
export type PubPagePosition = (typeof POSITIONS)[keyof typeof POSITIONS];
/** An address, a page, or a page by its place. */
export type PubShapeLink = { readonly url: string } | { readonly pageId: number } | { readonly page: PubPagePosition };

const bytesOf = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../gu)!, (pair) => parseInt(pair, 16));
const LINK_CLASS = bytesOf('d0c9ea79f9bace118c8200aa004ba90b');
const URL_CLASS = bytesOf('e0c9ea79f9bace118c8200aa004ba90b');
const FILE_CLASS = bytesOf('0303000000000000c000000000000046');
/** What follows an address: an identifier, a serial number and flags of the address. */
const URL_END = bytesOf('795881f43b1d7f48af2c825dc485276300000000a5ab0003');
const starts = (data: Uint8Array, at: number, part: Uint8Array): boolean => part.every((value, i) => data[at + i] === value);
const HEAD = 24;
const MAX_URL = 2048;

function textOf(data: Uint8Array): string | undefined {
	if (data.length < HEAD + 20 || !starts(data, 0, LINK_CLASS)) return undefined;
	const view = viewOf(data);
	const at = HEAD + 16;
	if (starts(data, HEAD, URL_CLASS)) {
		const size = view.getUint32(at, true);
		return size <= data.length - at - 4 ? utf16Of(data.subarray(at + 4, at + 4 + (size & ~1))).replace(/\0.*$/su, '') : undefined;
	}
	if (!starts(data, HEAD, FILE_CLASS) || data.length < at + 6) return undefined;
	const size = view.getUint32(at + 2, true);
	const end = at + 6 + size;
	if (end > data.length) return undefined;
	// A path that is not plain follows once more in UTF-16.
	const wide = end + 24;
	if (wide + 10 <= data.length && view.getUint32(wide, true) > 6) {
		const length = view.getUint32(wide + 4, true);
		if (length <= data.length - wide - 10) return utf16Of(data.subarray(wide + 10, wide + 10 + (length & ~1)));
	}
	return new TextDecoder('windows-1252').decode(data.subarray(at + 6, end)).replace(/\0.*$/su, '');
}

export function readShapeLink(shape: ArtNode): PubShapeLink | undefined {
	const data = getComplexProp(shape, LINK);
	const text = data && textOf(data);
	if (!text) return undefined;
	const [, kind, page] = /^pubref:([a-z]+),(\d+)$/u.exec(text) ?? [];
	if (!kind) return Object.freeze({ url: text });
	const position = POSITIONS[kind as keyof typeof POSITIONS];
	return Object.freeze(position ? { page: position } : { pageId: Number(page) });
}

export function setShapeLink(session: PubSession, shape: ArtNode, page: number, link: PubShapeLink | null): void {
	if (link === null) return setProps(shape, new Map([[LINK, undefined]]));
	if (typeof link !== 'object') refusePub('A link needs an address or a page');
	let moniker: Uint8Array;
	let flags = 1;
	if ('url' in link) {
		if (typeof link.url !== 'string' || !link.url || link.url.length > MAX_URL || /\p{Cc}/u.test(link.url)) refusePub('Invalid link address');
		const text = joinBytes(Array.from({ length: link.url.length + 1 }, (_, i) => u16(link.url.charCodeAt(i) || 0)));
		moniker = joinBytes([URL_CLASS, u32(text.length + URL_END.length), text, URL_END]);
		flags = 3;
	} else {
		const pages = session.pages.filter((item) => item.kind === 'page').map((item) => item.handle);
		const place = pages.indexOf(page);
		const target = 'pageId' in link ? link.pageId : { first: pages[0], last: pages.at(-1), next: pages[place + 1], previous: pages[place - 1] }[link.page];
		const kind = 'pageId' in link ? 'ohpd' : Object.entries(POSITIONS).find(([, name]) => name === link.page)?.[0];
		if ('pageId' in link) session.publicationPage(link.pageId);
		if (!kind) refusePub('A link leads to the first, last, next or previous page');
		const text = `pubref:${kind},${target ?? page}\0`;
		moniker = joinBytes([FILE_CLASS, u16(0), u32(text.length), Uint8Array.from(text, (letter) => letter.charCodeAt(0)), bytesOf('ffffadde'), new Uint8Array(24)]);
	}
	setComplexProp(shape, LINK, joinBytes([LINK_CLASS, u32(2), u32(flags), moniker]));
}
