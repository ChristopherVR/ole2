/**
 * The object a shape with an embedded file or link owns. It names the storage
 * that holds the file.
 *
 * @module pub/object-reference
 */

import { objectType, PO } from './contents.js';
import { fieldOf, FT, joinBytes, u32, viewOf, type PubField } from './fields.js';
import type { PubSession } from './session.js';

const MARK = [0x4d, 0x4f];
const EMBEDDED = 2;
const LINKED = 0x8006;
const LINK_BIT = 4;

export interface Reference {
	readonly number: number;
	readonly linked: boolean;
}

/** The bytes that name a storage; every version writes them the same way. */
export function readReference(data: Uint8Array | undefined): Reference | undefined {
	if (!data || data.length < 10 || data[0] !== MARK[0] || data[1] !== MARK[1]) return undefined;
	const view = viewOf(data);
	return { number: view.getUint32(2, true), linked: (view.getUint32(6, true) & LINK_BIT) !== 0 };
}
export const referenceField = ({ number, linked }: Reference): PubField => ({
	id: 1,
	type: FT.blob,
	data: joinBytes([Uint8Array.from(MARK), u32(number), u32(linked ? LINKED : EMBEDDED)]),
});
export const objectReference = (session: PubSession, handle: number): Reference | undefined => {
	const object = session.contents.objects.get(handle);
	return object && objectType(object) === PO.ole ? readReference(fieldOf(object.fields, 1)?.data) : undefined;
};
