/**
 * The presentation font collection ([MS-PPT] 2.9.8-2.9.10).
 *
 * @module ppt/edit/fonts
 */

import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { atom, childOf, childrenOf, container, viewOf, type PptNode } from './record-node.js';
import { refuse } from './text-body.js';

const MAX_FONT_INDEX = 128;

function nameOf(font: PptNode): string {
	const view = viewOf(font.data!);
	let name = '';
	for (let at = 0; at + 1 < Math.min(64, font.data!.length); at += 2) {
		const code = view.getUint16(at, true);
		if (!code) break;
		name += String.fromCharCode(code);
	}
	return name;
}
const collectionOf = (document: PptNode): PptNode | undefined => {
	const environment = childOf(document, RT.Environment);
	return environment && childOf(environment, RT.FontCollection);
};

/** Font names by FontIndexRef. */
export function readFonts(document: PptNode): Map<number, string> {
	const fonts = new Map<number, string>();
	const collection = collectionOf(document);
	if (collection)
		for (const font of childrenOf(collection, RT.FontEntityAtom))
			if (font.data && font.data.length >= 64 && !fonts.has(font.instance))
				fonts.set(font.instance, nameOf(font));
	return fonts;
}

/** Index of `name`, adding a FontEntityAtom when the collection lacks it. */
export function fontIndex(document: PptNode, name: string): { index: number; added: boolean } {
	if (!name || name.length > 31 || /[\u0000-\u001f]/u.test(name))
		refuse('Font name must have 1 to 31 printable characters');
	const wanted = name.toLowerCase();
	const fonts = readFonts(document);
	for (const [index, known] of fonts) if (known.toLowerCase() === wanted) return { index, added: false };
	const environment = childOf(document, RT.Environment);
	if (!environment) refuse('Presentation has no text environment for new fonts');
	let collection = collectionOf(document);
	if (!collection) {
		collection = container(RT.FontCollection, []);
		const kinsoku = environment.children!.findIndex((node) => node.type === 0x0fc8);
		environment.children!.splice(kinsoku + 1, 0, collection);
	}
	const index = fonts.size ? Math.max(...fonts.keys()) + 1 : 0;
	if (index > MAX_FONT_INDEX) refuse('Font collection is full');
	const data = new Uint8Array(68);
	data.set(new ByteWriter().utf16(name).toBytes());
	data[64] = 1; // DEFAULT_CHARSET
	data[66] = 4; // TrueType font
	data[67] = 0;
	const last = collection.children!.reduce(
		(at, node, i) => (node.type === RT.FontEntityAtom ? i : at),
		-1,
	);
	// Embedded font data directly follows its own entity.
	let at = last + 1;
	while (collection.children![at] && collection.children![at]!.type !== RT.FontEntityAtom) at++;
	collection.children!.splice(at, 0, atom(RT.FontEntityAtom, data, index));
	return { index, added: true };
}
