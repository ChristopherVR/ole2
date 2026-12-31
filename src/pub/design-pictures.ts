/**
 * Pictures of the Design Gallery. They are Microsoft's and not in this library:
 * the caller takes them from a publication, or from files, and gives them to the
 * drawing by the names of their files.
 *
 * @module pub/design-pictures
 */

import { pictureFile } from '../ppt/edit/pictures.js';
import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { DESIGNS } from './design-layouts.js';
import type { DesignRow } from './design-types.js';
import type { PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

/** Pictures by the name of the file in the gallery, such as `NA00523_.WMF`; any case will do. */
export type PubDesignPictures = Readonly<Record<string, Uint8Array>>;
/** The same, with names in capitals. */
export type DesignPictures = ReadonlyMap<string, Uint8Array>;

/** Files that the parts of a design show, each once. */
export function picturesOf(rows: readonly DesignRow[], examples = false): string[] {
	const names = rows.flatMap(([, , , look]): string[] => {
		if (look?.parts) return picturesOf(look.parts, examples);
		if (look?.design) return picturesOf(DESIGNS.get(look.design[0])!.designs[look.design[1] - 1]!, examples);
		return look?.picture && (examples || !look.picture.example) ? [look.picture.file] : [];
	});
	return [...new Set(names)];
}
const allNames = (): Set<string> => new Set([...DESIGNS.values()].flatMap(({ designs, variants = [] }) => [...designs, ...variants.map(({ rows }) => rows)].flatMap((rows) => (rows ? picturesOf(rows, true) : []))));
/**
 * Files of the gallery that a design shows. `examples` are the ones that are only a sample
 * of what you put there: without them their places are empty.
 */
export function pubDesignPictureNames(wizardId: number, design: number): { readonly needed: readonly string[]; readonly examples: readonly string[] } {
	const rows = DESIGNS.get(wizardId)?.designs[design - 1] ?? refusePub(`Wizard ${wizardId} has no design ${design} that this library knows`);
	const needed = picturesOf(rows);
	return Object.freeze({ needed: Object.freeze(needed), examples: Object.freeze(picturesOf(rows, true).filter((name) => !needed.includes(name))) });
}
/** The name without folders, which files of other programs have. */
export const fileOf = (name: string): string => name.replace(/^.*[\\/]/u, '').toUpperCase();

export function readPictures(pictures: PubDesignPictures | undefined): DesignPictures {
	if (pictures === undefined) return new Map();
	if (typeof pictures !== 'object' || pictures === null) refusePub('Pictures of a design are given by the names of their files');
	return new Map(Object.entries(pictures).map(([name, data]) => [fileOf(name), data instanceof Uint8Array ? data : refusePub(`The picture ${name} must be the bytes of a file`)]));
}
/** Pictures of the gallery that shapes show, also in groups. */
export function collectPictures(session: PubSession, shapes: readonly PubShape[], wanted: ReadonlySet<string> = allNames()): Record<string, Uint8Array> {
	const found: Record<string, Uint8Array> = {};
	const rest = [...shapes];
	for (let shape = rest.pop(); shape; shape = rest.pop()) {
		if (shape.type === 'group') rest.push(...shape.children);
		else if (shape.type === 'picture') {
			const name = fileOf(shape.picture?.fileName ?? '');
			if (!wanted.has(name) || found[name]) continue;
			const data = pictureFile(session.store.document, session.pictures, getProp(session.shape(shape.id).shape, PROP.pictureIndex)!);
			if (data) found[name] = data;
		}
	}
	return found;
}
/** Stop when a design needs pictures that the caller has not given. */
export function checkPictures(rows: readonly DesignRow[], pictures: DesignPictures, design: number): void {
	const missing = picturesOf(rows).filter((name) => !pictures.has(name));
	if (missing.length)
		refusePub(`Design ${design} is not part of this library as a whole: it shows ${missing.join(', ')} of the Design Gallery. Give the pictures by these names in the option pictures; designPictures of a publication with the design has them`);
}
