/**
 * Rebuilds a compound file from its live streams. Edits release sectors
 * without erasing them, and a sector can hold old bytes behind the end of its
 * stream; neither is copied.
 *
 * @module ole2-compact
 */
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

export class Ole2CompactError extends Error {}

/**
 * Copy the streams and storages into a new container, with other bytes for the root streams in
 * `replaced` and without the root streams that `dropped` names.
 */
export function compactCompoundFile(input: Uint8Array, replaced: ReadonlyMap<string, Uint8Array> = new Map(), dropped: (name: string) => boolean = () => false): Uint8Array {
	const { nodes, options, warnings } = listCompoundFile(input);
	// Readers ignore the high size bits that old writers left uninitialized.
	if (warnings.some(({ code }) => code !== 'size-high-bits')) throw new Ole2CompactError('container-not-writable');
	const next = nodes.filter(({ path }) => path.length !== 1 || !dropped(path[0]!)).map((node) => {
		const data = node.path.length === 1 ? replaced.get(node.path[0]!) : undefined;
		return data ? { ...node, data } : node;
	});
	return buildCompoundFile(next, options);
}
