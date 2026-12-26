/**
 * A macro project as a storage of a document file.
 *
 * @module vba-container
 */

import { parseOle2 } from './ole2-parser-read.js';
import { ENTRY_TYPE_STORAGE } from './ole2-parser-types.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
import { VbaError } from './vba-limits.js';
import type { VbaProject } from './vba-model.js';
import { writeVbaProjectNodes } from './vba-project-write.js';

export function hasVbaStorage(file: Uint8Array, name: string): boolean {
	return parseOle2(file).findEntry([name])?.type === ENTRY_TYPE_STORAGE;
}

/** The file with a project as its storage `name`, or without that storage. */
export function withVbaStorage(file: Uint8Array, name: string, project: VbaProject | undefined): Uint8Array {
	const { nodes, options, warnings } = listCompoundFile(file);
	if (warnings.length) throw new VbaError('malformed-storage', 'The file has damaged parts, so its macros cannot be changed');
	const kept = nodes.filter(({ path }) => path[0]!.toLowerCase() !== name.toLowerCase());
	const added = project
		? [{ path: [name], ...(project.rootClsid ? { clsid: project.rootClsid } : {}) }, ...writeVbaProjectNodes(project).map((node) => ({ ...node, path: [name, ...node.path] }))]
		: [];
	return buildCompoundFile([...kept, ...added], options);
}
