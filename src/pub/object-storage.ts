/**
 * Storages below `Objects` that hold embedded files and links. A shape names
 * one by its number.
 *
 * @module pub/object-storage
 */

import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from '../ole2-tree-write.js';

const FOLDER = 'Objects';
const NAME = /^Object (\d{1,9})$/;
const nameOf = (number: number): string => `Object ${number}`;
const inside = (node: CompoundFileNode, name: string): boolean => node.path[0] === FOLDER && node.path[1] === name;

export const storageNumbers = (nodes: readonly CompoundFileNode[]): number[] => {
	const found = nodes.flatMap((node) => (node.path[0] === FOLDER && node.path.length === 2 ? (NAME.exec(node.path[1]!)?.[1] ?? []) : []));
	return found.map(Number);
};
/** One storage as a compound file of its own. */
export function readObjectStorage(nodes: readonly CompoundFileNode[], number: number): Uint8Array | undefined {
	const name = nameOf(number);
	const root = nodes.find((node) => inside(node, name) && node.path.length === 2 && !node.data);
	if (!root) return undefined;
	const parts = nodes.filter((node) => inside(node, name) && node.path.length > 2).map((node) => ({ ...node, path: node.path.slice(2) }));
	return buildCompoundFile(parts, { ...(root.clsid ? { rootClsid: root.clsid } : {}), ...(root.stateBits ? { rootStateBits: root.stateBits } : {}) });
}
/** The nodes with one storage replaced, added or, without a file, removed. */
export function withObjectStorage(nodes: readonly CompoundFileNode[], number: number, file: Uint8Array | undefined): CompoundFileNode[] {
	const name = nameOf(number);
	const rest = nodes.filter((node) => !inside(node, name));
	if (!file) return rest;
	const { nodes: parts, options } = listCompoundFile(file);
	const folder = rest.some((node) => node.path.length === 1 && node.path[0] === FOLDER) ? [] : [{ path: [FOLDER] }];
	const root: CompoundFileNode = { path: [FOLDER, name], ...(options.rootClsid ? { clsid: options.rootClsid } : {}), ...(options.rootStateBits ? { stateBits: options.rootStateBits } : {}) };
	return [...rest, ...folder, root, ...parts.map((node) => ({ ...node, path: [FOLDER, name, ...node.path] }))];
}
