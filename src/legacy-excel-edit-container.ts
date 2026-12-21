/** Stores an edited `Workbook` stream in its compound file. */
import { refuse } from './legacy-excel-stream-model.js';
import { readCompoundFileStream, replaceCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

/** Released sectors accumulate with every resize; past this the file is rebuilt. */
const SLACK = 256 * 1024;

/** The single root workbook stream and its name. */
export function workbookStream(input: Uint8Array): { name: string; bytes: Uint8Array } {
	const streams = ['Workbook', 'Book'].flatMap((name) => {
		const bytes = readCompoundFileStream(input, [name]);
		return bytes ? [{ name, bytes }] : [];
	});
	return streams.length === 1 ? streams[0]! : refuse('unsupported-workbook');
}

/**
 * Replace the stream. The container is edited in place where that is possible;
 * otherwise every storage and stream is copied into a new container.
 */
export function storeWorkbookStream(input: Uint8Array, name: string, stream: Uint8Array): Uint8Array {
	const old = readCompoundFileStream(input, [name]);
	if (!old) refuse('unsupported-workbook');
	if (old.length === stream.length) {
		const bytes = replaceCompoundFileStream(input, [name], stream);
		if (bytes !== input || old.every((value, index) => value === stream[index])) return bytes;
	} else {
		const resized = resizeCompoundFileStream(input, [name], stream);
		if (resized.ok && resized.bytes.length <= stream.length * 2 + SLACK) return resized.bytes;
		if (resized.ok) {
			const live = listCompoundFile(resized.bytes);
			const size = live.nodes.reduce((sum, node) => sum + (node.data?.length ?? 0), 0);
			if (live.warnings.length || resized.bytes.length <= size * 2 + SLACK) return resized.bytes;
		}
	}
	const { nodes, options, warnings } = listCompoundFile(input);
	if (warnings.length) refuse('container-not-writable');
	let found = 0;
	const next = nodes.map((node) => {
		if (node.path.length !== 1 || node.path[0]!.toLowerCase() !== name.toLowerCase()) return node;
		found++;
		return { ...node, data: stream };
	});
	if (found !== 1) refuse('container-not-writable');
	return buildCompoundFile(next, options);
}
