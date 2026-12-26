/**
 * Excel 97 to 2003 could save one file for two versions: the workbook in the stream `Workbook`,
 * and a copy for Excel 5.0/95 in `Book` with its macros in `_VBA_PROJECT`.
 *
 * @module legacy-excel-both-versions
 */
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

const COPY = /^(?:Book|_VBA_PROJECT)$/i;

/**
 * The file without the copy for Excel 5.0/95, which an edit would leave with old contents. Excel
 * drops it too when it saves. Undefined for a file of one version, and for a container that
 * cannot be written again.
 */
export function withoutOldCopy(bytes: Uint8Array): Uint8Array | undefined {
	if (!readCompoundFileStream(bytes, ['Workbook']) || !readCompoundFileStream(bytes, ['Book'])) return undefined;
	const { nodes, options, warnings } = listCompoundFile(bytes);
	if (warnings.some(({ code }) => code !== 'size-high-bits')) return undefined;
	return buildCompoundFile(nodes.filter(({ path }) => !COPY.test(path[0]!)), options);
}
