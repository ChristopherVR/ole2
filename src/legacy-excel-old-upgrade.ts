/**
 * Rewrites a workbook of Excel 2, 3 or 4 as an Excel 97-2003 one, by way of Excel 5.0.
 *
 * @module legacy-excel-old-upgrade
 */
import { upgradeBiff5Workbook } from './legacy-excel-biff5-upgrade.js';
import { workbookStream } from './legacy-excel-edit-container.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { convertOldWorkbook } from './legacy-excel-old-workbook.js';
import { refuse } from './legacy-excel-stream-model.js';
import type { XlsWorkbook } from './legacy-excel-workbook-types.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

/** Convert a bare stream or the workbook of a compound file. Document properties are kept. */
export function upgradeOldWorkbook(input: Uint8Array, model: XlsWorkbook): ReturnType<typeof upgradeBiff5Workbook> {
	const bare = isBareOldWorkbook(input);
	const stream = bare ? { name: 'Book', bytes: input } : workbookStream(input);
	const { stream: data, lost, empty, macros } = convertOldWorkbook(stream.bytes);
	// The new file would have nothing but an empty sheet.
	if (empty) refuse('chart-not-convertible');
	const listed = bare ? { nodes: [], warnings: [] } : listCompoundFile(input);
	if (listed.warnings.length) refuse('container-not-writable');
	const others = listed.nodes.filter(({ path }) => path.length > 1 || path[0]!.toLowerCase() !== stream.name.toLowerCase());
	const upgraded = upgradeBiff5Workbook(buildCompoundFile([{ path: ['Book'], data }, ...others]), model, {}, macros);
	// Excel 2 does not store them, so formulas show #REF! until the links are updated.
	if (model.biffVersion === 2 && model.externalBooks?.length) lost.push('values of linked workbooks');
	return { ...upgraded, lost: [...new Set([...lost, ...upgraded.lost])] };
}
