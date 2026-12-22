/**
 * The VBA project of a workbook has a document module for each sheet, named by
 * the `CodeName` record of the sheet. Copied and removed sheets add and drop
 * theirs. The source text is copied; nothing is compiled or run.
 *
 * @module legacy-excel-vba-modules
 */
import type { XlsStorages } from './legacy-excel-storages.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { VbaError } from './vba-limits.js';
import type { VbaProject } from './vba-model.js';
import { removeVbaModule, renameVbaModule } from './vba-project-edit.js';
import { readVbaProject } from './vba-project-read.js';
import { writeVbaProject } from './vba-project-write.js';

const PROJECT = '_VBA_PROJECT_CUR';
const CODENAME = 0x01ba;
const CHART = 0x20;
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

const isCodeName = (record: XlsRec): boolean => record.op === CODENAME && record.data.length >= 3;

function codeName({ data }: XlsRec): string {
	const wide = data[2]! & 1;
	const count = viewOf(data).getUint16(0, true);
	if (3 + count * (wide ? 2 : 1) > data.length) refuse('malformed-records');
	return Array.from({ length: count }, (_, i) =>
		String.fromCharCode(wide ? viewOf(data).getUint16(3 + i * 2, true) : data[3 + i]!),
	).join('');
}

function codeNameRecord(name: string): XlsRec {
	const wide = needsWide(name);
	return rec(CODENAME, new ByteWriter().u16(name.length).u8(wide ? 1 : 0).chars(name, wide).done());
}

/** Change the project of the workbook; without one there is nothing to change. */
function editProject(storages: XlsStorages, change: (project: VbaProject) => void): void {
	const file = storages.read(PROJECT);
	if (!file) return;
	try {
		const project = readVbaProject(file);
		change(project);
		storages.write(PROJECT, writeVbaProject(project));
	} catch (error) {
		if (error instanceof VbaError) refuse('vba-project-not-editable');
		throw error;
	}
}

/** Give a copied sheet a copy of the module of its original. */
export function copySheetModule(storages: XlsStorages, records: XlsRec[], kind: number): void {
	const at = records.findIndex(isCodeName);
	if (at < 0) return;
	const old = codeName(records[at]!);
	let next: string | undefined;
	editProject(storages, (project) => {
		const source = project.modules.find((item) => item.kind === 'document' && same(item.name, old));
		if (!source) return;
		const taken = [project.info.name, ...project.modules.flatMap((item) => [item.name, item.streamName])];
		const base = kind === CHART ? 'Chart' : 'Sheet';
		let number = 1;
		while (taken.some((name) => same(name, base + number))) number++;
		const module = structuredClone(source);
		delete module.originalSource;
		// The copy takes its name while it is not in the project beside the original.
		const alone = { ...project, modules: [module], workspace: [], preserved: [] };
		next = renameVbaModule(alone, module.name, base + number).name;
		module.streamName = next;
		project.modules.push(module);
	});
	// A sheet without a module gets one from Excel when it is needed.
	records.splice(at, 1, ...(next === undefined ? [] : [codeNameRecord(next)]));
}

/** Remove the module of a removed sheet. */
export function removeSheetModule(storages: XlsStorages, records: readonly XlsRec[]): void {
	const record = records.find(isCodeName);
	if (!record) return;
	const name = codeName(record);
	editProject(storages, (project) => {
		if (project.modules.some((item) => item.kind === 'document' && same(item.name, name)))
			removeVbaModule(project, name);
	});
}
