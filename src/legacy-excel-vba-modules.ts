/**
 * The VBA project of a workbook has a document module for each sheet, named by
 * the `CodeName` record of the sheet. Copied and removed sheets add and drop
 * theirs, and an added sheet gets an empty one. The source text is copied;
 * nothing is compiled or run.
 *
 * @module legacy-excel-vba-modules
 */
import type { XlsStorages } from './legacy-excel-storages.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec, type XlsSubstream } from './legacy-excel-stream-model.js';
import type { XlsWorkbook } from './legacy-excel-workbook-types.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { hasVbaStorage } from './vba-container.js';
import { freeName, takenNames } from './vba-document.js';
import type { VbaDocumentPart } from './vba-document-types.js';
import { syncControlLines, type VbaDocumentControl } from './vba-control-lines.js';
import { VbaError } from './vba-limits.js';
import type { VbaProject } from './vba-model.js';
import { createVbaModule, VBA_DOCUMENT_BASES } from './vba-project-create.js';
import { removeVbaModule, renameVbaModule } from './vba-project-edit.js';
import { readVbaProject } from './vba-project-read.js';
import { writeVbaProject } from './vba-project-write.js';
import { SIGNATURE_STREAM, withoutSignature } from './vba-signature.js';

export const XLS_VBA_STORAGE = '_VBA_PROJECT_CUR';
const PROJECT = XLS_VBA_STORAGE;
const CODENAME = 0x01ba;
const WORKSHEET = 0x10;
const CHART = 0x20;
const WSBOOL = 0x0081;
const DIALOG = 0x10;
/** Records of the globals that stand in front of the ones for macros. */
const BEFORE_PROJECT = new Set([0x0161, 0x01c0, 0x013d]);
const OBPROJ = 0x00d3;
const OBNOMACROS = 0x01bd;
/** Future records that belong to parts in front of the code name: tooltips of links and conditional formats. */
const BEFORE_CODENAME = new Set([0x0800, 0x0879, 0x087a, 0x087b]);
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

/** Store the project, or remove it. Its signature goes, because it fits only what was signed. */
function storeProject(storages: XlsStorages, project: VbaProject | undefined): void {
	if (project) storages.write(PROJECT, writeVbaProject(project));
	else storages.remove(PROJECT);
	storages.changeStream(SIGNATURE_STREAM, withoutSignature);
}

/** Change the project of the workbook; without one there is nothing to change. */
function editProject(storages: XlsStorages, change: (project: VbaProject) => void): void {
	const file = storages.read(PROJECT);
	if (!file) return;
	try {
		const project = readVbaProject(file);
		change(project);
		storeProject(storages, project);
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

/** Whether Excel keeps a module for a sheet: worksheets and charts have one, macro and dialog sheets have none. */
function hasModule({ kind, records }: XlsSubstream): boolean {
	if (kind === CHART) return true;
	const options = records.find((record) => record.op === WSBOOL);
	return kind === WORKSHEET && !((options?.data[0] ?? 0) & DIALOG);
}

const baseOf = (kind: number): string => (kind === CHART ? VBA_DOCUMENT_BASES.excelChart : VBA_DOCUMENT_BASES.excelWorksheet);
const stemOf = (kind: number): string => (kind === CHART ? 'Chart' : 'Sheet');

/** Set the code name of the workbook or of a sheet, or remove it. */
function setCodeName(records: XlsRec[], name: string | undefined, globals: boolean): void {
	const at = records.findIndex(isCodeName);
	if (at >= 0) {
		records.splice(at, 1, ...(name === undefined ? [] : [codeNameRecord(name)]));
		return;
	}
	if (name === undefined) return;
	let to: number;
	if (globals) {
		to = records.findIndex(({ op }) => op === OBPROJ) + 1;
		if (records[to]?.op === OBNOMACROS) to++;
	} else {
		to = records.length - 1;
		if (records[to]?.op !== 0x000a) refuse('malformed-records');
		for (let op; to > 0 && (op = records[to - 1]!.op) >= 0x0800 && op !== 0x0809 && !BEFORE_CODENAME.has(op); ) to--;
	}
	records.splice(to, 0, codeNameRecord(name));
}

/** The workbook and the sheets that can have a module, with the names their records give. */
export function workbookParts(editor: XlsWorkbookEditor, project: VbaProject | undefined): VbaDocumentPart[] {
	const nameIn = (records: readonly XlsRec[]): string | undefined => {
		const record = records.find(isCodeName);
		const name = record && codeName(record);
		return name !== undefined && project?.modules.some((item) => item.kind === 'document' && same(item.name, name)) ? name : undefined;
	};
	// Excel leaves the old name in the record when the module of the workbook is renamed.
	const own = project?.modules.find(({ kind, source }) => kind === 'document' && source.toLowerCase().includes(`"${VBA_DOCUMENT_BASES.excelWorkbook.toLowerCase()}"`))?.name;
	const module = own ?? nameIn(editor.stream.globals);
	const parts: VbaDocumentPart[] = [
		{ owner: { kind: 'document' }, base: VBA_DOCUMENT_BASES.excelWorkbook, stem: 'ThisWorkbook', expected: true, ...(module === undefined ? {} : { module }) },
	];
	editor.bounds().forEach((bound, index) => {
		const sheet = editor.stream.bounds.get(bound);
		if (!sheet || !hasModule(sheet)) return;
		const name = nameIn(sheet.records);
		const numbered = { stem: stemOf(sheet.kind), numbered: true, expected: true };
		parts.push({ owner: { kind: 'sheet', index }, base: baseOf(sheet.kind), ...numbered, ...(name === undefined ? {} : { module: name }) });
	});
	return parts;
}

/** The ActiveX controls of the sheets, by tab. */
export type SheetControls = readonly (readonly VbaDocumentControl[])[];

/** The ActiveX controls of a workbook as it was read. */
export const sheetControls = ({ sheets }: XlsWorkbook): SheetControls =>
	sheets.map(({ oleObjects = [] }) => oleObjects.filter(({ kind }) => kind === 'activeX'));

/** Name the controls of the sheets in their modules. Returns whether the project changed. */
export function nameControls(project: VbaProject, parts: readonly VbaDocumentPart[], controls: SheetControls): boolean {
	let changed = false;
	for (const { owner, module: name } of parts) {
		const module = owner.kind === 'sheet' && name !== undefined ? project.modules.find((item) => item.kind === 'document' && same(item.name, name)) : undefined;
		if (module && syncControlLines(project, module, controls[(owner as { index: number }).index] ?? [])) changed = true;
	}
	return changed;
}

/** The file with a macro project that knows the controls which came and went with an edit. */
export function followControls(bytes: Uint8Array, workbook: Uint8Array, before: XlsWorkbook, after: XlsWorkbook): Uint8Array {
	const [old, controls] = [sheetControls(before), sheetControls(after)];
	const numbers = (list: SheetControls): string => JSON.stringify(list.map((sheet) => sheet.map(({ id }) => id)));
	if (numbers(old) === numbers(controls) || !hasVbaStorage(bytes, PROJECT)) return bytes;
	const editor = new XlsWorkbookEditor(workbook, bytes);
	const file = editor.storages.read(PROJECT);
	if (!file) return bytes;
	try {
		const project = readVbaProject(file);
		if (!nameControls(project, workbookParts(editor, project), controls)) return bytes;
		storeProject(editor.storages, project);
	} catch (error) {
		if (error instanceof VbaError) refuse('vba-project-not-editable');
		throw error;
	}
	return editor.storages.apply(bytes);
}

/** Store a project with the code names of its document modules, or remove it with all of them. */
export function writeWorkbookProject(editor: XlsWorkbookEditor, project: VbaProject | undefined, parts: readonly VbaDocumentPart[]): void {
	const { globals, bounds } = editor.stream;
	const at = globals.findIndex(({ op }) => op === OBPROJ);
	if (project && at < 0) {
		const before = globals.reduce((last, { op }, index) => (BEFORE_PROJECT.has(op) ? index : last), -1);
		const functions = globals.findIndex(({ op }) => op === 0x009c);
		if (before < 0 && functions < 0) refuse('malformed-records');
		globals.splice(before < 0 ? functions : before + 1, 0, rec(OBPROJ, []));
	} else if (!project && at >= 0) {
		globals.splice(0, globals.length, ...globals.filter(({ op }) => op !== OBPROJ && op !== OBNOMACROS));
	}
	const tabs = editor.bounds();
	for (const { owner, module } of parts) {
		const sheet = owner.kind === 'sheet' ? bounds.get(tabs[owner.index]!) : undefined;
		if (owner.kind === 'document' || sheet) setCodeName(sheet?.records ?? globals, module, !sheet);
	}
	storeProject(editor.storages, project);
}

/** Give a new sheet of a workbook with macros its empty module. */
export function addSheetModule(editor: XlsWorkbookEditor, tab: number): void {
	const bound = editor.bounds()[tab];
	const sheet = bound && editor.stream.bounds.get(bound);
	if (!sheet || !hasModule(sheet) || sheet.records.some(isCodeName)) return;
	editProject(editor.storages, (project) => {
		const name = freeName({ stem: stemOf(sheet.kind), numbered: true }, takenNames(project));
		project.modules.push(createVbaModule({ kind: 'document', name, base: baseOf(sheet.kind) }));
		setCodeName(sheet.records, name, false);
	});
}
