/**
 * The macros of an Excel 5.0/95 workbook in its later form. That version shows
 * each module as a tab of the workbook and can protect it with a password, as
 * it does a sheet. Later versions keep all of them in one project.
 *
 * @module legacy-excel-biff5-macros
 */
import { storeWorkbookStream, workbookStream } from './legacy-excel-edit-container.js';
import { unrelatedChange } from './legacy-excel-edit-verify.js';
import { protectionHash, ProtectionReader } from './legacy-excel-protection.js';
import { removeSheet } from './legacy-excel-sheet-edit.js';
import { refuse, viewOf, XlsRefusal } from './legacy-excel-stream-model.js';
import { workbookParts, writeWorkbookProject } from './legacy-excel-vba-modules.js';
import { readXlsWorkbook } from './legacy-excel-workbook.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { readXlsRecords } from './legacy-excel-workbook-records.js';
import type { XlsReadOptions, XlsWorkbook } from './legacy-excel-workbook-types.js';
import type { UpgradedWorkbook } from './legacy-excel-biff5-upgrade.js';
import { freeName, takenNames } from './vba-document.js';
import { VbaError } from './vba-limits.js';
import type { VbaProject } from './vba-model.js';
import { randomVbaProjectId, setVbaProtection } from './vba-password.js';
import { createVbaModule } from './vba-project-create.js';
import { convertXlsMacros, readXlsMacros } from './vba3.js';

const BOUNDSHEET = 0x0085;
const EOF = 0x000a;
/** Type of a tab that is a module. */
const MODULE = 6;

/** Modules that a password protects. */
export interface Biff5MacroLock {
	/** Their tabs are hidden, so their code cannot be seen without the password. */
	readonly hidden: boolean;
	/** Whether the password is that of all of them. Many passwords have the same hash. */
	opens(password: string): boolean;
}

/** The protection of the module tabs of a workbook stream; undefined when none has a password. */
export function biff5MacroLock(stream: Uint8Array): Biff5MacroLock | undefined {
	const records = readXlsRecords(stream);
	const hashes: string[] = [];
	let hidden = false;
	for (const { opcode, data } of records) {
		if (opcode === EOF) break;
		if (opcode !== BOUNDSHEET || data.length < 6 || data[5] !== MODULE) continue;
		const offset = viewOf(data).getUint32(0, true);
		const start = records.findIndex((record) => record.offset === offset);
		const protection = new ProtectionReader();
		for (let i = start; start >= 0 && i < records.length && records[i]!.opcode !== EOF; i++) protection.add(records[i]!.opcode, records[i]!.data);
		const hash = protection.finish()?.passwordHash;
		if (hash === undefined) continue;
		hashes.push(hash);
		if (data[4]! & 3) hidden = true;
	}
	if (!hashes.length) return undefined;
	return {
		hidden,
		opens(password) {
			try {
				const hash = protectionHash(password);
				return hashes.every((item) => item === hash);
			} catch (error) {
				// Longer than one of that version can be, or with other characters.
				if (error instanceof XlsRefusal) return false;
				throw error;
			}
		},
	};
}

/** The macros as a project to read. */
export function biff5Project(file: Uint8Array): VbaProject | undefined {
	const macros = readXlsMacros(file);
	if (!macros) return undefined;
	const { project } = convertXlsMacros(macros);
	const lock = biff5MacroLock(workbookStream(file).bytes);
	if (lock) Object.assign(project.protection, { passwordProtected: true, visible: !lock.hidden });
	return project;
}

export interface UpgradedMacros extends UpgradedWorkbook {
	/** New position of each tab, undefined for the modules, which are no tabs any more. */
	order?: readonly (number | undefined)[];
}

/**
 * Add the macros of `input` to the workbook that was made from it. The tabs of the modules go, as when
 * Excel opens such a file. When the macros cannot be kept, the workbook stays as it was.
 */
export function carryMacros(input: Uint8Array, model: XlsWorkbook, upgraded: UpgradedWorkbook, options: XlsReadOptions, password: string | undefined): UpgradedMacros {
	const lost = new Set(upgraded.lost);
	if (!lost.has('macros')) return upgraded;
	const lock = biff5MacroLock(workbookStream(input).bytes);
	if (lock && (password === undefined || !lock.opens(password))) {
		if (password !== undefined) refuse('wrong-password');
		lost.delete('macros');
		return { ...upgraded, lost: [...lost, 'macros, which a password protects'] };
	}
	let macros;
	try {
		macros = readXlsMacros(input);
	} catch (error) {
		if (error instanceof VbaError) return upgraded;
		throw error;
	}
	if (!macros) return upgraded;
	const { project, renamed, references } = convertXlsMacros(macros, randomVbaProjectId());

	const { bytes, name } = workbookStream(upgraded.bytes);
	const editor = new XlsWorkbookEditor(bytes, upgraded.bytes);
	const tabs = model.sheets.flatMap(({ kind }, tab) => (kind === 'vba' ? [tab] : []));
	// A workbook has a sheet to show, which one with nothing but modules does not have.
	const gone = model.sheets.some(({ kind, state }) => kind !== 'vba' && state === 'visible') ? tabs : [];
	for (const tab of [...gone].reverse()) removeSheet(editor, tab);

	const taken = takenNames(project);
	const parts = workbookParts(editor, undefined).map((part) => (part.expected ? { ...part, module: freeName(part, taken) } : part));
	project.modules.unshift(...parts.flatMap(({ module, base }) => (module === undefined ? [] : [createVbaModule({ kind: 'document', name: module, base })])));
	if (lock) setVbaProtection(project, { password: password!, lockForViewing: lock.hidden });
	writeWorkbookProject(editor, project, parts);

	const next = editor.storages.apply(storeWorkbookStream(upgraded.bytes, name, editor.finish()));
	const after = readXlsWorkbook(next, options);
	let at = 0;
	const order = model.sheets.map((_, tab) => (gone.includes(tab) ? undefined : at++));
	const changed = unrelatedChange(upgraded.model, after, { order, formulas: 'references', activeSheet: true, views: true });
	if (changed !== undefined) refuse(`edit-verification-failed: ${changed}`);

	lost.delete('macros');
	if (gone.length && !model.sheets.some(({ kind }) => kind === 'unknown')) lost.delete('contents of module sheets');
	const issues = macros.modules.flatMap((module) => module.issues);
	if (issues.some(({ kind }) => kind === 'unread')) lost.add('macro lines, marked where they were');
	if (issues.some(({ kind }) => kind === 'unconfirmed')) lost.add('certainty about some macro lines');
	if (renamed) lost.add('names of macro modules');
	if (references) lost.add('references of macros to other workbooks');
	return { bytes: next, model: after, lost: [...lost], order };
}
