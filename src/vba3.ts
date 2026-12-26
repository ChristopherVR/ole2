/**
 * The macros of an Excel 5.0/95 workbook as text. The file keeps them only as
 * code, from which the lines are written again. This gives back the lines as
 * the editor of that version showed them.
 *
 * @module vba3
 */

import { readCompoundFileStream } from './ole2-stream-edit.js';
import { resolveVbaLimits, VbaBudget, VbaError, type VbaLimits } from './vba-limits.js';
import type { VbaProject, VbaReference } from './vba-model.js';
import { createVbaModule, createVbaProject } from './vba-project-create.js';
import { readVba3Module } from './vba3-module.js';
import { malformedVba3, readVba3Directory } from './vba3-project.js';
import { vba3LineText } from './vba3-source.js';

export const VBA3_STORAGE = '_VBA_PROJECT';

/** A line of a module that needs a look. */
export interface XlsMacroIssue {
	/** Number of the line in `source`, from 1. */
	readonly line: number;
	/** `unread`: the line could not be read and a note stands in its place. `unconfirmed`: it uses a statement
	 * that no sample workbook had, so the reading rests on the order of the statement numbers. */
	readonly kind: 'unread' | 'unconfirmed';
	readonly reason: string;
}

export interface XlsMacroModule {
	/** Name of the module, which is also that of its sheet and can have spaces. */
	readonly name: string;
	readonly source: string;
	readonly issues: readonly XlsMacroIssue[];
}

export interface XlsMacroProject {
	readonly codePage: number;
	readonly lcid: number;
	readonly description: string;
	/** Type libraries and other workbooks, as [MS-OVBA] 2.1.1.8 writes them. */
	readonly references: readonly string[];
	readonly modules: readonly XlsMacroModule[];
}

/** Stands for a line that could not be read. It is no statement, so Visual Basic does not run the procedure without it. */
const NOTE = '<<line not read>>';

/** The macros of an Excel 5.0/95 workbook; undefined when it has none. */
export function readXlsMacros(file: Uint8Array, limits: Partial<VbaLimits> = {}): XlsMacroProject | undefined {
	const bounds = resolveVbaLimits(limits);
	const budget = new VbaBudget(bounds);
	const stream = (name: string): Uint8Array | undefined => {
		const data = readCompoundFileStream(file, [VBA3_STORAGE, name]);
		if (data) budget.charge(data.length, name);
		return data;
	};
	const bytes = stream('dir');
	if (!bytes) return undefined;
	const directory = readVba3Directory(bytes, bounds);
	const modules = directory.modules.map(({ stream: at, name }): XlsMacroModule => {
		const module = readVba3Module(stream(at) ?? malformedVba3('a module without a stream'), bounds);
		const lines: string[] = [];
		const issues: XlsMacroIssue[] = [];
		for (const { indent, code } of module.lines) {
			let text = ' '.repeat(indent);
			const line = lines.length + 1;
			if (code) {
				try {
					const read = vba3LineText(directory, module, indent, code);
					text = read.text;
					if (!read.confirmed) issues.push({ line, kind: 'unconfirmed', reason: 'A statement that no sample workbook had' });
				} catch (error) {
					if (!(error instanceof VbaError)) throw error;
					text += NOTE;
					issues.push({ line, kind: 'unread', reason: error.message });
				}
			}
			budget.charge(text.length, name);
			lines.push(...text.split('\r\n'));
		}
		return Object.freeze({ name, source: lines.map((line) => `${line}\r\n`).join(''), issues: Object.freeze(issues) });
	});
	const { codePage, lcid, description, references } = directory;
	return Object.freeze({ codePage, lcid, description, references, modules: Object.freeze(modules) });
}

/** Libraries that every project of a later version has, by their place in the list or without a record. */
const USUAL = /^\*\\G\{(?:000204F3|00020813|00020430|2DF8D04C)-/i;
const TYPE_LIBRARY = /^\*\\G\{/;

/** Names of modules in later versions: letters, digits and `_`, and none twice. */
function moduleNames(macros: XlsMacroProject): string[] {
	const taken = new Set(['vbaproject']);
	return macros.modules.map(({ name }) => {
		const plain = name.replace(/[^\p{L}\p{N}_]/gu, '_');
		const base = (/^\p{L}/u.test(plain) ? plain : `M${plain}`).slice(0, 31);
		let free = base;
		for (let number = 1; taken.has(free.toLowerCase()); number++) free = `${base.slice(0, 31 - String(number).length)}${number}`;
		taken.add(free.toLowerCase());
		return free;
	});
}

/** The macros as a project of a later version, without modules for the workbook and its sheets. */
export function convertXlsMacros(macros: XlsMacroProject, projectId?: string): { project: VbaProject; renamed: boolean; references: boolean } {
	const names = moduleNames(macros);
	const project = createVbaProject({ host: 'excel', documentModules: [], codePage: macros.codePage, lcid: macros.lcid, ...(projectId ? { projectId } : {}) });
	project.info.docString = macros.description;
	const others = macros.references.filter((reference) => !USUAL.test(reference));
	const kept = others.filter((reference) => TYPE_LIBRARY.test(reference));
	project.references.push(...kept.map((libid): VbaReference => ({ kind: 'registered', libid })));
	project.modules.push(...macros.modules.map(({ source }, index) => createVbaModule({ kind: 'procedural', name: names[index]!, code: source })));
	return { project, renamed: macros.modules.some(({ name }, index) => name !== names[index]), references: kept.length < others.length };
}
