/**
 * Consistent module renames and removals. A module's name also appears in
 * its `Attribute VB_Name` line, usually as its MODULESTREAMNAME, as the name
 * of a designer's root storage ([MS-OVBA] 2.2.10) and in the PROJECT
 * `[Workspace]` section; these helpers update all of them together.
 *
 * @module vba-project-edit
 */

import { decodeVbaText, encodeVbaText } from './vba-codepage.js';
import { VbaError } from './vba-limits.js';
import type { VbaModule, VbaProject } from './vba-model.js';

const NAME = /^[\p{L}][\p{L}\p{N}_]*$/u;
const VB_NAME = /^(\ufeff?Attribute VB_Name = ")[^"]*(")/m;

const BEGIN = /^(Begin \{[^}]*\}[ \t]+)([^\s]+)/m;

const same = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();
const workspaceName = (line: string) => line.slice(0, Math.max(0, line.indexOf('='))).trim();

function find(project: VbaProject, name: string): VbaModule {
	const module = project.modules.find(item => same(item.name, name));
	if (!module) throw new VbaError('invalid-model', `No module named ${JSON.stringify(name)}`);
	return module;
}

/**
 * Rename a module: its name, `Attribute VB_Name`, its stream name when that
 * equals the old name, a designer's root storage and its workspace line.
 */
export function renameVbaModule(project: VbaProject, name: string, newName: string): VbaModule {
	const module = find(project, name);
	if (!NAME.test(newName) || newName.length > 31) throw new VbaError('invalid-model', `Invalid module name ${JSON.stringify(newName)}`);
	if (project.modules.some(item => item !== module && (same(item.name, newName) || same(item.streamName, newName)))) {
		throw new VbaError('invalid-model', `A module named ${newName} already exists`);
	}
	const oldName = module.name;
	const oldStream = module.streamName;
	const newStream = same(oldStream, oldName) ? newName : oldStream;
	if (module.kind === 'designer' && !same(oldStream, newStream) && project.preserved.some(item => same(item.path[0]!, newStream))) {
		throw new VbaError('invalid-model', `A storage named ${newStream} already exists`);
	}
	module.name = newName;
	module.streamName = newStream;
	module.source = VB_NAME.test(module.source)
		? module.source.replace(VB_NAME, `$1${newName}$2`)
		: `Attribute VB_Name = "${newName}"\r\n${module.source}`;
	if (module.kind === 'designer' && !same(oldStream, newStream)) {
		for (const item of project.preserved) if (same(item.path[0]!, oldStream)) item.path = [newStream, ...item.path.slice(1)];
	}
	if (module.kind === 'designer') renameDesignerFrame(project, module.streamName, oldName, newName);
	project.workspace = project.workspace.map(line =>
		same(workspaceName(line), oldName) ? `${newName}${line.slice(line.indexOf('='))}` : line,
	);
	return module;
}

/**
 * [MS-OVBA] 2.3.5: the designer's `\x03VBFrame` stream opens with
 * `Begin {GUID} <name>`, the designer module's name; Excel fails to load a
 * renamed designer whose frame still carries the old name.
 */
function renameDesignerFrame(project: VbaProject, storage: string, oldName: string, newName: string): void {
	const frame = project.preserved.find(item => item.data && item.path.length === 2 && same(item.path[0]!, storage) && same(item.path[1]!, '\u0003VBFrame'));
	if (!frame?.data) return;
	const text = decodeVbaText(frame.data, project.info.codePage);
	const renamed = text.replace(BEGIN, (line, head: string, current: string) => (same(current, oldName) ? `${head}${newName}` : line));
	if (renamed !== text) frame.data = encodeVbaText(renamed, project.info.codePage);
}

/**
 * Remove a module with its workspace line and, for a designer, its root
 * storage; the `Package=` lines go when no designer module remains.
 */
export function removeVbaModule(project: VbaProject, name: string): VbaModule {
	const module = find(project, name);
	project.modules = project.modules.filter(item => item !== module);
	if (module.kind === 'designer') {
		project.preserved = project.preserved.filter(item => !same(item.path[0]!, module.streamName));
		if (!project.modules.some(item => item.kind === 'designer')) project.packages = [];
	}
	project.workspace = project.workspace.filter(line => !same(workspaceName(line), module.name));
	return module;
}
