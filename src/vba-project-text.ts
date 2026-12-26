/**
 * The [MS-OVBA] 2.3.1 PROJECT stream (VBAPROJECTText) and the 2.3.3
 * PROJECTwm stream. Properties this codec does not model, and sections
 * after `[Workspace]`, are kept verbatim.
 *
 * @module vba-project-text
 */

import { decodeVbaText, encodeVbaText } from './vba-codepage.js';
import { VbaError, type VbaLimits } from './vba-limits.js';
import type { VbaModuleKind, VbaProject } from './vba-model.js';

/** A module named by a `Document=`, `Module=`, `Class=` or `BaseClass=` line. */
export interface VbaProjectTextItem {
	kind: VbaModuleKind;
	name: string;
	documentTypeLibVersion?: string;
}

/** Parsed PROJECT stream. */
export interface VbaProjectText {
	id: string;
	items: VbaProjectTextItem[];
	packages: string[];
	helpFile?: string;
	exeName32?: string;
	name?: string;
	helpContextId?: string;
	description?: string;
	versionCompatible32?: string;
	cmg?: string;
	dpb?: string;
	gc?: string;
	extraProperties: string[];
	hostExtenders: string[];
	workspace: string[];
	extraSections: string[];
}

const unquote = (value: string) => (value.length >= 2 && value.startsWith('"') && value.endsWith('"') ? value.slice(1, -1) : value);
// Maps, not object literals: a key such as `constructor` or `__proto__` must not hit the prototype.
const ITEM_KINDS: ReadonlyMap<string, VbaModuleKind> = new Map([['document', 'document'], ['module', 'procedural'], ['class', 'class'], ['baseclass', 'designer']]);
type QuotedField = 'id' | 'helpFile' | 'exeName32' | 'name' | 'helpContextId' | 'description' | 'versionCompatible32' | 'cmg' | 'dpb' | 'gc';
const QUOTED: ReadonlyMap<string, QuotedField> = new Map([
	['id', 'id'], ['helpfile', 'helpFile'], ['exename32', 'exeName32'], ['name', 'name'], ['helpcontextid', 'helpContextId'],
	['description', 'description'], ['versioncompatible32', 'versionCompatible32'], ['cmg', 'cmg'], ['dpb', 'dpb'], ['gc', 'gc'],
]);

const LINE_END = /\r\n|\r|\n/g;

/**
 * The lines of a PROJECT stream. Office writes the description and the help file as they are, so
 * quotes and line breaks in them are told from the end of the value by the copy in the dir stream.
 */
function projectLines(text: string, known: VbaKnownTexts): string[] {
	const lines: string[] = [];
	const values = [`Description="${known.docString}"`, `HelpFile="${known.helpFile}"`];
	for (let at = 0; at < text.length; ) {
		const value = values.find(item => text.startsWith(item, at) && /^(\r|\n|$)/.test(text.slice(at + item.length, at + item.length + 1)));
		LINE_END.lastIndex = at + (value?.length ?? 0);
		const end = LINE_END.exec(text);
		lines.push(text.slice(at, end?.index ?? text.length));
		at = end ? end.index + end[0].length : text.length;
	}
	return lines;
}

/** Texts that the dir stream holds as well. */
export interface VbaKnownTexts {
	docString: string;
	helpFile: string;
}

/** Parse PROJECT stream bytes in the project code page. `maxRecordBytes` bounds each line in characters. */
export function readVbaProjectText(bytes: Uint8Array, codePage: number, limits: VbaLimits, known: VbaKnownTexts = { docString: '', helpFile: '' }): VbaProjectText {
	const text = decodeVbaText(bytes, codePage);
	const out: VbaProjectText = { id: '', items: [], packages: [], extraProperties: [], hostExtenders: [], workspace: [], extraSections: [] };
	let section: 'properties' | 'host' | 'workspace' | 'other' = 'properties';
	for (const line of projectLines(text, known)) {
		if (line.length > limits.maxRecordBytes) throw new VbaError('limit-exceeded', 'PROJECT line exceeds maxRecordBytes characters');
		const header = /^\s*\[(.*)\]\s*$/.exec(line);
		if (header) {
			const name = header[1]!.trim().toLowerCase();
			section = name === 'host extender info' ? 'host' : name === 'workspace' ? 'workspace' : 'other';
			if (section === 'other') out.extraSections.push(line);
			continue;
		}
		if (section === 'other') { out.extraSections.push(line); continue; }
		if (!line.trim()) continue;
		if (section === 'host') { out.hostExtenders.push(line); continue; }
		if (section === 'workspace') { out.workspace.push(line); continue; }
		const equals = line.indexOf('=');
		if (equals <= 0) { out.extraProperties.push(line); continue; }
		const key = line.slice(0, equals);
		const value = line.slice(equals + 1);
		const lower = key.trim().toLowerCase();
		const kind = ITEM_KINDS.get(lower);
		const field = QUOTED.get(lower);
		if (kind === 'document') {
			const slash = value.lastIndexOf('/');
			out.items.push(slash < 0 ? { kind, name: value } : { kind, name: value.slice(0, slash), documentTypeLibVersion: value.slice(slash + 1) });
		} else if (kind) out.items.push({ kind, name: value });
		else if (lower === 'package') out.packages.push(value);
		else if (field) out[field] = unquote(value);
		else out.extraProperties.push(line);
	}
	if (!out.id) throw new VbaError('malformed-project', 'PROJECT stream has no ID property');
	return out;
}

const GUID = /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/;
/** Office writes quotes as they are, and line breaks too. It reads a project without a performance cache
 * from this stream, though, and then takes the second line for a damaged property, so text with line
 * breaks stays in the dir stream alone. */
const writable = (value: string) => !/[\r\n]/.test(value);
const single = (value: string, what: string, quoted: boolean) => {
	if (/[\r\n]/.test(value) || (quoted && value.includes('"'))) {
		throw new VbaError('invalid-model', `${what} cannot contain line breaks${quoted ? ' or double quotes' : ''}`);
	}
	return value;
};

/** Serialise the PROJECT stream for a project (modules decide the item lines). */
export function writeVbaProjectText(project: VbaProject): Uint8Array {
	if (!GUID.test(project.projectId)) throw new VbaError('invalid-model', `Project ID ${JSON.stringify(project.projectId)} must be a braced GUID`);
	const lines: string[] = [`ID="${project.projectId}"`];
	const named = (kind: VbaModuleKind) => project.modules.filter(module => module.kind === kind);
	for (const module of named('document')) lines.push(`Document=${module.name}/${single(module.documentTypeLibVersion ?? '&H00000000', 'DocTlibVer', false)}`);
	for (const module of named('procedural')) lines.push(`Module=${module.name}`);
	for (const module of named('class')) lines.push(`Class=${module.name}`);
	for (const item of project.packages) lines.push(`Package=${single(item, 'Package', false)}`);
	for (const module of named('designer')) lines.push(`BaseClass=${module.name}`);
	const { info } = project;
	if (info.helpFile && writable(info.helpFile)) lines.push(`HelpFile="${info.helpFile}"`);
	if (project.exeName32 !== undefined) lines.push(`ExeName32="${single(project.exeName32, 'ExeName32', true)}"`);
	lines.push(`Name="${single(info.name, 'Project name', true)}"`);
	lines.push(`HelpContextID="${info.helpContext}"`);
	if (info.docString && writable(info.docString)) lines.push(`Description="${info.docString}"`);
	if (project.versionCompatible32 !== undefined) lines.push(`VersionCompatible32="${single(project.versionCompatible32, 'VersionCompatible32', true)}"`);
	for (const line of project.extraProperties) lines.push(single(line, 'PROJECT property', false));
	const { cmg, dpb, gc } = project.protection;
	lines.push(`CMG="${single(cmg, 'CMG', true)}"`, `DPB="${single(dpb, 'DPB', true)}"`, `GC="${single(gc, 'GC', true)}"`);
	lines.push('', '[Host Extender Info]', ...project.hostExtenders.map(line => single(line, 'Host extender', false)));
	const names = new Set(project.modules.map(module => module.name.toLowerCase()));
	const workspace = project.workspace.filter(line => names.has(line.slice(0, Math.max(0, line.indexOf('='))).trim().toLowerCase()));
	lines.push('', '[Workspace]', ...workspace.map(line => single(line, 'Workspace', false)));
	for (const line of project.extraSections) lines.push(single(line, 'PROJECT section', false));
	return encodeVbaText(`${lines.join('\r\n')}\r\n`, info.codePage);
}

/** Parse PROJECTwm ([MS-OVBA] 2.3.3): module name in the code page -> Unicode name. */
export function readVbaProjectWm(bytes: Uint8Array, codePage: number, limits: VbaLimits): Map<string, string> {
	const names = new Map<string, string>();
	let at = 0;
	while (at + 1 < bytes.length && !(bytes[at] === 0 && bytes[at + 1] === 0)) {
		if (names.size >= limits.maxModules) throw new VbaError('limit-exceeded', 'PROJECTwm exceeds maxModules');
		const end = bytes.indexOf(0, at);
		if (end < 0) throw new VbaError('malformed-project', 'Unterminated PROJECTwm module name');
		const mbcs = decodeVbaText(bytes.subarray(at, end), codePage);
		let wide = end + 1;
		while (wide + 1 < bytes.length && !(bytes[wide] === 0 && bytes[wide + 1] === 0)) wide += 2;
		if (wide + 1 >= bytes.length) throw new VbaError('malformed-project', 'Unterminated PROJECTwm Unicode name');
		names.set(mbcs, new TextDecoder('utf-16le', { ignoreBOM: true }).decode(bytes.subarray(end + 1, wide)));
		at = wide + 2;
	}
	return names;
}

/** Serialise PROJECTwm for the project's modules. */
export function writeVbaProjectWm(project: VbaProject): Uint8Array {
	const parts: number[] = [];
	for (const module of project.modules) {
		parts.push(...encodeVbaText(module.name, project.info.codePage, true), 0);
		for (let index = 0; index < module.name.length; index++) {
			const code = module.name.charCodeAt(index);
			parts.push(code & 0xff, code >> 8);
		}
		parts.push(0, 0);
	}
	parts.push(0, 0);
	return Uint8Array.from(parts);
}
