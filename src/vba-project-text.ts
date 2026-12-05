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
	extraProperties: [string, string][];
	hostExtenders: string[];
	workspace: string[];
	extraSections: string[];
}

const unquote = (value: string) => (value.length >= 2 && value.startsWith('"') && value.endsWith('"') ? value.slice(1, -1) : value);
const ITEM_KINDS: Readonly<Record<string, VbaModuleKind>> = { document: 'document', module: 'procedural', class: 'class', baseclass: 'designer' };
const QUOTED: Readonly<Record<string, keyof VbaProjectText>> = {
	id: 'id', helpfile: 'helpFile', exename32: 'exeName32', name: 'name', helpcontextid: 'helpContextId',
	description: 'description', versioncompatible32: 'versionCompatible32', cmg: 'cmg', dpb: 'dpb', gc: 'gc',
};

/** Parse PROJECT stream bytes in the project code page. */
export function readVbaProjectText(bytes: Uint8Array, codePage: number, limits: VbaLimits): VbaProjectText {
	const text = decodeVbaText(bytes, codePage);
	const out: VbaProjectText = { id: '', items: [], packages: [], extraProperties: [], hostExtenders: [], workspace: [], extraSections: [] };
	let section: 'properties' | 'host' | 'workspace' | 'other' = 'properties';
	for (const line of text.split(/\r\n|\r|\n/)) {
		if (line.length > limits.maxRecordBytes) throw new VbaError('limit-exceeded', 'PROJECT line exceeds maxRecordBytes');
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
		if (equals <= 0) { out.extraProperties.push([line, '']); continue; }
		const key = line.slice(0, equals);
		const value = line.slice(equals + 1);
		const lower = key.trim().toLowerCase();
		const kind = ITEM_KINDS[lower];
		if (kind === 'document') {
			const slash = value.lastIndexOf('/');
			out.items.push(slash < 0 ? { kind, name: value } : { kind, name: value.slice(0, slash), documentTypeLibVersion: value.slice(slash + 1) });
		} else if (kind) out.items.push({ kind, name: value });
		else if (lower === 'package') out.packages.push(value);
		else if (QUOTED[lower]) (out as unknown as Record<string, string>)[QUOTED[lower]!] = unquote(value);
		else out.extraProperties.push([key, value]);
	}
	if (!out.id) throw new VbaError('malformed-project', 'PROJECT stream has no ID property');
	return out;
}

const single = (value: string, what: string, quoted: boolean) => {
	if (/[\r\n]/.test(value) || (quoted && value.includes('"'))) {
		throw new VbaError('invalid-model', `${what} cannot contain line breaks${quoted ? ' or double quotes' : ''}`);
	}
	return value;
};

/** Serialise the PROJECT stream for a project (modules decide the item lines). */
export function writeVbaProjectText(project: VbaProject): Uint8Array {
	const lines: string[] = [`ID="${single(project.projectId, 'Project ID', true)}"`];
	const named = (kind: VbaModuleKind) => project.modules.filter(module => module.kind === kind);
	for (const module of named('document')) lines.push(`Document=${module.name}/${single(module.documentTypeLibVersion ?? '&H00000000', 'DocTlibVer', false)}`);
	for (const module of named('procedural')) lines.push(`Module=${module.name}`);
	for (const module of named('class')) lines.push(`Class=${module.name}`);
	for (const item of project.packages) lines.push(`Package=${single(item, 'Package', false)}`);
	for (const module of named('designer')) lines.push(`BaseClass=${module.name}`);
	const { info } = project;
	if (info.helpFile) lines.push(`HelpFile="${single(info.helpFile, 'Help file', true)}"`);
	if (project.exeName32 !== undefined) lines.push(`ExeName32="${single(project.exeName32, 'ExeName32', true)}"`);
	lines.push(`Name="${single(info.name, 'Project name', true)}"`);
	lines.push(`HelpContextID="${info.helpContext}"`);
	if (info.docString) lines.push(`Description="${single(info.docString, 'Description', true)}"`);
	if (project.versionCompatible32 !== undefined) lines.push(`VersionCompatible32="${single(project.versionCompatible32, 'VersionCompatible32', true)}"`);
	for (const [key, value] of project.extraProperties) lines.push(single(value ? `${key}=${value}` : key, 'PROJECT property', false));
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
		names.set(mbcs, new TextDecoder('utf-16le').decode(bytes.subarray(end + 1, wide)));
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
