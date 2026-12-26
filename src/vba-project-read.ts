/**
 * `readVbaProject`: the [MS-OVBA] project root storage (`vbaProject.bin`,
 * a `.doc` `Macros` storage, an `.xls` `_VBA_PROJECT_CUR` storage, or the
 * storage inside a `.ppt` VBA project atom) as a `VbaProject` model.
 *
 * Module source is decompressed from MODULEOFFSET; the performance cache
 * before it is never decoded. Everything the writer does not regenerate is
 * kept in `preserved`.
 *
 * @module vba-project-read
 */

import type { CfbStorage } from './cfb-storage.js';
import { decodeVbaText, isVbaCodePageSupported } from './vba-codepage.js';
import { decompressVbaContainer } from './vba-compression.js';
import { readVbaDir } from './vba-dir-read.js';
import { VbaBudget, VbaError, asVbaBytes, resolveVbaLimits, type VbaLimits } from './vba-limits.js';
import type { VbaModule, VbaModuleKind, VbaPreservedEntry, VbaProject } from './vba-model.js';
import { readVbaProjectText, readVbaProjectWm } from './vba-project-text.js';
import { readVbaProtection } from './vba-protection.js';
import { containerCall, vbaStreamIndex, vbaTreeFromBytes, vbaTreeFromStorage, type VbaStorageTree } from './vba-storage.js';
import { rememberVbaProject } from './vba-project-state.js';

/** Options for `readVbaProject`. */
export interface VbaReadOptions {
	/** Resource limits; unspecified values use `DEFAULT_VBA_LIMITS`. */
	limits?: Partial<VbaLimits>;
	/** For byte input: the project storage path inside the file, e.g. `['Macros']` (.doc) or `['_VBA_PROJECT_CUR']` (.xls). */
	storagePath?: readonly string[];
}

const SRP = /^__SRP_[0-9A-F]+$/i;

/** Read a VBA project from compound-file bytes or a `CfbStorage`. Malformed input throws `VbaError`. */
export function readVbaProject(input: Uint8Array | ArrayBuffer | CfbStorage, options: VbaReadOptions = {}): VbaProject {
	const budget = new VbaBudget(resolveVbaLimits(options.limits));
	const bytes = asVbaBytes(input);
	let tree: VbaStorageTree;
	if (bytes) tree = vbaTreeFromBytes(bytes, options.storagePath ?? [], budget);
	else if (input && typeof input === 'object' && 'children' in input && 'entry' in input) tree = vbaTreeFromStorage(input, budget);
	else throw new VbaError('invalid-model', 'readVbaProject expects a Uint8Array, an ArrayBuffer or a CfbStorage');
	return containerCall('Unreadable VBA project', () => readTree(tree, budget));
}

function readTree(tree: VbaStorageTree, budget: VbaBudget): VbaProject {
	const { limits } = budget;
	const diagnostics: string[] = [];
	const stream = vbaStreamIndex(tree.entries);
	const inflate = (data: Uint8Array, what: string) => {
		const out = decompressVbaContainer(data, { maxBytes: Math.min(limits.maxStreamBytes, budget.remaining) });
		budget.charge(out.length, what);
		return out;
	};
	const dir = readVbaDir(inflate(stream(['VBA', 'dir']) ?? missing('VBA/dir'), 'VBA/dir'), limits);
	diagnostics.push(...dir.diagnostics);
	const { codePage } = dir.info;
	if (!isVbaCodePageSupported(codePage)) diagnostics.push(`Code page ${codePage} is not available; text decoded as Windows-1252`);
	const projectText = readVbaProjectText(stream(['PROJECT']) ?? missing('PROJECT'), codePage, limits, dir.info);
	const wm = stream(['PROJECTwm']);
	if (wm) {
		try {
			readVbaProjectWm(wm, codePage, limits);
		} catch (error) {
			if (!(error instanceof VbaError)) throw error;
			diagnostics.push(`PROJECTwm ignored: ${error.message}`);
		}
	}
	const itemKinds = new Map(projectText.items.map(item => [item.name.toLowerCase(), item]));
	const modules: VbaModule[] = dir.modules.map(record => {
		const data = stream(['VBA', record.streamName]) ?? missing(`VBA/${record.streamName}`);
		if (record.textOffset > data.length) throw new VbaError('malformed-dir', `MODULEOFFSET of ${record.name} is past the end of its stream`);
		let raw = inflate(data.subarray(record.textOffset), `VBA/${record.streamName}`);
		// A raw final chunk is zero padded to 4096 bytes ([MS-OVBA] 2.4.1.3.10); the padding is not source.
		let end = raw.length;
		while (end > 0 && raw[end - 1] === 0) end--;
		if (end < raw.length) raw = raw.slice(0, end);
		const item = itemKinds.get(record.name.toLowerCase());
		let kind: VbaModuleKind = record.typeId === 0x0021 ? 'procedural' : item?.kind ?? 'class';
		if (record.typeId === 0x0021 && item && item.kind !== 'procedural') diagnostics.push(`Module ${record.name} is procedural in dir but ${item.kind} in PROJECT`);
		if (record.typeId === 0x0022 && item?.kind === 'procedural') { diagnostics.push(`Module ${record.name} is not procedural in dir but Module= in PROJECT`); kind = 'class'; }
		if (!item) diagnostics.push(`Module ${record.name} is not listed in PROJECT`);
		const source = decodeVbaText(raw, codePage);
		return {
			name: record.name, streamName: record.streamName, kind, docString: record.docString,
			helpContext: record.helpContext, readOnly: record.readOnly, private: record.private, source,
			...(kind === 'document' && item?.documentTypeLibVersion !== undefined ? { documentTypeLibVersion: item.documentTypeLibVersion } : {}),
			originalSource: { codePage, text: source, bytes: raw },
		};
	});
	const moduleStreams = new Set(dir.modules.map(record => `VBA/${record.streamName}`.toUpperCase()));
	const regenerated = (path: string[]) => {
		const key = path.join('/').toUpperCase();
		if (key === 'PROJECT' || key === 'PROJECTWM' || key === 'VBA/DIR' || key === 'VBA/_VBA_PROJECT' || moduleStreams.has(key)) return true;
		return path.length === 2 && path[0]!.toUpperCase() === 'VBA' && SRP.test(path[1]!);
	};
	const vbaProjectStream = stream(['VBA', '_VBA_PROJECT']);
	if (vbaProjectStream && (vbaProjectStream.length < 7 || (vbaProjectStream[0]! | (vbaProjectStream[1]! << 8)) !== 0x61cc)) {
		diagnostics.push('_VBA_PROJECT does not start with the 0x61CC signature');
	}
	if (projectText.name !== undefined && projectText.name !== dir.info.name) diagnostics.push('PROJECT Name differs from the dir PROJECTNAME; dir wins');
	if (!projectText.cmg || !projectText.dpb || !projectText.gc) diagnostics.push('PROJECT stream lacks CMG, DPB or GC');
	const project: VbaProject = {
		info: dir.info,
		references: dir.references,
		modules,
		projectId: projectText.id,
		packages: projectText.packages,
		...(projectText.exeName32 === undefined ? {} : { exeName32: projectText.exeName32 }),
		...(projectText.versionCompatible32 === undefined ? {} : { versionCompatible32: projectText.versionCompatible32 }),
		extraProperties: projectText.extraProperties,
		protection: readVbaProtection(projectText.cmg ?? '', projectText.dpb ?? '', projectText.gc ?? ''),
		hostExtenders: projectText.hostExtenders,
		workspace: projectText.workspace,
		extraSections: projectText.extraSections,
		...(tree.rootClsid ? { rootClsid: tree.rootClsid } : {}),
		preserved: preservedEntries(tree, regenerated),
		report: {
			hasVbaProjectStream: vbaProjectStream !== undefined,
			...(vbaProjectStream && vbaProjectStream.length >= 4 ? { vbaProjectVersion: vbaProjectStream[2]! | (vbaProjectStream[3]! << 8) } : {}),
			diagnostics,
		},
	};
	rememberVbaProject(project, tree.entries, tree.original);
	return project;
}

/** Entries the writer does not regenerate. A storage without metadata that has
 * descendants is implied by them and left out, so the model stays minimal. */
function preservedEntries(tree: VbaStorageTree, regenerated: (path: string[]) => boolean): VbaPreservedEntry[] {
	const kept = tree.entries.filter(item => !(item.data && regenerated(item.path)));
	const prefixes = new Set<string>();
	for (const item of tree.entries) for (let length = 1; length < item.path.length; length++) prefixes.add(item.path.slice(0, length).join('/').toUpperCase());
	return kept.filter(item => item.data || item.clsid || item.stateBits || !prefixes.has(item.path.join('/').toUpperCase()));
}

function missing(path: string): never {
	throw new VbaError('missing-stream', `VBA project has no ${path} stream`);
}
