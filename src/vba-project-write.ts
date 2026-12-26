/**
 * `writeVbaProject`: serialise a `VbaProject` as an [MS-OVBA] project root
 * storage. The dir stream and PROJECT/PROJECTwm are regenerated, every
 * module stream is an empty performance cache followed by its compressed
 * source (MODULEOFFSET 0), and `_VBA_PROJECT` is the version-independent
 * form of [MS-OVBA] 2.3.4.1 (Version 0xFFFF, no performance cache), which
 * makes the host recompile from source. `__SRP_*` caches are dropped;
 * preserved storages and streams are copied.
 *
 * @module vba-project-write
 */

import { compressVbaContainer } from './vba-compression.js';
import { decodeVbaText, encodeVbaText } from './vba-codepage.js';
import { writeVbaDir } from './vba-dir-write.js';
import { VbaError } from './vba-limits.js';
import type { VbaModule, VbaPreservedEntry, VbaProject } from './vba-model.js';
import { writeVbaProjectText, writeVbaProjectWm } from './vba-project-text.js';
import { originalVbaProjectBytes, originalVbaProjectEntries, originalVbaSourceBytes } from './vba-project-state.js';
import { buildCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';

/** Options for `writeVbaProject`. */
export interface VbaWriteOptions {
	/** Return the bytes the project was read from when it is unchanged (default true). */
	reuseOriginal?: boolean;
	/** Compound file sector layout (default 3). */
	majorVersion?: 3 | 4;
}

/** [MS-OVBA] 2.3.4.1: Reserved1 0x61CC, Version 0xFFFF, Reserved2 0x00, Reserved3 0x0000. */
export const VERSION_INDEPENDENT_VBA_PROJECT = Object.freeze([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00]);

const NAME = /^[\p{L}][\p{L}\p{N}_]*$/u;
const RESERVED_STREAMS = /^(dir|_VBA_PROJECT|__SRP_[0-9A-F]+)$/i;

function validate(project: VbaProject): void {
	const names = new Set<string>();
	const streams = new Set<string>();
	for (const module of project.modules) {
		if (!NAME.test(module.name) || module.name.length > 31) throw new VbaError('invalid-model', `Invalid module name ${JSON.stringify(module.name)}`);
		if (!module.streamName || module.streamName.length > 31 || /[\x00-\x1f\\/:!]/.test(module.streamName) || RESERVED_STREAMS.test(module.streamName)) {
			throw new VbaError('invalid-model', `Invalid module stream name ${JSON.stringify(module.streamName)}`);
		}
		const name = module.name.toUpperCase();
		const stream = module.streamName.toUpperCase();
		if (names.has(name)) throw new VbaError('invalid-model', `Duplicate module name ${module.name}`);
		if (streams.has(stream)) throw new VbaError('invalid-model', `Duplicate module stream ${module.streamName}`);
		names.add(name);
		streams.add(stream);
		if (!['procedural', 'document', 'class', 'designer'].includes(module.kind)) throw new VbaError('invalid-model', `Invalid module kind for ${module.name}`);
		if (typeof module.source !== 'string') throw new VbaError('invalid-model', `Module ${module.name} source must be a string`);
		const vbName = VB_NAME.exec(module.source);
		if (!vbName || vbName[1] !== module.name) {
			throw new VbaError('invalid-model', `Module ${module.name} source must start its attributes with Attribute VB_Name = "${module.name}" (use renameVbaModule)`);
		}
		// [MS-OVBA] 2.2.10: a designer's storage is the root storage named by its MODULESTREAMNAME.
		if (module.kind === 'designer' && !project.preserved.some(item => item.path[0]!.toUpperCase() === stream)) {
			throw new VbaError('invalid-model', `Designer module ${module.name} has no ${module.streamName} storage in preserved`);
		}
		// [MS-OVBA] 2.3.5: the VBFrame stream names the designer; Excel cannot load a mismatch.
		const frame = module.kind === 'designer'
			? project.preserved.find(item => item.data && item.path.length === 2 && item.path[0]!.toUpperCase() === stream && item.path[1] === '\u0003VBFrame')
			: undefined;
		const begin = frame?.data ? FRAME_BEGIN.exec(decodeVbaText(frame.data, project.info.codePage)) : null;
		if (begin && begin[1]!.toUpperCase() !== name) {
			throw new VbaError('invalid-model', `Designer ${module.name} has a VBFrame for ${begin[1]} (use renameVbaModule)`);
		}
	}
}

const VB_NAME = /^\ufeff?Attribute VB_Name = "([^"]*)"/m;
const FRAME_BEGIN = /^Begin \{[^}]*\}[ \t]+([^\s]+)/m;

/** VBA source uses CRLF line ends; lone CR or LF are normalised. */
const crlf = (source: string) => source.replace(/\r\n|\r|\n/g, '\r\n');

function moduleBytes(module: VbaModule, codePage: number): Uint8Array {
	return originalVbaSourceBytes(module, codePage) ?? encodeVbaText(crlf(module.source), codePage);
}

/**
 * The storages and streams of the project root storage, with paths relative
 * to it. Legacy callers place them under `Macros` (.doc) or
 * `_VBA_PROJECT_CUR` (.xls) by prefixing each path. An unchanged project
 * returns the entries as read unless `reuseOriginal` is false.
 */
export function writeVbaProjectNodes(project: VbaProject, options: Pick<VbaWriteOptions, 'reuseOriginal'> = {}): CompoundFileNode[] {
	if (options.reuseOriginal !== false) {
		const original = originalVbaProjectEntries(project);
		if (original) return original.map(toNode);
	}
	validate(project);
	const codePage = project.info.codePage;
	const generated: CompoundFileNode[] = [
		{ path: ['PROJECT'], data: writeVbaProjectText(project) },
		{ path: ['PROJECTwm'], data: writeVbaProjectWm(project) },
		{ path: ['VBA', '_VBA_PROJECT'], data: Uint8Array.from(VERSION_INDEPENDENT_VBA_PROJECT) },
		{ path: ['VBA', 'dir'], data: compressVbaContainer(writeVbaDir(project.info, project.references, project.modules)) },
		...project.modules.map(module => ({ path: ['VBA', module.streamName], data: compressVbaContainer(moduleBytes(module, codePage)) })),
	];
	const taken = new Set(generated.map(node => node.path.join('/').toUpperCase()));
	const nodes: CompoundFileNode[] = [];
	for (const item of project.preserved) {
		const key = item.path.join('/').toUpperCase();
		if (taken.has(key)) continue;
		if (item.data && item.path.length === 2 && item.path[0]!.toUpperCase() === 'VBA' && RESERVED_STREAMS.test(item.path[1]!)) continue;
		taken.add(key);
		nodes.push(toNode(item));
	}
	return [...nodes, ...generated];
}

function toNode(item: VbaPreservedEntry): CompoundFileNode {
	const node: CompoundFileNode = { path: [...item.path] };
	if (item.data) node.data = item.data;
	if (item.clsid) node.clsid = item.clsid;
	if (item.stateBits !== undefined) node.stateBits = item.stateBits;
	return node;
}

/**
 * Serialise a project as a compound file whose root is the project storage
 * (`vbaProject.bin`). An unchanged project read from such bytes returns the
 * original bytes unless `reuseOriginal` is false.
 */
export function writeVbaProject(project: VbaProject, options: VbaWriteOptions = {}): Uint8Array {
	if (options.reuseOriginal !== false) {
		const original = originalVbaProjectBytes(project);
		if (original) return original;
	}
	const nodes = writeVbaProjectNodes(project, { reuseOriginal: false });
	try {
		return buildCompoundFile(nodes, {
			...(project.rootClsid ? { rootClsid: project.rootClsid } : {}),
			...(options.majorVersion ? { majorVersion: options.majorVersion } : {}),
		});
	} catch (error) {
		throw new VbaError('invalid-model', `Cannot build the project storage: ${error instanceof Error ? error.message : String(error)}`);
	}
}
