/**
 * Hierarchical MS-CFB writer, listing and repair.
 *
 * `buildOle2` stays the flat writer whose exact layout PowerPoint was
 * validated against. This module adds what a general compound-file library
 * needs on top: nested storages, per-entry CLSIDs, state bits and
 * timestamps, a `listCompoundFile` -> edit -> `buildCompoundFile` round trip
 * (add, delete or move entries by editing the node array), and
 * `repairCompoundFile`, which rewrites a leniently readable container into a
 * canonical one.
 *
 * Reference: [MS-CFB] Compound Binary File Format
 *
 * @module ole2-tree-write
 */

import { ENTRY_TYPE_ROOT, ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM, type Ole2ParseWarning, type Ole2ReadOptions } from './ole2-parser-types.js';
import { parseOle2 } from './ole2-parser-read.js';
import { planCompoundFile } from './ole2-tree-layout.js';
import { writeParts } from './ole2-tree-parts.js';

/** One storage or stream below the root. A node with `data` is a stream. */
export interface CompoundFileNode {
	/** Names from the root down, e.g. `['ObjectPool', '_1234', 'Workbook']`. */
	path: readonly string[];
	/** Stream bytes. Omit for a storage. */
	data?: Uint8Array;
	clsid?: Uint8Array;
	stateBits?: number;
	created?: Date;
	modified?: Date;
	/** Exact FILETIME ticks. Clear both this field and created to unset a listed timestamp. */
	createdFileTime?: bigint;
	/** Exact FILETIME ticks. Clear both this field and modified to unset a listed timestamp. */
	modifiedFileTime?: bigint;
}

export interface CompoundFileBuildOptions {
	/** Sector layout. Defaults to v3 (512 bytes); v4 uses 4096 bytes. */
	majorVersion?: 3 | 4;
	rootClsid?: Uint8Array;
	rootStateBits?: number;
	rootModified?: Date;
	rootModifiedFileTime?: bigint;
	/** Streams smaller than this go to the mini stream. Default 4096; 0 disables it. */
	miniStreamCutoff?: number;
}

/**
 * Build a v3 or v4 compound file from storages and streams. Parent storages are
 * created implicitly; list a storage explicitly to give it a CLSID, state
 * bits or timestamps, or to keep it when empty. A v3 file is limited to 2 GiB.
 * `buildCompoundFileParts` writes files that do not fit in one array.
 */
export function buildCompoundFile(nodes: readonly CompoundFileNode[], options: CompoundFileBuildOptions = {}): Uint8Array {
	const plan = planCompoundFile(nodes, options);
	let out: Uint8Array;
	try { out = new Uint8Array(plan.size); }
	catch { throw new Error(`A compound file of ${plan.size} bytes does not fit in one Uint8Array; use buildCompoundFileParts`); }
	let at = 0;
	for (const part of writeParts(plan)) { out.set(part, at); at += part.length; }
	return out;
}

type ParsedFile = ReturnType<typeof parseOle2>;

/** Reachable storages and streams; unreadable streams throw or land in `dropped`. */
function collect(file: ParsedFile, dropUnreadable: boolean) {
	const root = file.entries.find((entry) => entry.type === ENTRY_TYPE_ROOT)!;
	const nodes: CompoundFileNode[] = [];
	const dropped: string[][] = [];
	for (const entry of file.entries) {
		if (!entry.path?.length || (entry.type !== ENTRY_TYPE_STORAGE && entry.type !== ENTRY_TYPE_STREAM)) continue;
		let data: Uint8Array | undefined;
		if (entry.type === ENTRY_TYPE_STREAM) {
			try {
				data = file.getStreamById(entry.id);
			} catch (error) {
				if (!dropUnreadable) throw error;
				dropped.push([...entry.path]);
				continue;
			}
		}
		nodes.push({
			path: [...entry.path], data, stateBits: entry.stateBits, created: entry.created, modified: entry.modified,
			createdFileTime: entry.createdFileTime, modifiedFileTime: entry.modifiedFileTime,
			clsid: entry.clsid.some((byte) => byte !== 0) ? entry.clsid : undefined,
		});
	}
	const options: CompoundFileBuildOptions = { rootClsid: root.clsid, rootStateBits: root.stateBits, rootModified: root.modified, rootModifiedFileTime: root.modifiedFileTime };
	return { nodes, options, dropped };
}

function isVersion4(input: Uint8Array | ArrayBuffer): boolean {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint16(0x1a, true) === 4;
}

/**
 * Every reachable storage and stream with its bytes. Edit the array (push to
 * add, filter to delete, change `path` to move or rename) and pass it with
 * `options` to `buildCompoundFile`.
 */
export function listCompoundFile(input: Uint8Array | ArrayBuffer, readOptions: Ole2ReadOptions = {}): {
	nodes: CompoundFileNode[];
	options: CompoundFileBuildOptions;
	warnings: Ole2ParseWarning[];
} {
	const file = parseOle2(input, readOptions);
	const { nodes, options } = collect(file, false);
	if (isVersion4(input)) options.majorVersion = 4;
	return { nodes, options, warnings: file.warnings };
}

export interface CompoundFileRepairResult {
	bytes: Uint8Array;
	/** Irregularities the lenient reader accepted in the input. */
	warnings: Ole2ParseWarning[];
	/** Streams whose allocation could not be read without inventing bytes. */
	dropped: string[][];
}

export interface CompoundFileRepairOptions {
	/** Leave out streams that cannot be read, instead of throwing. */
	dropUnreadable?: boolean;
	/** Write a v4 file for a v4 input. Without it the result is always v3. */
	keepVersion?: boolean;
}

/** What a repair before an edit found; see `CompoundFileRepairResult`. */
export type CompoundFileRepairReport = Pick<CompoundFileRepairResult, 'warnings' | 'dropped'>;

/**
 * Rewrite a leniently readable container as a canonical file, v3 unless
 * `keepVersion` is set: one root,
 * contiguous chains, balanced directory trees and exact header counts, with
 * names, CLSIDs, state bits and timestamps kept. Stale unreachable slots are
 * discarded. A stream whose bytes cannot be read throws unless
 * `dropUnreadable` is set, in which case it is omitted and listed in `dropped`.
 */
export function repairCompoundFile(input: Uint8Array | ArrayBuffer, options: CompoundFileRepairOptions = {}): CompoundFileRepairResult {
	const file = parseOle2(input);
	const { nodes, options: build, dropped } = collect(file, options.dropUnreadable === true);
	if (options.keepVersion && isVersion4(input)) build.majorVersion = 4;
	return { bytes: buildCompoundFile(nodes, build), warnings: file.warnings, dropped };
}
