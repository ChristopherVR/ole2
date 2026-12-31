/** Preservation-safe resizing of streams in v3 and v4 MS-CFB containers. */
import { hasEditableAllocation, readCompoundFileStream, replaceCompoundFileStream } from './ole2-stream-edit.js';
import { appendCompoundAllocations, followCompoundAllocation as follow, freeCompoundSectors, writeCompoundStreamSize } from './ole2-stream-resize-allocation.js';
import { resizeMiniCompoundStream } from './ole2-stream-resize-mini.js';
import { listCompoundFile, repairCompoundFile, type CompoundFileRepairReport, type CompoundFileRepairResult } from './ole2-tree-write.js';

const END = 0xfffffffe, FREE = 0xffffffff, FAT = 0xfffffffd, DIFAT = 0xfffffffc;

export type CompoundFileStreamResizeFailure =
	| 'invalid-or-missing-stream'
	| 'unsafe-edit'
	| 'unsupported-version'
	| 'unsupported-difat'
	| 'unsupported-layout'
	| 'unsupported-mini-stream'
	| 'unsupported-mini-transition'
	| 'allocation-limit';

export type CompoundFileStreamResizeResult =
	/** `repaired` is set when the container was rebuilt before the edit. */
	| { ok: true; bytes: Uint8Array; repaired?: CompoundFileRepairReport }
	| { ok: false; bytes: Uint8Array; reason: CompoundFileStreamResizeFailure };

export interface CompoundFileStreamResizeOptions {
	/** Rebuild an irregular container before the edit instead of refusing it. This keeps every
	 * storage and stream with its metadata, but not the physical layout. `dropUnreadable` also leaves
	 * out streams that cannot be read; without it such a container is still refused. A regular
	 * container is edited in place as always. */
	readonly repair?: boolean | { readonly dropUnreadable?: boolean };
	/** Overwrite the sectors this edit releases with zeros. Without it the old content stays in the
	 * file, where no stream refers to it. */
	readonly clearReleased?: boolean;
	/** Write the stream over its old content and into free sectors before the file grows, so that
	 * repeated edits do not add a copy of the stream each time. What free sectors held is lost. */
	readonly reuseReleased?: boolean;
}

type Slot = { id: number; name: string; type: number; left: number; right: number; child: number; start: number; size: number; offset: number };

function findSlot(slots: Map<number, Slot>, path: readonly string[]): Slot {
	let parent = slots.get(0);
	if (!parent || parent.type !== 5) throw new Error('Invalid root');
	const parents = new Set<number>();
	for (let part = 0; part < path.length; part++) {
		if (parents.has(parent.id)) throw new Error('Cyclic storage hierarchy');
		parents.add(parent.id);
		const stack = [parent.child], seen = new Set<number>(), matches: Slot[] = [];
		while (stack.length) {
			const id = stack.pop()!;
			if (id === FREE) continue;
			if (seen.has(id)) throw new Error('Invalid directory tree');
			seen.add(id);
			const slot = slots.get(id);
			if (!slot) throw new Error('Missing directory slot');
			if (slot.name.toLocaleLowerCase() === path[part]!.toLocaleLowerCase()) matches.push(slot);
			stack.push(slot.left, slot.right);
		}
		if (matches.length !== 1) throw new Error('Missing or ambiguous stream');
		parent = matches[0]!;
		if (parent.type !== (part === path.length - 1 ? 2 : 1)) throw new Error('Invalid storage path');
	}
	return parent;
}

function validateHierarchy(slots: Map<number, Slot>): void {
	const owners = new Set<number>(), storages = [0];
	while (storages.length) {
		const storage = slots.get(storages.pop()!)!;
		const stack = [storage.child], names = new Set<string>();
		while (stack.length) {
			const id = stack.pop()!;
			if (id === FREE) continue;
			const slot = slots.get(id);
			if (!slot || (slot.type !== 1 && slot.type !== 2) || owners.has(id)) throw new Error('Ambiguous directory ownership');
			const name = slot.name.toLocaleLowerCase();
			if (names.has(name)) throw new Error('Duplicate sibling name');
			names.add(name);
			owners.add(id);
			stack.push(slot.left, slot.right);
			if (slot.type === 1) storages.push(id);
		}
	}
	if (owners.size !== slots.size - 1) throw new Error('Unreachable directory entries');
}

/** Replace a stream, allowing its payload length and allocation class to change. The path
 * includes every storage name relative to the root. Existing hierarchy and
 * opaque bytes are retained. Changes are limited to target/root allocation
 * start/size, affected FAT/MiniFAT links and header allocation counts/pointers.
 * New payload or mini-container sectors are appended; released sectors become
 * free without erasing their bytes, unless `clearReleased` is set. With
 * `reuseReleased` they are taken first. Emptying a stream needs no new allocation.
 *
 * Scope: canonical v3 (512-byte sectors) and v4 (4096-byte sectors) files,
 * cutoff 4096 or the existing cutoff-0 compatibility layout. When the FAT
 * outgrows its listed sectors, new FAT sectors are appended and listed in the
 * header, then in existing or newly appended DIFAT sectors ([MS-CFB] 2.5).
 * Mini streams may resize or move to/from regular allocations. Existing mini
 * IDs and root bytes are retained when the root mini stream is extended.
 * Output past the version's file-size limit is refused as `allocation-limit`.
 * Same-length edits still use the existing validator.
 * Encrypted or overlapping allocations fail safely. Failure returns the exact
 * original input reference and a reason. No input buffer is mutated.
 *
 * `repair` rebuilds an irregular container first; the edit itself is the same.
 *
 * This edits the CFB container only. A format-specific caller must also repair
 * offsets and lengths inside its DOC/XLS/PPT stream payload.
 * Reference: [MS-CFB] sections 2.2, 2.3 and 2.6.
 */
export function resizeCompoundFileStream(
	input: Uint8Array,
	path: readonly string[],
	replacement: Uint8Array,
	options: CompoundFileStreamResizeOptions = {},
): CompoundFileStreamResizeResult {
	const clear = options.clearReleased === true, reuse = options.reuseReleased === true;
	const result = resize(input, path, replacement, false, clear, reuse);
	if (result.ok || !options.repair || result.reason === 'allocation-limit') return result;
	try {
		const { bytes, warnings, dropped } = repairCompoundFile(input, { keepVersion: true, dropUnreadable: dropsUnreadable(options.repair) });
		const repaired = resize(bytes, path, replacement, false, clear, reuse);
		return repaired.ok ? { ...repaired, repaired: { warnings, dropped } } : result;
	} catch {
		return result;
	}
}

const dropsUnreadable = (repair: CompoundFileStreamResizeOptions['repair']) => typeof repair === 'object' && repair.dropUnreadable === true;

/** Rebuild a container that in-place or structural edits would refuse. Undefined for a regular one.
 * Throws when it cannot be read, or holds unreadable streams and `dropUnreadable` is not set. */
export function repairIrregularCompoundFile(input: Uint8Array, repair: NonNullable<CompoundFileStreamResizeOptions['repair']>): CompoundFileRepairResult | undefined {
	return isRegular(input) ? undefined : repairCompoundFile(input, { keepVersion: true, dropUnreadable: dropsUnreadable(repair) });
}

function isRegular(input: Uint8Array): boolean {
	try {
		const { nodes, warnings } = listCompoundFile(input, { strict: true });
		if (warnings.some(({ code }) => code !== 'size-high-bits')) return false;
		const probe = nodes.find((node) => node.data?.length) ?? nodes.find((node) => node.data);
		return !probe || resize(input, probe.path, probe.data!, true).ok;
	} catch {
		return false;
	}
}

/** `allowEncrypted` is for checking the container only: its result must not be used. */
function resize(input: Uint8Array, path: readonly string[], replacement: Uint8Array, allowEncrypted = false, clear = false, reuse = false): CompoundFileStreamResizeResult {
	const fail = (reason: CompoundFileStreamResizeFailure): CompoundFileStreamResizeResult => ({ ok: false, bytes: input, reason });
	try {
		if (input.length < 512 || !path.length || path.some((part) => !part)) return fail('invalid-or-missing-stream');
		const view = new DataView(input.buffer, input.byteOffset, input.byteLength);
		const read = (offset: number) => view.getUint32(offset, true);
		const version = view.getUint16(0x1a, true);
		if (version !== 3 && version !== 4) return fail('unsupported-version');
		const SECTOR = version === 4 ? 4096 : 512, FAT_ENTRIES = SECTOR / 4, DIRECTORY_ENTRIES = SECTOR / 128;
		const cutoff = read(0x38);
		if (cutoff !== 0 && cutoff !== 4096) return fail('unsupported-layout');
		const original = readCompoundFileStream(input, path);
		if (!original) return fail('invalid-or-missing-stream');
		const name = path[path.length - 1]!.toLocaleLowerCase();
		if (!allowEncrypted && name === 'worddocument' && original.length >= 12 && ((original[10]! | (original[11]! << 8)) & 0x8100)) return fail('unsafe-edit');
		if (!allowEncrypted && (name === 'book' || name === 'workbook')) {
			for (let offset = 0; offset + 4 <= original.length;) {
				const record = original[offset]! | (original[offset + 1]! << 8);
				const length = original[offset + 2]! | (original[offset + 3]! << 8);
				if (record === 0x002f) return fail('unsafe-edit');
				if (record === 0x000a || offset + 4 + length > original.length) break;
				offset += 4 + length;
			}
		}
		// Reuse the existing global allocation-alias and encryption safety gate.
		if (allowEncrypted ? !hasEditableAllocation(input, path, original) : replaceCompoundFileStream(input, path, original) === input) return fail('unsafe-edit');
		const sameLength = replacement.length === original.length;

		const sectorCount = input.length / SECTOR - 1, fatCount = read(0x2c);
		if (sectorCount > fatCount * FAT_ENTRIES) return fail('unsafe-edit');
		// The validated reader above bounds and de-duplicates the DIFAT chain.
		const difatIds: number[] = [];
		for (let i = 0, id = read(0x44); i < read(0x48); i++) {
			difatIds.push(id);
			id = read((id + 2) * SECTOR - 4);
		}
		const perDifat = FAT_ENTRIES - 1;
		if (fatCount > 109 + difatIds.length * perDifat) return fail('unsafe-edit');
		const fatIds = Array.from({ length: fatCount }, (_, i) => i < 109 ? read(0x4c + 4 * i)
			: read((difatIds[Math.floor((i - 109) / perDifat)]! + 1) * SECTOR + ((i - 109) % perDifat) * 4));
		const fat: number[] = [];
		for (const id of fatIds) {
			for (let i = 0; i < FAT_ENTRIES && fat.length < sectorCount; i++) fat.push(read((id + 1) * SECTOR + i * 4));
		}
		if (fatIds.some((id) => fat[id] !== FAT) || difatIds.some((id) => fat[id] !== DIFAT)) return fail('unsafe-edit');
		const slots = new Map<number, Slot>();
		const directoryChain = follow(fat, read(0x30));
		if (version === 4 && read(0x28) !== directoryChain.length) return fail('unsafe-edit');
		for (const [block, sector] of directoryChain.entries()) {
			for (let entry = 0; entry < DIRECTORY_ENTRIES; entry++) {
				const offset = (sector + 1) * SECTOR + entry * 128, type = view.getUint8(offset + 66);
				if (!type) continue;
				const nameLength = view.getUint16(offset + 64, true);
				if (![1, 2, 5].includes(type) || nameLength < 2 || nameLength > 64 || nameLength % 2 || view.getUint16(offset + nameLength - 2, true)) return fail('unsafe-edit');
				let name = '';
				for (let i = 0; i < nameLength - 2; i += 2) name += String.fromCharCode(view.getUint16(offset + i, true));
				const id = block * DIRECTORY_ENTRIES + entry;
				// [MS-CFB] 2.6.3: v3 readers ignore the high DWORD; v4 sizes are 64-bit.
				const size = read(offset + 120) + (version === 4 ? read(offset + 124) * 0x100000000 : 0);
				slots.set(id, { id, name, type, left: read(offset + 68), right: read(offset + 72), child: read(offset + 76), start: read(offset + 116), size, offset });
			}
		}
		if ([...slots.values()].filter((slot) => slot.type === 5).length !== 1) return fail('unsafe-edit');
		const target = findSlot(slots, path);
		validateHierarchy(slots);
		if (allowEncrypted) return { ok: true, bytes: input };
		if (sameLength) {
			const bytes = replaceCompoundFileStream(input, path, replacement);
			return bytes === input ? fail('unsafe-edit') : { ok: true, bytes };
		}
		if (original.length < cutoff || replacement.length < cutoff) {
			const bytes = resizeMiniCompoundStream(input, fat, { fatIds, difatIds, sectorSize: SECTOR }, slots.get(0)!, target, replacement, cutoff, clear, reuse);
			return bytes ? { ok: true, bytes } : fail('allocation-limit');
		}
		const oldChain = target.size ? follow(fat, target.start) : [];
		if (target.size !== original.length || oldChain.length !== Math.ceil(target.size / SECTOR)) return fail('unsafe-edit');
		const output = appendCompoundAllocations(input, { fatIds, difatIds, sectorSize: SECTOR }, [replacement], reuse ? [...oldChain, ...freeCompoundSectors(fat)] : []);
		if (!output) return fail('allocation-limit');
		const kept = new Set(output.chains[0]);
		for (const id of oldChain) {
			if (kept.has(id)) continue;
			output.writeFat(id, FREE);
			if (clear) output.bytes.fill(0, (id + 1) * SECTOR, (id + 2) * SECTOR);
		}
		output.view.setUint32(target.offset + 116, output.chains[0]![0] ?? END, true);
		writeCompoundStreamSize(output.view, target.offset, replacement.length);
		return { ok: true, bytes: output.bytes };
	} catch {
		return fail('unsafe-edit');
	}
}
