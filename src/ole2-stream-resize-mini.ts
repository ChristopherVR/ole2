/** Mini-stream resizing preserves existing mini IDs, root bytes and hierarchy. */
import { appendCompoundAllocations, followCompoundAllocation, freeCompoundSectors, writeCompoundStreamSize, type CompoundAllocationTable } from './ole2-stream-resize-allocation.js';

const END = 0xfffffffe, FREE = 0xffffffff, MINI = 64;
type Allocation = { start: number; size: number; offset: number };

export function resizeMiniCompoundStream(
	input: Uint8Array,
	fat: readonly number[],
	table: CompoundAllocationTable,
	root: Allocation,
	target: Allocation,
	replacement: Uint8Array,
	cutoff: number,
	/** Overwrite with zeros what is released. */
	clear = false,
	/** Take released places again before the file grows. */
	reuse = false,
): Uint8Array | undefined {
	const free = reuse ? freeCompoundSectors(fat) : [];
	const { fatIds, sectorSize: SECTOR } = table, ENTRIES = SECTOR / 4;
	const inputView = new DataView(input.buffer, input.byteOffset, input.byteLength);
	const miniFatCount = inputView.getUint32(0x40, true);
	const miniFatSectors = miniFatCount ? followCompoundAllocation(fat, inputView.getUint32(0x3c, true)) : [];
	if (miniFatSectors.length !== miniFatCount) throw new Error('Invalid mini FAT count');
	const rootSectors = root.size ? followCompoundAllocation(fat, root.start) : [];
	if (rootSectors.length !== Math.ceil(root.size / SECTOR)) throw new Error('Invalid root mini stream');
	const miniCapacity = Math.floor(root.size / MINI), miniFat: number[] = [];
	for (const id of miniFatSectors) {
		for (let slot = 0; slot < ENTRIES && miniFat.length < miniCapacity; slot++) miniFat.push(inputView.getUint32((id + 1) * SECTOR + slot * 4, true));
	}
	const wasMini = target.size < cutoff;
	const oldChain = target.size ? followCompoundAllocation(wasMini ? miniFat : fat, target.start) : [];
	if (oldChain.length !== Math.ceil(target.size / (wasMini ? MINI : SECTOR))) throw new Error('Invalid stream allocation');
	const eraseSectors = (bytes: Uint8Array, ids: readonly number[]) => { if (clear) for (const id of ids) bytes.fill(0, (id + 1) * SECTOR, (id + 2) * SECTOR); };
	/** The old mini sectors, where the root's own sectors stay. */
	const eraseMini = (bytes: Uint8Array) => { if (clear) for (const id of oldChain) { const at = (rootSectors[Math.floor((id * MINI) / SECTOR)]! + 1) * SECTOR + ((id * MINI) % SECTOR); bytes.fill(0, at, at + MINI); } };
	if (!replacement.length) {
		// Deletion needs only metadata updates, so it also works when the file
		// has no remaining capacity for appended root allocations.
		const bytes = new Uint8Array(input), view = new DataView(bytes.buffer);
		for (const id of oldChain) {
			const sectors = wasMini ? miniFatSectors : fatIds;
			view.setUint32((sectors[Math.floor(id / ENTRIES)]! + 1) * SECTOR + (id % ENTRIES) * 4, FREE, true);
		}
		view.setUint32(target.offset + 116, END, true);
		writeCompoundStreamSize(view, target.offset, 0);
		if (wasMini) eraseMini(bytes); else eraseSectors(bytes, oldChain);
		return bytes;
	}
	if (replacement.length >= cutoff) {
		// Mini -> regular: existing root bytes and root allocation stay intact.
		const output = appendCompoundAllocations(input, table, [replacement], free);
		if (!output) return undefined;
		for (const id of oldChain) output.view.setUint32((miniFatSectors[Math.floor(id / ENTRIES)]! + 1) * SECTOR + (id % ENTRIES) * 4, FREE, true);
		output.view.setUint32(target.offset + 116, output.chains[0]![0] ?? END, true);
		writeCompoundStreamSize(output.view, target.offset, replacement.length);
		eraseMini(output.bytes);
		return output.bytes;
	}

	// Append mini IDs after the full original root capacity; do not reuse free
	// root bytes, which may contain opaque application data worth retaining,
	// unless the caller wants them reused.
	const firstMini = Math.ceil(root.size / MINI), count = Math.ceil(replacement.length / MINI);
	const freeMini = reuse ? [...(wasMini ? oldChain : []), ...freeCompoundSectors(miniFat)].slice(0, count) : [];
	const added = count - freeMini.length;
	const chain = [...freeMini, ...Array.from({ length: added }, (_, i) => firstMini + i)];
	const newRootSize = added ? (firstMini + added) * MINI : root.size;
	const newRoot = new Uint8Array(newRootSize);
	rootSectors.forEach((id, i) => newRoot.set(input.subarray((id + 1) * SECTOR, (id + 1) * SECTOR + Math.min(SECTOR, root.size - i * SECTOR)), i * SECTOR));
	if (clear && wasMini) for (const id of oldChain) newRoot.fill(0, id * MINI, (id + 1) * MINI);
	chain.forEach((id, i) => {
		const part = replacement.subarray(i * MINI, (i + 1) * MINI);
		newRoot.fill(0, id * MINI + part.length, (id + 1) * MINI);
		newRoot.set(part, id * MINI);
	});
	const newMiniFatCount = Math.max(miniFatCount, Math.ceil((firstMini + added) / ENTRIES));
	const newMiniFat = new Uint8Array(newMiniFatCount * SECTOR).fill(0xff);
	miniFatSectors.forEach((id, i) => newMiniFat.set(input.subarray((id + 1) * SECTOR, (id + 2) * SECTOR), i * SECTOR));
	const miniView = new DataView(newMiniFat.buffer);
	if (wasMini) for (const id of oldChain) miniView.setUint32(id * 4, FREE, true);
	chain.forEach((id, i) => miniView.setUint32(id * 4, chain[i + 1] ?? END, true));
	// Only root, MiniFAT and a regular target being migrated are released.
	const old = [...rootSectors, ...miniFatSectors, ...(wasMini ? [] : oldChain)];
	const output = appendCompoundAllocations(input, table, [newRoot, newMiniFat], reuse ? [...old, ...free] : []);
	if (!output) return undefined;
	const kept = new Set(output.chains.flat());
	const released = old.filter((id) => !kept.has(id));
	for (const id of released) output.writeFat(id, FREE);
	eraseSectors(output.bytes, released);
	output.view.setUint32(root.offset + 116, output.chains[0]![0] ?? END, true);
	writeCompoundStreamSize(output.view, root.offset, newRootSize);
	output.view.setUint32(0x3c, output.chains[1]![0] ?? END, true);
	output.view.setUint32(0x40, newMiniFatCount, true);
	output.view.setUint32(target.offset + 116, chain[0] ?? END, true);
	writeCompoundStreamSize(output.view, target.offset, replacement.length);
	return output.bytes;
}
