/** Allocation tables of a validated container: FAT sector ids in FAT order and
 * the DIFAT sectors that list the ones past the header's 109 slots. */
export interface CompoundAllocationTable {
	readonly fatIds: readonly number[];
	readonly difatIds: readonly number[];
	readonly sectorSize: number;
}

const HEADER_FAT_SLOTS = 109;
const FREE = 0xffffffff, END = 0xfffffffe, FAT = 0xfffffffd, DIFAT = 0xfffffffc;
/** [MS-CFB] 2.2: v3 files stay below 2 GiB. The same offset starts the v4 range lock sector. */
const RANGE_LOCK_OFFSET = 0x7fffff00;

/** Write a 64-bit directory stream size. */
export function writeCompoundStreamSize(view: DataView, entryOffset: number, size: number): void {
	view.setUint32(entryOffset + 120, size % 0x100000000, true);
	view.setUint32(entryOffset + 124, Math.floor(size / 0x100000000), true);
}

/** Append allocations without relocating any existing physical sector. FAT and
 * DIFAT sectors are appended as needed. Undefined when the file would pass the
 * v3 size limit or cannot be allocated. The payloads take the sectors in `places`
 * first; those must be free or about to be released. */
export function appendCompoundAllocations(
	input: Uint8Array,
	table: CompoundAllocationTable,
	payloads: readonly Uint8Array[],
	places: readonly number[] = [],
): {
	bytes: Uint8Array;
	view: DataView;
	chains: number[][];
	writeFat: (id: number, value: number) => void;
} | undefined {
	const { sectorSize } = table;
	const sectorCount = input.length / sectorSize - 1;
	const entriesPerFat = sectorSize / 4, perDifat = entriesPerFat - 1;
	const counts = payloads.map((payload) => Math.ceil(payload.length / sectorSize));
	// A v4 file past 2 GiB reserves the sector holding the range lock bytes.
	const lockId = sectorSize === 4096 ? Math.floor(RANGE_LOCK_OFFSET / sectorSize) - 1 : -1;
	const free = places.filter((id) => id !== lockId);
	const payloadSectors = Math.max(0, counts.reduce((sum, count) => sum + count, 0) - free.length);
	let fatCount = table.fatIds.length, difatCount = table.difatIds.length, totalSectors = 0;
	for (;;) {
		difatCount = Math.max(difatCount, Math.ceil((fatCount - HEADER_FAT_SLOTS) / perDifat));
		totalSectors = sectorCount + payloadSectors + fatCount - table.fatIds.length + difatCount - table.difatIds.length;
		if (sectorCount <= lockId && totalSectors > lockId) totalSectors++;
		if (totalSectors <= fatCount * entriesPerFat) break;
		fatCount = Math.max(fatCount + 1, Math.ceil(totalSectors / entriesPerFat));
	}
	const length = (totalSectors + 1) * sectorSize;
	if (sectorSize === 512 && length > RANGE_LOCK_OFFSET) return undefined;
	let bytes: Uint8Array;
	try { bytes = new Uint8Array(length); } catch { return undefined; }
	bytes.set(input);
	const view = new DataView(bytes.buffer), fatIds = [...table.fatIds], difatIds = [...table.difatIds];
	let next = sectorCount;
	const take = (): number => {
		if (next === lockId) next++;
		return next++;
	};
	const offset = (id: number) => (id + 1) * sectorSize;
	let used = 0;
	const chains: number[][] = payloads.map((payload, index) => {
		const chain = Array.from({ length: counts[index]! }, () => free[used++] ?? take());
		chain.forEach((id, i) => {
			const part = payload.subarray(i * sectorSize, (i + 1) * sectorSize);
			bytes.set(part, offset(id));
			// Nothing of what a place held before stays behind the payload.
			if (part.length < sectorSize) bytes.fill(0, offset(id) + part.length, offset(id) + sectorSize);
		});
		return chain;
	});
	while (fatIds.length < fatCount) {
		const id = take();
		fatIds.push(id);
		bytes.fill(0xff, offset(id), offset(id) + sectorSize);
	}
	while (difatIds.length < difatCount) {
		const id = take(), previous = difatIds.at(-1);
		difatIds.push(id);
		bytes.fill(0xff, offset(id), offset(id) + sectorSize);
		view.setUint32(offset(id) + sectorSize - 4, END, true);
		view.setUint32(previous === undefined ? 0x44 : offset(previous) + sectorSize - 4, id, true);
	}
	for (let i = table.fatIds.length; i < fatCount; i++) {
		const at = i < HEADER_FAT_SLOTS ? 0x4c + i * 4
			: offset(difatIds[Math.floor((i - HEADER_FAT_SLOTS) / perDifat)]!) + ((i - HEADER_FAT_SLOTS) % perDifat) * 4;
		view.setUint32(at, fatIds[i]!, true);
	}
	view.setUint32(0x2c, fatCount, true);
	view.setUint32(0x48, difatCount, true);
	const writeFat = (id: number, value: number) => view.setUint32(offset(fatIds[Math.floor(id / entriesPerFat)]!) + (id % entriesPerFat) * 4, value, true);
	for (const chain of chains) chain.forEach((id, i) => writeFat(id, chain[i + 1] ?? END));
	for (const id of fatIds) writeFat(id, FAT);
	for (const id of difatIds) writeFat(id, DIFAT);
	if (sectorCount <= lockId && totalSectors > lockId) writeFat(lockId, END);
	return { bytes, view, chains, writeFat };
}

/** Sectors that belong to nothing. */
export const freeCompoundSectors = (table: readonly number[]): number[] => table.flatMap((next, id) => (next === FREE ? [id] : []));

/** Read a bounded chain; table entries beyond physical capacity are absent. */
export function followCompoundAllocation(table: readonly number[], start: number): number[] {
	const ids: number[] = [], seen = new Set<number>();
	for (let id = start; id !== END; id = table[id]!) {
		if (id >= table.length || seen.has(id)) throw new Error('Invalid allocation chain');
		seen.add(id);
		ids.push(id);
	}
	return ids;
}
