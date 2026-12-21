/** Independent allocation audit for canonical containers. Throws on the first
 * violated [MS-CFB] rule: DIFAT order and marks, FAT marks, chain ownership
 * and lengths, directory counts and free sectors. */
export function auditCfb(bytes: Uint8Array): { fatSectors: number; difatSectors: number; streams: number } {
	const END = 0xfffffffe, FREE = 0xffffffff, FAT = 0xfffffffd, DIFAT = 0xfffffffc;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), u32 = (at: number) => view.getUint32(at, true);
	const check = (condition: boolean, message: string) => { if (!condition) throw new Error(`CFB audit: ${message}`); };
	const major = view.getUint16(0x1a, true), sector = major === 4 ? 4096 : 512, entries = sector / 4;
	check(bytes.length % sector === 0, 'aligned length');
	const count = bytes.length / sector - 1, at = (id: number) => (id + 1) * sector;
	const fatCount = u32(0x2c), difatCount = u32(0x48), listed: number[] = [], difats: number[] = [];
	for (let i = 0; i < 109; i++) listed.push(u32(0x4c + i * 4));
	let next = u32(0x44);
	for (let i = 0; i < difatCount; i++) {
		check(next < count, 'DIFAT sector in file');
		difats.push(next);
		for (let j = 0; j < entries - 1; j++) listed.push(u32(at(next) + j * 4));
		next = u32(at(next) + sector - 4);
	}
	check(next === END, 'DIFAT terminator');
	check(difatCount === 0 || fatCount > 109 + (difatCount - 1) * (entries - 1), 'no spare DIFAT sectors');
	const fats = listed.slice(0, fatCount);
	check(fats.length === fatCount && fats.every(id => id < count) && listed.slice(fatCount).every(id => id === FREE), 'dense DIFAT');
	const fat = new Uint32Array(count);
	check(fatCount * entries >= count, 'FAT covers file');
	for (let id = 0; id < fatCount * entries; id++) {
		const value = u32(at(fats[Math.floor(id / entries)]!) + (id % entries) * 4);
		if (id < count) fat[id] = value; else check(value === FREE, 'FAT padding is free');
	}
	const owner = new Uint8Array(count);
	const own = (id: number, what: string) => { check(id < count && !owner[id], `${what} sector ${id} owned once`); owner[id] = 1; };
	const chain = (table: Uint32Array, start: number, own: (id: number) => void) => {
		let length = 0;
		for (let id = start; id !== END; id = table[id]!) { own(id); length++; }
		return length;
	};
	for (const id of fats) { own(id, 'FAT'); check(fat[id] === FAT, 'FAT mark'); }
	for (const id of difats) { own(id, 'DIFAT'); check(fat[id] === DIFAT, 'DIFAT mark'); }
	const directory: number[] = [], miniFats: number[] = [];
	chain(fat, u32(0x30), id => { own(id, 'directory'); directory.push(id); });
	check(u32(0x28) === (major === 4 ? directory.length : 0), 'directory sector count');
	if (u32(0x40)) chain(fat, u32(0x3c), id => { own(id, 'mini FAT'); miniFats.push(id); });
	check(miniFats.length === u32(0x40), 'mini FAT count');
	const slots = directory.flatMap(id => Array.from({ length: sector / 128 }, (_, i) => at(id) + i * 128));
	const size = (slot: number) => u32(slot + 120) + (major === 4 ? u32(slot + 124) * 2 ** 32 : 0);
	const root = slots.find(slot => bytes[slot + 66] === 5)!, rootSize = size(root);
	check((rootSize ? chain(fat, u32(root + 116), id => own(id, 'root')) : 0) === Math.ceil(rootSize / sector), 'root length');
	const minis = Math.floor(rootSize / 64), miniFat = new Uint32Array(minis), miniOwner = new Uint8Array(minis);
	for (let id = 0; id < miniFats.length * entries; id++) {
		const value = u32(at(miniFats[Math.floor(id / entries)]!) + (id % entries) * 4);
		if (id < minis) miniFat[id] = value; else check(value === FREE, 'mini FAT padding is free');
	}
	const cutoff = u32(0x38);
	let streams = 0;
	for (const slot of slots) {
		if (bytes[slot + 66] !== 2) continue;
		streams++;
		const bytesHeld = size(slot), small = bytesHeld < cutoff;
		if (!bytesHeld) continue;
		const held = small ? chain(miniFat, u32(slot + 116), id => { check(id < minis && !miniOwner[id], 'mini sector owned once'); miniOwner[id] = 1; })
			: chain(fat, u32(slot + 116), id => own(id, 'stream'));
		check(held === Math.ceil(bytesHeld / (small ? 64 : sector)), 'stream length');
	}
	owner.forEach((owned, id) => check(owned === 1 || fat[id] === FREE, `unowned sector ${id} is free`));
	miniOwner.forEach((owned, id) => check(owned === 1 || miniFat[id] === FREE, `unowned mini sector ${id} is free`));
	return { fatSectors: fatCount, difatSectors: difatCount, streams };
}
