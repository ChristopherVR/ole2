import { describe, expect, it } from 'vitest';
import { buildCompoundFile, buildCompoundFileParts, listCompoundFile, openCompoundFile, parseCompoundFile, type CompoundFile, type CompoundFileNode, type CompoundFileTarget } from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';
import { SparseFile } from './helpers/sparse-file.js';

const payload = (size: number, seed = 3) => Uint8Array.from({ length: size }, (_, i) => ((i * 17 + (i >> 8) * 5 + seed) & 255) || 1);
/** A file in memory that can be written, and its bytes. */
function memory(bytes: Uint8Array, truncate = true) {
	let data = new Uint8Array(bytes);
	const file: CompoundFileTarget = {
		get size() { return data.length; },
		read: async (offset, length) => data.slice(offset, offset + length),
		write: async (offset, part) => {
			if (offset + part.length > data.length) { const grown = new Uint8Array(offset + part.length); grown.set(data); data = grown; }
			data.set(part, offset);
		},
		...(truncate ? { truncate: async (size: number) => { data = data.slice(0, size); } } : {}),
	};
	return { file, get bytes() { return data; } };
}
const contents = (bytes: Uint8Array) => new Map(listCompoundFile(bytes, { strict: true }).nodes.map((node) => [node.path.join('/'), node.data ? Buffer.from(node.data).toString('base64') : 'storage']));
const readAll = async (file: CompoundFile, path: string | string[]) => Buffer.concat(await Array.fromAsync(file.stream(path)!.parts({ partSize: 1000 })));
const sample = (majorVersion: 3 | 4) => buildCompoundFile([
	{ path: ['Small'], data: payload(100) }, { path: ['Large'], data: payload(20_000, 5) }, { path: ['Empty'], data: new Uint8Array() },
	{ path: ['Box'], clsid: payload(16), stateBits: 7, created: new Date(0) }, { path: ['Box', 'Inner'], data: payload(5000, 9) }, { path: ['Box', 'Deep', 'Leaf'], data: payload(300, 11) },
], { majorVersion });
/** Repeatable numbers below `limit`. */
function random(seed: number) {
	let state = seed;
	return (limit: number) => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return (state >> 8) % limit; };
}

describe.each([3, 4] as const)('random access to a version %i file', (version) => {
	it('reads what the reader in memory reads', async () => {
		const bytes = sample(version), expected = parseCompoundFile(bytes);
		for (const input of [bytes, bytes.buffer as ArrayBuffer, new Blob([bytes as Uint8Array<ArrayBuffer>]), memory(bytes).file]) {
			const file = await openCompoundFile(input);
			expect(file).toMatchObject({ size: bytes.length, majorVersion: version, warnings: [], writable: input === undefined || 'write' in input });
			expect(file.entries).toEqual(expected.entries);
			for (const entry of expected.entries) if (entry.type === 2) expect(await readAll(file, entry.path!)).toEqual(Buffer.from(expected.getStreamById(entry.id)!));
			const stream = file.stream('Box/Inner')!;
			expect(await stream.read(4990, 100)).toEqual(payload(5000, 9).slice(4990));
			expect(await stream.read(5001, 5)).toEqual(new Uint8Array());
			await expect(stream.read(-1, 5)).rejects.toThrow(RangeError);
			expect(file.stream('Box')).toBeUndefined();
			expect(file.stream('None')).toBeUndefined();
		}
	});
	it('refuses to edit a source that can only be read', async () => {
		const file = await openCompoundFile(sample(version));
		await expect(file.write('Large', 0, payload(3))).rejects.toThrow('read-only-source');
		await expect(file.delete('Large')).rejects.toThrow('read-only-source');
	});
	it('overwrites inside a stream without moving anything', async () => {
		const bytes = sample(version), target = memory(bytes), file = await openCompoundFile(target.file);
		await file.write('Large', 7000, payload(3000, 77));
		await file.write('Small', 60, payload(20, 78));
		const large = payload(20_000, 5), small = payload(100);
		large.set(payload(3000, 77), 7000);
		small.set(payload(20, 78), 60);
		expect(target.bytes.length).toBe(bytes.length);
		expect(target.bytes.reduce((count, byte, i) => count + (byte === bytes[i] ? 0 : 1), 0)).toBeLessThanOrEqual(3020);
		expect(await readAll(file, 'Large')).toEqual(Buffer.from(large));
		expect(await readAll(file, 'Small')).toEqual(Buffer.from(small));
	});
	it.each([1, 2, 3, 4, 5, 6])('keeps a sound file through many edits, series %i', async (seed) => {
		const next = random(seed), clearReleased = seed % 2 === 0;
		const target = memory(sample(version)), file = await openCompoundFile(target.file, { clearReleased });
		const model = contents(target.bytes);
		const data = (size: number) => payload(size, next(200));
		const sizes = [0, 1, 63, 64, 65, 500, 4000, 4095, 4096, 4097, 9000, 70_000];
		const get = (path: string) => Buffer.from(model.get(path)!, 'base64'), set = (path: string, bytes: Uint8Array) => model.set(path, Buffer.from(bytes).toString('base64'));
		for (let i = 0; i < 60; i++) {
			const streams = [...model].filter(([, value]) => value !== 'storage').map(([path]) => path), storages = ['', ...[...model].filter(([, value]) => value === 'storage').map(([path]) => path)];
			const stream = streams[next(streams.length)]!, storage = storages[next(storages.length)]!, size = sizes[next(sizes.length)]!, within = (path: string) => (storage ? `${storage}/${path}` : path);
			const names = (path: string) => (path ? path.split('/') : []);
			switch (next(8)) {
				case 0: { const bytes = data(size); await file.replace(stream, bytes); set(stream, bytes); break; }
				case 1: {
					const bytes = data(size);
					await file.replace(names(stream), { size, parts: async function* () { for (let at = 0; at < size; at += 777) yield bytes.subarray(at, at + 777); } });
					set(stream, bytes);
					break;
				}
				case 2: { const old = get(stream), bytes = new Uint8Array(size); bytes.set(old.subarray(0, size)); await file.resize(stream, size); set(stream, bytes); break; }
				case 3: {
					const old = get(stream), at = next(old.length + 3000), part = data(Math.max(1, size >> 2)), bytes = new Uint8Array(Math.max(old.length, at + part.length));
					bytes.set(old);
					bytes.set(part, at);
					await file.write(stream, at, part);
					set(stream, bytes);
					break;
				}
				case 4: { const name = within(`New ${i}`), bytes = data(size); await file.createStream(names(name), bytes); set(name, bytes); break; }
				case 5: { const name = within(`Folder ${i}`); await file.createStorage(names(name), { stateBits: i, clsid: payload(16, i) }); model.set(name, 'storage'); break; }
				case 6: {
					const paths = [...model.keys()], path = paths[next(paths.length)]!;
					if (model.size < 6) break;
					await file.delete(path);
					for (const key of paths) if (key === path || key.startsWith(`${path}/`)) model.delete(key);
					break;
				}
				default: {
					const path = [...model.keys()][next(model.size)]!, to = within(`Moved ${i}`);
					if (to.startsWith(`${path}/`)) { await expect(file.move(path, names(to))).rejects.toThrow('move-into-descendant'); break; }
					await file.move(path, names(to));
					for (const [key, value] of [...model]) if (key === path || key.startsWith(`${path}/`)) { model.delete(key); model.set(to + key.slice(path.length), value); }
				}
			}
			auditCfb(target.bytes);
		}
		expect(contents(target.bytes)).toEqual(model);
		for (const [path, value] of model) if (value !== 'storage') expect((await readAll(file, path)).toString('base64')).toBe(value);
		if (clearReleased) {
			const before = target.bytes.slice();
			await file.clearUnused();
			// Everything that was released is zero already, down to the ends of sectors.
			expect(target.bytes).toEqual(before);
		}
		const { nodes, options } = file.nodes();
		const rebuilt = Buffer.concat(await Array.fromAsync(buildCompoundFileParts(nodes, options).partsAsync()));
		expect(contents(rebuilt)).toEqual(model);
	});
	it('keeps the metadata, places and padding that an edit does not concern', async () => {
		const bytes = sample(version), target = memory(bytes), file = await openCompoundFile(target.file);
		const before = file.findEntry('Box')!;
		await file.createStream(['Box', 'Added'], payload(6000), { modified: new Date(1e12) });
		await file.rename('Small', 'Tiny');
		expect(file.findEntry('Box')).toMatchObject({ clsid: before.clsid, stateBits: 7, created: new Date(0) });
		expect(file.findEntry('Box/Added')).toMatchObject({ size: 6000, modified: new Date(1e12) });
		const large = file.findEntry('Large')!;
		expect(large.startSector).toBe(parseCompoundFile(bytes).findEntry('Large')!.startSector);
		await file.setMetadata([], { clsid: payload(16, 50) });
		expect(parseCompoundFile(target.bytes).entries[0]!.clsid).toEqual(payload(16, 50));
		auditCfb(target.bytes);
	});
	it('leaves the file as it was when content fails or an edit is refused', async () => {
		for (const truncate of [true, false]) {
			const bytes = sample(version), target = memory(bytes, truncate), file = await openCompoundFile(target.file);
			const broken = (size: number) => ({ size, parts: async function* () { yield payload(5000); throw new Error('connection lost'); } });
			await expect(file.replace('Large', broken(9000))).rejects.toThrow('connection lost');
			await expect(file.replace('Large', { size: 5001, parts: () => [payload(5000)] })).rejects.toThrow('does not produce the 5001 bytes');
			await expect(file.createStream(['Large'], payload(9))).rejects.toThrow('entry-already-exists');
			await expect(file.createStream(['No', 'Such'], payload(9))).rejects.toThrow('entry-not-found');
			await expect(file.createStream(['a/b'], payload(9))).rejects.toThrow('invalid-entry-name');
			await expect(file.delete([])).rejects.toThrow('root-edit-not-supported');
			await expect(file.write('Large', -1, payload(9))).rejects.toThrow('invalid-stream-bytes');
			expect(Buffer.from(target.bytes.subarray(0, bytes.length)).equals(Buffer.from(bytes))).toBe(true);
			if (truncate) expect(target.bytes.length).toBe(bytes.length);
			expect(await readAll(file, 'Large')).toEqual(Buffer.from(payload(20_000, 5)));
			await file.replace('Large', payload(30_000));
			auditCfb(target.bytes);
			expect(await readAll(file, 'Large')).toEqual(Buffer.from(payload(30_000)));
		}
	});
	it.each([false, true])('has the old or the new content, or says that it was interrupted, when any one write fails (clearReleased %s)', async (clearReleased) => {
		const before = contents(sample(version)), after = new Map(before).set('Large', Buffer.from(payload(30_000)).toString('base64')), seen = { old: 0, stored: 0, interrupted: 0 };
		for (const truncate of [true, false]) for (let failing = 0; ; failing++) {
			const target = memory(sample(version), truncate), { write } = target.file;
			let left = failing;
			const file = await openCompoundFile({ ...target.file, get size() { return target.bytes.length; }, write: async (offset, part) => { if (!left--) throw new Error('disk error'); await write(offset, part); } }, { clearReleased });
			const error = await file.replace('Large', payload(30_000)).then(() => undefined, (reason: Error) => reason);
			if (!error) break;
			expect(error.message).toContain('disk error');
			const probe = await file.createStorage(['Probe']).then(() => 'edited', (reason: Error) => reason.message);
			if (probe !== 'edited') { expect(probe).toContain('interrupted-edit'); seen.interrupted++; continue; }
			const stored = error.message.includes('The edit is stored');
			seen[stored ? 'stored' : 'old']++;
			auditCfb(target.bytes);
			expect(contents(target.bytes)).toEqual(new Map(stored ? after : before).set('Probe', 'storage'));
		}
		expect(seen.old).toBeGreaterThan(0);
		expect(seen.interrupted).toBeGreaterThan(0);
		expect(seen.stored > 0).toBe(clearReleased);
	});
	it('copies streams within a file and between files, and keeps reads and edits in order', async () => {
		const target = memory(sample(version)), file = await openCompoundFile(target.file), other = await openCompoundFile(sample(version === 3 ? 4 : 3));
		await Promise.all([file.createStream(['Copy'], file.stream('Large')!), file.replace('Small', other.stream('Box/Inner')!), file.write('Copy', 0, payload(10, 99))]);
		const copy = payload(20_000, 5);
		copy.set(payload(10, 99));
		expect(await readAll(file, 'Copy')).toEqual(Buffer.from(copy));
		expect(await readAll(file, 'Small')).toEqual(Buffer.from(payload(5000, 9)));
		const stale = file.stream('Copy')!;
		await file.resize('Copy', 10);
		await expect(stale.read()).rejects.toThrow('stale-stream');
		auditCfb(target.bytes);
	});
	it('refuses edits of an irregular file, and still reads it', async () => {
		const bytes = sample(version), size = version === 3 ? 512 : 4096;
		const shared = bytes.slice(), view = new DataView(shared.buffer), file = await openCompoundFile(shared);
		const slot = (name: string) => ((file.findEntry(name)!.id * 128) % size) + (new DataView(shared.buffer).getUint32(0x30, true) + 1 + Math.floor((file.findEntry(name)!.id * 128) / size)) * size;
		view.setUint32(slot('Large') + 116, file.findEntry('Box/Inner')!.startSector, true);
		view.setUint32(slot('Large') + 120, 4999, true);
		const damaged = [shared, new Uint8Array([...bytes, 1, 2, 3])];
		for (const input of damaged) {
			const target = memory(input), open = await openCompoundFile(target.file);
			await expect(open.resize('Small', 5)).rejects.toThrow('irregular-container');
			await expect(open.write('Small', 0, payload(2))).rejects.toThrow('irregular-container');
			expect(await readAll(open, 'Small')).toEqual(Buffer.from(payload(100)));
			expect(target.bytes).toEqual(input);
		}
	});
	it('gives a clear error for damage, without hanging', async () => {
		const bytes = sample(version), next = random(version), results = { ok: 0, refused: 0 };
		for (let i = 0; i < 400; i++) {
			const damaged = bytes.slice(0, next(20) === 0 ? next(bytes.length) : undefined);
			for (let n = 0; n < 1 + next(6); n++) if (damaged.length) damaged[next(next(3) ? Math.min(damaged.length, 700) : damaged.length)] = next(256);
			const target = memory(damaged);
			try {
				const file = await openCompoundFile(target.file), streams = file.entries.filter((entry) => entry.type === 2 && entry.path), before = new Map<number, Uint8Array>();
				for (const entry of streams) { const stream = file.stream(entry.path!); if (stream) before.set(entry.id, await stream.read()); }
				if (!streams.length) continue;
				await file.replace(streams[0]!.path!, payload(5000));
				// An edit that is let through changes no other stream.
				const again = parseCompoundFile(target.bytes);
				for (const [id, data] of before) expect(Buffer.from(again.getStreamById(id)!).equals(Buffer.from(id === streams[0]!.id ? payload(5000) : data))).toBe(true);
				results.ok++;
			} catch (error) {
				expect((error as Error).name).toMatch(/^(Ole2ParseError|UnsupportedOle2EditError)$/);
				results.refused++;
			}
		}
		expect(results.ok).toBeGreaterThan(20);
		expect(results.refused).toBeGreaterThan(50);
	});
});

describe('files above 4 GiB', () => {
	const GIB = 2 ** 30, at = (gib: number) => Math.floor(gib * GIB), ZEROS = new Uint8Array(0x400000);
	const zeros = (size: number) => ({ size, parts: function* () { for (let left = size; left > 0; left -= ZEROS.length) yield ZEROS.subarray(0, Math.min(ZEROS.length, left)); } });
	async function big(nodes: (Omit<CompoundFileNode, 'data'> & { data?: Uint8Array | ReturnType<typeof zeros> })[]) {
		const target = new SparseFile();
		let position = 0;
		for (const part of buildCompoundFileParts(nodes, { majorVersion: 4 }).parts()) { target.write(position, part); position += part.length; }
		Object.assign(target, { largest: 0, readBytes: 0, writtenBytes: 0 });
		return { target, file: await openCompoundFile(target) };
	}
	it('reads and edits a stream of 4.5 GiB in parts', async () => {
		const { target, file } = await big([{ path: ['Huge'], data: zeros(at(4.5)) }, { path: ['Note'], data: payload(200) }, { path: ['Next'], data: payload(9000) }]);
		expect(target.size).toBeGreaterThan(at(4.5));
		const end = payload(100_000, 41);
		await file.write('Huge', at(4.25), end);
		expect(await file.stream('Huge')!.read(at(4.25), 100_000)).toEqual(end);
		await file.replace('Note', payload(12_000, 8));
		await file.createStream(['Added'], payload(3000, 4));
		expect(await file.stream('Next')!.read()).toEqual(payload(9000));
		// Only the list and pages of the FAT are read, never the 4.5 GiB.
		expect(target.readBytes).toBeLessThan(20_000_000);
		expect(target.largest).toBeLessThanOrEqual(0x400000);
		await file.resize('Huge', at(4.4));
		await file.write('Huge', at(4.4), payload(5));
		auditCfb(target.audited);
		expect((await openCompoundFile(target)).findEntry('Huge')!.size).toBe(at(4.4) + 5);
	}, 60_000);
	it('grows past 2 GiB around the range lock and into DIFAT sectors', async () => {
		const { target, file } = await big([{ path: ['Data'], data: zeros(at(1.9)) }, { path: ['Note'], data: payload(200) }]);
		await file.createStream(['More'], zeros(at(0.3)));
		await file.write('Data', at(1.9) + 50, payload(70));
		const result = auditCfb(target.audited);
		expect(result.difatSectors).toBeGreaterThan(0);
		expect(await file.stream('Data')!.read(at(1.9), 120)).toEqual(new Uint8Array([...new Uint8Array(50), ...payload(70)]));
		expect(await file.stream('Note')!.read()).toEqual(payload(200));
	}, 60_000);
	it('does not take a version 3 file past 2 GiB', async () => {
		const target = memory(sample(3)), file = await openCompoundFile(target.file), before = target.bytes.slice();
		await expect(file.createStream(['Huge'], zeros(2 * GIB))).rejects.toThrow('allocation-limit');
		expect(target.bytes).toEqual(before);
	});
});
