import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildCompoundFile, CfbDocument, clearUnusedSectors, listCompoundFile, parseCompoundFile, parseDoc, readCompoundFileStream, resizeCompoundFileStream, UnsupportedOle2EditError } from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

const payload = (size: number, seed = 3) => Uint8Array.from({ length: size }, (_, i) => ((i * 17 + (i >> 8) * 5 + seed) & 255) || 1);
const SECRET = 'do not leave this behind';
const secret = (size: number) => { const bytes = new Uint8Array(size); for (let at = 0; at + SECRET.length <= size; at += SECRET.length) bytes.set(new TextEncoder().encode(SECRET), at); return bytes; };
const leaks = (bytes: Uint8Array) => Buffer.from(bytes).includes(SECRET.slice(0, 12));
const sample = (majorVersion: 3 | 4) => buildCompoundFile([
	{ path: ['Small'], data: payload(100) }, { path: ['Large'], data: payload(20_000, 5) }, { path: ['Hidden'], data: secret(9000) }, { path: ['Tiny'], data: secret(200) },
	{ path: ['Box'], clsid: payload(16), stateBits: 7 }, { path: ['Box', 'Inner'], data: payload(5000, 9) },
], { majorVersion });
const listed = (bytes: Uint8Array) => listCompoundFile(bytes, { strict: true }).nodes.sort((a, b) => a.path.join().localeCompare(b.path.join()));

describe.each([3, 4] as const)('edits in place of a version %i container', (version) => {
	const edit = (document: CfbDocument) => {
		const inner = document.stream(['Box', 'Inner']);
		document.createStorage(['Box', 'More']);
		document.createStream(['Box', 'More', 'Note'], payload(70, 20));
		document.createStream(['Added'], payload(5000, 21));
		document.rename(['Small'], 'A much longer name');
		document.move(['Box', 'Inner'], ['Box', 'More', 'Moved']);
		document.delete(['Hidden']);
		document.delete(['Tiny']);
		expect(inner.path).toEqual(['Box', 'More', 'Moved']);
		expect(inner.bytes).toEqual(payload(5000, 9));
	};
	it('gives the same entries as a rebuild, and leaves the rest where it is', () => {
		const bytes = sample(version), rebuilt = new CfbDocument(bytes), kept = new CfbDocument(bytes);
		// Something behind the end of a stream that nobody knows about.
		const slack = (parseCompoundFile(bytes).findEntry('Large')!.startSector + 1) * (version === 3 ? 512 : 4096) + 20_050;
		bytes.fill(0x55, slack, slack + 20);
		const marked = new CfbDocument(bytes);
		marked.editOptions = { inPlace: true };
		kept.editOptions = { inPlace: true };
		for (const document of [rebuilt, kept, marked]) edit(document);
		expect(listed(kept.serialize())).toEqual(listed(rebuilt.serialize()));
		for (const document of [kept, marked]) auditCfb(document.serialize());
		const output = marked.serialize();
		expect(output.length).toBeGreaterThan(bytes.length);
		expect(output.subarray(slack, slack + 20)).toEqual(new Uint8Array(20).fill(0x55));
		expect(parseCompoundFile(output).findEntry('Large')!.startSector).toBe(parseCompoundFile(bytes).findEntry('Large')!.startSector);
		expect(leaks(output)).toBe(true);
		marked.clearUnused();
		expect(leaks(marked.serialize())).toBe(false);
		expect(listed(marked.serialize())).toEqual(listed(rebuilt.serialize()));
	});
	it('clears what it releases when asked', () => {
		for (const inPlace of [true, false]) {
			const document = new CfbDocument(sample(version));
			document.editOptions = { inPlace, clearReleased: true };
			document.stream(['Hidden']).bytes = payload(4100);
			document.delete(['Tiny']);
			expect(leaks(document.serialize())).toBe(false);
			auditCfb(document.serialize());
		}
	});
	it.each([[9000, 5000], [9000, 100], [9000, 0], [9000, 20_000], [300, 100], [300, 6000], [300, 0], [300, 3000]])('leaves nothing of %i bytes replaced by %i', (from, to) => {
		const input = buildCompoundFile([{ path: ['Data'], data: secret(from) }, { path: ['Other'], data: payload(90) }, { path: ['Big'], data: payload(9000) }], { majorVersion: version });
		const plain = resizeCompoundFileStream(input, ['Data'], payload(to)), cleared = resizeCompoundFileStream(input, ['Data'], payload(to), { clearReleased: true });
		expect(plain.ok && cleared.ok).toBe(true);
		expect(leaks(plain.bytes)).toBe(true);
		expect(leaks(cleared.bytes)).toBe(false);
		expect(leaks(clearUnusedSectors(plain.bytes))).toBe(false);
		for (const bytes of [plain.bytes, cleared.bytes]) {
			auditCfb(bytes);
			expect(listed(bytes)).toEqual(listed(plain.bytes));
			expect(readCompoundFileStream(bytes, ['Data'])).toEqual(payload(to));
		}
	});
	it('refuses what a rebuild refuses, without a change', () => {
		const document = new CfbDocument(sample(version)), before = document.serialize();
		document.editOptions = { inPlace: true };
		for (const [action, reason] of [
			[() => document.createStream(['Small']), 'entry-already-exists'], [() => document.move(['Box'], ['Box', 'Loop']), 'move-into-descendant'],
			[() => document.delete([]), 'root-edit-not-supported'], [() => document.rename(['Small'], 'a:b'), 'invalid-entry-name'],
		] as const) expect(action).toThrow(new UnsupportedOle2EditError(reason));
		expect(document.serialize()).toEqual(before);
		const irregular = new CfbDocument(new Uint8Array([...sample(version), 1]));
		irregular.editOptions = { inPlace: true };
		expect(() => irregular.delete(['Small'])).toThrow('structural-irregular-container');
		expect(() => irregular.clearUnused()).toThrow('irregular-container');
	});
});

describe('serialize({ clearUnused })', () => {
	it('takes the leftovers of an edited document out of its container', () => {
		let bytes: Uint8Array = new Uint8Array(readFileSync(new URL('./fixtures/ole-word-97.doc', import.meta.url)));
		const compObj = readCompoundFileStream(bytes, ['\x01CompObj'])!;
		for (const content of [secret(9000), compObj]) bytes = resizeCompoundFileStream(bytes, ['\x01CompObj'], content).bytes;
		const document = parseDoc(bytes);
		document.documentProperties.setBuiltIn('title', 'Cleared');
		const plain = document.serialize(), clear = document.serialize({ clearUnused: true });
		expect(leaks(plain)).toBe(true);
		expect(leaks(clear)).toBe(false);
		expect(clear.length).toBe(plain.length);
		expect(listed(clear)).toEqual(listed(plain));
		expect(parseDoc(clear).documentProperties.builtIn).toEqual(document.documentProperties.builtIn);
		expect(document.serialize()).toEqual(plain);
	});
});
