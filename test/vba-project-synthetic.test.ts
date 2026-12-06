import { describe, expect, it } from 'vitest';
import { readVbaProject, writeVbaProject, VbaError, createVbaProject, createVbaModule } from '../src/index.js';
import { buildCompoundFile } from '../src/ole2-tree-write.js';
import { comparable, vbaFixture } from './helpers/vba-fixtures.js';
import { SJIS_SOURCE, SJIS_TEXT, syntheticDir, syntheticProject } from './helpers/vba-synthetic.js';

const expectVbaError = (run: () => unknown, code: string) => {
	try {
		run();
		expect.unreachable('expected a VbaError');
	} catch (error) {
		expect(error).toBeInstanceOf(VbaError);
		expect((error as VbaError).code).toBe(code);
	}
};

describe('hand-assembled project', () => {
	it('reads every PROJECTINFORMATION field, a named reference and a cached module', () => {
		const project = readVbaProject(syntheticProject());
		expect(project.info).toEqual({
			sysKind: 1, lcid: 0x411, lcidInvoke: 0x409, codePage: 932, name: 'Synth', docString: 'Doc', helpFile: '',
			helpContext: 5, libFlags: 0, versionMajor: 0x1234, versionMinor: 7, constants: 'DEBUG = 1',
		});
		expect(project.references).toEqual([
			{ kind: 'registered', name: 'stdole', libid: '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation' },
		]);
		expect(comparable(project).modules).toEqual([
			{ name: 'Mod0', streamName: 'Mod0', kind: 'procedural', docString: '', helpContext: 0, readOnly: false, private: false, source: SJIS_TEXT },
		]);
		expect(project.modules[0]!.originalSource).toEqual({ codePage: 932, text: SJIS_TEXT, bytes: Uint8Array.from(SJIS_SOURCE) });
		expect(project.report?.vbaProjectVersion).toBe(0xb5);
		expect(project.preserved.map(entry => entry.path.join('/'))).toEqual(['VBA/Extra']);
		expect(project.report?.diagnostics).toEqual([]);
	});

	it('round-trips through the writer, re-encoding edited Shift_JIS source', () => {
		const project = readVbaProject(syntheticProject());
		const reread = readVbaProject(writeVbaProject(project, { reuseOriginal: false }));
		expect(comparable(reread)).toEqual(comparable(project));
		reread.modules[0]!.source = reread.modules[0]!.source.replace('\u65e5\u672c', '\u6771\u4eac\u30c6\u30b9\u30c8');
		expect(readVbaProject(writeVbaProject(reread)).modules[0]!.source).toContain('\u6771\u4eac\u30c6\u30b9\u30c8');
	});
});

describe('new projects', () => {
	it.each(['excel', 'word', 'powerpoint', 'visio'] as const)('creates, writes and reads back a %s project', host => {
		const project = createVbaProject({ host });
		project.modules.push(createVbaModule({ kind: 'procedural', name: 'Module1', code: 'Public Function Two() As Long\r\n    Two = 2\r\nEnd Function' }));
		const reread = readVbaProject(writeVbaProject(project));
		expect(reread.report?.diagnostics).toEqual([]);
		expect(comparable(reread)).toEqual(comparable(project));
		expect(reread.protection).toMatchObject({ locked: false, passwordProtected: false, visible: true });
	});

	it('gives each host its document modules and standard references', () => {
		expect(createVbaProject({ host: 'excel' }).modules.map(module => module.name)).toEqual(['ThisWorkbook', 'Sheet1']);
		expect(createVbaProject({ host: 'word' }).modules.map(module => module.name)).toEqual(['ThisDocument']);
		expect(createVbaProject({ host: 'powerpoint' }).modules).toEqual([]);
		expect(createVbaProject({ host: 'visio' }).modules.map(module => module.name)).toEqual(['ThisDocument']);
		expect(createVbaProject({ host: 'word' }).references.map(reference => reference.name)).toEqual(['stdole', 'Normal', 'Office']);
		expect(createVbaProject({ host: 'excel', documentModules: ['ThisWorkbook', 'Sheet1', 'Sheet2'] }).modules[2]!.source)
			.toContain('Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"');
		// The document header matches what Excel saved for the same module.
		const saved = readVbaProject(vbaFixture('excel-vbaProject.bin')).modules[1]!.source;
		expect(createVbaProject({ host: 'excel' }).modules[1]!.source).toBe(saved);
	});

	it('matches the project Visio saves for a new drawing', () => {
		const saved = readVbaProject(vbaFixture('visio-vbaProject.bin'));
		const created = createVbaProject({ host: 'visio' });
		const thisDocument = saved.modules[0]!.source;
		expect(created.modules[0]!.source).toBe(thisDocument.slice(0, thisDocument.indexOf('Option Explicit')));
		expect(created.modules[0]!.documentTypeLibVersion).toBe(saved.modules[0]!.documentTypeLibVersion);
		expect(created.references).toEqual(saved.references);
		expect(created.info.compatVersion).toBe(saved.info.compatVersion);
		expect(created.info).toMatchObject({ sysKind: saved.info.sysKind, lcid: saved.info.lcid, codePage: saved.info.codePage });
		expect(created.hostExtenders).toEqual(saved.hostExtenders);
		expect(created.versionCompatible32).toBe(saved.versionCompatible32);
		expect(createVbaProject({ host: 'visio', documentModules: ['ThisDocument'] }).modules[0]!.source).toBe(created.modules[0]!.source);
	});
});

describe('malformed and hostile projects', () => {
	it('rejects input that is not a compound file', () => expectVbaError(() => readVbaProject(new Uint8Array(600)), 'malformed-storage'));
	it('reports a missing dir stream', () => {
		expectVbaError(() => readVbaProject(buildCompoundFile([{ path: ['PROJECT'], data: Uint8Array.of(1) }])), 'missing-stream');
	});
	it('reports a missing legacy storage', () => expectVbaError(() => readVbaProject(syntheticProject(), { storagePath: ['Macros'] }), 'missing-stream'));
	it('rejects a truncated dir stream', () => {
		const dir = syntheticDir();
		expectVbaError(() => readVbaProject(syntheticProject({ dirOverride: dir.slice(0, dir.length - 30) })), 'malformed-dir');
	});
	it('rejects a MODULEOFFSET past the end of the module stream', () => expectVbaError(() => readVbaProject(syntheticProject({ textOffset: 100000 })), 'malformed-dir'));
	it('bounds the module count', () => {
		expectVbaError(() => readVbaProject(syntheticProject({ declaredModules: 60000 })), 'limit-exceeded');
		expectVbaError(() => readVbaProject(syntheticProject({ moduleCount: 3 }), { limits: { maxModules: 2 } }), 'limit-exceeded');
	});
	it('bounds the reference count', () => expectVbaError(() => readVbaProject(syntheticProject({ references: 5 }), { limits: { maxReferences: 4 } }), 'limit-exceeded'));
	it('bounds a single record length', () => {
		const huge = [0x16, 0x00, 0x00, 0x00, 0x10, 0x00]; // REFERENCENAME claiming 1 MiB
		expectVbaError(() => readVbaProject(syntheticProject({ beforeModules: huge })), 'limit-exceeded');
	});
	it('bounds decompressed stream and total sizes', () => {
		expectVbaError(() => readVbaProject(syntheticProject(), { limits: { maxStreamBytes: 64 } }), 'limit-exceeded');
		expectVbaError(() => readVbaProject(syntheticProject(), { limits: { maxTotalBytes: 300 } }), 'limit-exceeded');
	});
	it('stops a dir decompression bomb', () => {
		const bomb = [0x01];
		for (let index = 0; index < 20000; index++) bomb.push(0x03, 0xb0, 0x02, 0x61, 0x45, 0x00);
		const file = buildCompoundFile([{ path: ['VBA', 'dir'], data: Uint8Array.from(bomb) }, { path: ['PROJECT'], data: Uint8Array.of(0x41) }]);
		expectVbaError(() => readVbaProject(file, { limits: { maxStreamBytes: 1 << 20 } }), 'limit-exceeded');
	});
	it('rejects a PROJECT stream without an ID', () => expectVbaError(() => readVbaProject(syntheticProject({ projectText: 'Name="x"\r\n' })), 'malformed-project'));
	it('rejects invalid limits', () => expectVbaError(() => readVbaProject(syntheticProject(), { limits: { maxModules: -1 } }), 'invalid-model'));

	it('only ever throws VbaError for mutated dir streams and containers', () => {
		const dir = syntheticDir({ moduleCount: 2, references: 2 });
		let state = 12345;
		const random = () => (state = (state * 1103515245 + 12345) >>> 0);
		for (let round = 0; round < 400; round++) {
			const mutated = [...dir];
			for (let flips = 1 + (random() % 4); flips > 0; flips--) mutated[random() % mutated.length] = random() & 0xff;
			const cut = round % 5 === 0 ? mutated.slice(0, random() % mutated.length) : mutated;
			try {
				readVbaProject(syntheticProject({ moduleCount: 2, references: 2, dirOverride: cut }));
			} catch (error) {
				expect(error, String(error)).toBeInstanceOf(VbaError);
			}
		}
		const file = vbaFixture('powerpoint-vbaProject.bin');
		for (let round = 0; round < 300; round++) {
			const mutated = new Uint8Array(file);
			for (let flips = 1 + (random() % 8); flips > 0; flips--) mutated[random() % mutated.length] = random() & 0xff;
			try {
				readVbaProject(mutated);
			} catch (error) {
				expect(error, String(error)).toBeInstanceOf(VbaError);
			}
		}
	});
});
