// Regression tests for the review of the first VBA codec commit, one block per finding.
import { runInNewContext } from 'node:vm';
import { describe, expect, it } from 'vitest';
import {
	VbaError, compressVbaContainer, decompressVbaContainer, encodeVbaText, decodeVbaText, readVbaProject, removeVbaModule,
	renameVbaModule, writeVbaProject, writeVbaProjectNodes,
} from '../src/index.js';
import { parseOle2 } from '../src/ole2-document.js';
import { parseOle2 as parseCompoundFile } from '../src/ole2-parser-read.js';
import { listCompoundFile } from '../src/ole2-tree-write.js';
import { vbaFixture } from './helpers/vba-fixtures.js';
import { syntheticProject } from './helpers/vba-synthetic.js';

const ascii = (text: string) => [...text].map(char => char.charCodeAt(0));
const moduleStream = (bytes: Uint8Array, name: string) => decompressVbaContainer(parseCompoundFile(bytes).getStreamByPath(['VBA', name])!);
const projectText = (lines: string[]) =>
	`ID="{917DED54-440B-4FD1-A5C1-74ACF261E600}"\r\nModule=Mod0\r\n${lines.join('\r\n')}\r\nName="Synth"\r\nHelpContextID="5"\r\n` +
	'CMG="0705D8E3D8EDDBF1DBF1DBF1DBF1"\r\nDPB="0E0CD1ECDFF4E7F5E7F5E7"\r\nGC="1517CAF1D6F9D7F9D706"\r\n\r\n[Host Extender Info]\r\n\r\n[Workspace]\r\n';

describe('1. compressor work is bounded', () => {
	it('compresses hostile repetitive input quickly and correctly', () => {
		const runs = new Uint8Array(4 << 20).map((_, index) => (index % 512 === 511 ? 0x42 : 0x41));
		let state = 7;
		const twoSymbols = new Uint8Array(1 << 20).map(() => ((state = (state * 48271) % 0x7fffffff) & 1 ? 0x20 : 0x09));
		for (const data of [runs, twoSymbols]) {
			const started = performance.now();
			const compressed = compressVbaContainer(data);
			expect(performance.now() - started).toBeLessThan(5000);
			const restored = decompressVbaContainer(compressed, { maxBytes: data.length });
			// A plain loop: deep equality over megabytes is slower than the code under test.
			expect(restored.length === data.length && restored.every((byte, index) => byte === data[index])).toBe(true);
		}
	}, 30_000);
});

describe('2. only VbaError escapes, for any byte realm', () => {
	it('wraps failures of a live CfbStorage', () => {
		const file = vbaFixture('word-modules.doc');
		let state = 99;
		const random = () => (state = (state * 1103515245 + 12345) >>> 0);
		let reached = 0;
		for (let round = 0; round < 250; round++) {
			const mutated = new Uint8Array(file);
			for (let flips = 1 + (random() % 16); flips > 0; flips--) mutated[random() % mutated.length] = random() & 0xff;
			let storage;
			try {
				storage = parseOle2(mutated, { expect: 'cfb' }).storage(['Macros']);
			} catch {
				continue;
			}
			reached++;
			try {
				readVbaProject(storage);
			} catch (error) {
				expect(error, String(error)).toBeInstanceOf(VbaError);
			}
		}
		expect(reached).toBeGreaterThan(50);
	});

	it('accepts Uint8Array and ArrayBuffer from another realm', () => {
		const bytes = vbaFixture('powerpoint-vbaProject.bin');
		const foreign = runInNewContext('new Uint8Array(n)', { n: bytes.length }) as Uint8Array;
		foreign.set(bytes);
		expect(foreign instanceof Uint8Array).toBe(false);
		expect(readVbaProject(foreign).modules.map(module => module.name)).toEqual(['Module1', 'Counter']);
		expect(readVbaProject(foreign.buffer).modules).toHaveLength(2);
		const container = runInNewContext('Uint8Array.of(1, 3, 176, 2, 97, 69, 0)') as Uint8Array;
		expect(decompressVbaContainer(container)).toHaveLength(73);
		expect(compressVbaContainer(runInNewContext('new Uint8Array(73).fill(97)') as Uint8Array)).toEqual(Uint8Array.of(1, 3, 176, 2, 97, 69, 0));
		expect(() => readVbaProject({} as Uint8Array)).toThrow(VbaError);
	});
});

describe('3. cached source bytes follow the code page', () => {
	it('re-encodes unchanged source when the code page changes', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		project.info.codePage = 65001;
		const reread = readVbaProject(writeVbaProject(project));
		expect(reread.info.codePage).toBe(65001);
		expect(reread.modules[2]!.source).toContain('café €5');
		expect([...moduleStream(writeVbaProject(project), 'Module1')]).toEqual(expect.arrayContaining([0xc3, 0xa9]));
	});
});

describe('4. renames and removals stay consistent', () => {
	it('renames a designer and a standard module everywhere', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		renameVbaModule(project, 'UserForm1', 'MainForm');
		renameVbaModule(project, 'module1', 'Tools');
		const reread = readVbaProject(writeVbaProject(project));
		expect(reread.modules.map(module => [module.name, module.streamName])).toContainEqual(['MainForm', 'MainForm']);
		expect(reread.modules.find(module => module.name === 'Tools')!.source).toMatch(/^Attribute VB_Name = "Tools"\r\n/);
		expect(reread.modules.find(module => module.name === 'MainForm')!.source).toMatch(/^Attribute VB_Name = "MainForm"\r\n/);
		expect(reread.preserved.map(entry => entry.path[0])).toEqual(['MainForm', 'MainForm', 'MainForm', 'MainForm']);
		expect(reread.workspace.map(line => line.split('=')[0])).toEqual(['ThisWorkbook', 'Sheet1', 'Tools', 'Counter', 'MainForm']);
		const frame = reread.preserved.find(entry => entry.path[1] === '\u0003VBFrame')!;
		expect(new TextDecoder().decode(frame.data)).toMatch(/^Begin \{[^}]+\} MainForm\s/m);
		expect(reread.report?.diagnostics).toEqual([]);
	});

	it('removes a designer with its storage, workspace line and package', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		removeVbaModule(project, 'UserForm1');
		const reread = readVbaProject(writeVbaProject(project));
		expect(reread.modules.map(module => module.name)).not.toContain('UserForm1');
		expect(reread.preserved).toEqual([]);
		expect(reread.packages).toEqual([]);
		expect(reread.workspace.some(line => line.startsWith('UserForm1'))).toBe(false);
	});

	it('refuses a stale VB_Name, a designer without storage and a clashing rename', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		project.modules[2]!.name = 'Renamed';
		expect(() => writeVbaProject(project)).toThrow(/VB_Name/);
		project.modules[2]!.name = 'Module1';
		const designer = project.modules.find(module => module.kind === 'designer')!;
		designer.name = 'MainForm';
		designer.source = designer.source.replace('"UserForm1"', '"MainForm"');
		expect(() => writeVbaProject(project)).toThrow(/VBFrame for UserForm1/);
		designer.name = 'UserForm1';
		designer.source = designer.source.replace('"MainForm"', '"UserForm1"');
		project.preserved = [];
		expect(() => writeVbaProject(project)).toThrow(/Designer module UserForm1 has no UserForm1 storage/);
		expect(() => renameVbaModule(project, 'Module1', 'counter')).toThrow(/already exists/);
		expect(() => renameVbaModule(project, 'Missing', 'X')).toThrow(/No module/);
	});
});

describe('5. PROJECT keys cannot reach the prototype', () => {
	it('keeps constructor, __proto__ and bare keys as verbatim lines', () => {
		const lines = ['constructor=x', '__proto__=y', 'toString', 'Foo='];
		const project = readVbaProject(syntheticProject({ projectText: projectText(lines) }));
		expect(project.modules[0]!.kind).toBe('procedural');
		expect(project.extraProperties).toEqual(lines);
		expect(Object.getPrototypeOf(project.info)).toBe(Object.prototype);
		expect(readVbaProject(writeVbaProject(project, { reuseOriginal: false })).extraProperties).toEqual(lines);
	});
});

describe('6. writeVbaProjectNodes reuses an unchanged project', () => {
	it('returns the entries as read, caches included, until an edit', () => {
		const bytes = vbaFixture('excel-vbaProject.bin');
		const project = readVbaProject(bytes);
		const key = (path: readonly string[]) => path.join('/');
		const original = new Map(listCompoundFile(bytes).nodes.filter(node => node.data).map(node => [key(node.path), node.data!]));
		const nodes = writeVbaProjectNodes(project).filter(node => node.data);
		expect(new Map(nodes.map(node => [key(node.path), node.data!]))).toEqual(original);
		project.modules[0]!.docString = 'edited';
		expect(writeVbaProjectNodes(project).find(node => key(node.path) === 'VBA/_VBA_PROJECT')!.data).toEqual(Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, 0, 0));
	});
});

describe('7. module streams are looked up once', () => {
	it('reads 2000 modules quickly', () => {
		const bytes = syntheticProject({ moduleCount: 2000 });
		const started = performance.now();
		expect(readVbaProject(bytes).modules).toHaveLength(2000);
		expect(performance.now() - started).toBeLessThan(3000);
	});
});

describe('8. GB18030 encodes what it decodes', () => {
	it('round-trips two-byte, four-byte and supplementary characters', () => {
		const text = 'Attribute 中文 \u0080 \u{20000}';
		const bytes = encodeVbaText(text, 54936);
		expect(new TextDecoder('gb18030').decode(bytes)).toBe(text);
		expect(decodeVbaText(bytes, 54936)).toBe(text);
		expect([...encodeVbaText('\u0080', 54936)]).toEqual([0x81, 0x30, 0x81, 0x30]);
		expect([...encodeVbaText('\u{20000}', 54936)]).toEqual([0x95, 0x32, 0x82, 0x36]);
	});
});

describe('9. a malformed PROJECTwm is a diagnostic', () => {
	it('reads the project and reports the stream', () => {
		const project = readVbaProject(syntheticProject({ projectWm: [0x41, 0x42] }));
		expect(project.modules).toHaveLength(1);
		expect(project.report?.diagnostics).toEqual([expect.stringMatching(/^PROJECTwm ignored/)]);
	});
});

describe('10. smaller fidelity fixes', () => {
	it('keeps a UTF-8 BOM at the start of source', () => {
		const source = [0xef, 0xbb, 0xbf, ...ascii('Attribute VB_Name = "Mod0"\r\nSub A()\r\nEnd Sub\r\n')];
		const project = readVbaProject(syntheticProject({ codePage: 65001, source }));
		expect(project.modules[0]!.source.startsWith('﻿Attribute')).toBe(true);
		project.modules[0]!.source += "' edited\r\n";
		const written = writeVbaProject(project);
		expect([...moduleStream(written, 'Mod0').subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
		expect(readVbaProject(written).modules[0]!.source.endsWith("' edited\r\n")).toBe(true);
	});

	it('encodes MODULESTREAMNAME strictly', () => {
		const project = readVbaProject(vbaFixture('powerpoint-vbaProject.bin'));
		project.modules[0]!.streamName = 'Modあ';
		expect(() => writeVbaProject(project)).toThrow(/cannot be encoded/);
	});

	it('trims raw-chunk zero padding from module source', () => {
		const project = readVbaProject(syntheticProject({ source: [...ascii('Attribute VB_Name = "Mod0"\r\n'), 0, 0, 0] }));
		expect(project.modules[0]!.source).toBe('Attribute VB_Name = "Mod0"\r\n');
	});

	it.each(['say "hi"', 'one "two"\r\nthree', 'line\nline "end"'])('writes quotes and line breaks in PROJECT as Office does (%j)', (text) => {
		const project = readVbaProject(vbaFixture('powerpoint-vbaProject.bin'));
		project.info.docString = text;
		project.info.helpFile = text;
		const written = writeVbaProject(project);
		const again = readVbaProject(written);
		expect(again.info).toMatchObject({ docString: text, helpFile: text });
		expect(again.extraProperties).toEqual(project.extraProperties);
		expect(again.modules.map((module) => module.name)).toEqual(project.modules.map((module) => module.name));
		const stream = new TextDecoder().decode(parseCompoundFile(written).getStreamByPath(['PROJECT'])!);
		expect(stream).toContain(`\r\nDescription="${text}"\r\n`);
		expect(stream).toContain(`\r\nHelpFile="${text}"\r\n`);
	});

	it('leaves a description that reads as another property out of PROJECT', () => {
		const project = readVbaProject(vbaFixture('powerpoint-vbaProject.bin'));
		project.info.docString = 'text"\r\nModule=Other';
		const written = writeVbaProject(project);
		expect(readVbaProject(written).info.docString).toBe(project.info.docString);
		expect(new TextDecoder().decode(parseCompoundFile(written).getStreamByPath(['PROJECT'])!)).not.toContain('Description=');
	});

	it('writes a structuredClone whose source did not decode cleanly from its original bytes', () => {
		const source = [...ascii('Attribute VB_Name = "Mod0"\r\n\' '), 0x81, 0x0d, 0x0a];
		const project = readVbaProject(syntheticProject({ source }));
		expect(project.modules[0]!.source).toContain('�');
		const clone = structuredClone(project);
		expect([...moduleStream(writeVbaProject(clone), 'Mod0')]).toEqual(source);
		clone.modules[0]!.source += 'x';
		expect(() => writeVbaProject(clone)).toThrow(/cannot be encoded/);
	});
});
