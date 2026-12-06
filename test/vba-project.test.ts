import { describe, expect, it } from 'vitest';
import { parseOle2 as parseCompoundFile } from '../src/ole2-parser-read.js';
import { parseOle2, CfbDocument } from '../src/ole2-document.js';
import { readVbaProject, writeVbaProject, writeVbaProjectNodes, isVbaProjectUnchanged, createVbaModule, VERSION_INDEPENDENT_VBA_PROJECT } from '../src/index.js';
import { decompressVbaContainer } from '../src/vba-compression.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { comparable, vbaFixture } from './helpers/vba-fixtures.js';

const FIXTURES = ['excel-vbaProject.bin', 'word-vbaProject.bin', 'powerpoint-vbaProject.bin', 'visio-vbaProject.bin'];

describe('reading projects saved by Office', () => {
	it('reads the Excel project: documents, standard, class and designer modules', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		expect(project.report?.diagnostics).toEqual([]);
		expect(project.info).toMatchObject({ name: 'VBAProject', codePage: 1252, lcid: 0x409, sysKind: 3, compatVersion: 6 });
		expect(project.modules.map(module => [module.name, module.kind, module.private])).toEqual([
			['ThisWorkbook', 'document', false], ['Sheet1', 'document', false], ['Module1', 'procedural', false],
			['Counter', 'class', true], ['UserForm1', 'designer', true],
		]);
		expect(project.modules[2]!.source).toContain("' Literal code page text: caf\u00e9 \u20ac5\r\n");
		expect(project.modules[0]!.source).toMatch(/^Attribute VB_Name = "ThisWorkbook"\r\nAttribute VB_Base = "0\{00020819-0000-0000-C000-000000000046\}"/);
		expect(project.references.map(reference => [reference.kind, reference.name])).toEqual([['registered', 'stdole'], ['registered', 'Office'], ['control', 'MSForms']]);
		expect(project.packages).toEqual(['{AC9F2F90-E877-11CE-9F68-00AA00574A4F}']);
		expect(project.protection).toMatchObject({ locked: false, passwordProtected: false, visible: true });
		expect(project.report?.hasVbaProjectStream).toBe(true);
		expect(project.preserved.map(entry => entry.path.join('/'))).toEqual(['UserForm1/f', 'UserForm1/o', 'UserForm1/\u0001CompObj', 'UserForm1/\u0003VBFrame']);
		expect(project.preserved.some(entry => /__SRP_/.test(entry.path.join('/')))).toBe(false);
	});

	it('reads the Word project with its Normal project reference', () => {
		const project = readVbaProject(vbaFixture('word-vbaProject.bin'));
		expect(project.info.name).toBe('Project');
		expect(project.info.compatVersion).toBeUndefined();
		expect(project.modules.map(module => module.kind)).toEqual(['document', 'procedural', 'class']);
		expect(project.references[1]).toMatchObject({ kind: 'project', name: 'Normal', libidAbsolute: '*\\CNormal' });
	});

	it('reads the PowerPoint project, which has no document modules', () => {
		const project = readVbaProject(vbaFixture('powerpoint-vbaProject.bin'));
		expect(project.modules.map(module => module.name)).toEqual(['Module1', 'Counter']);
	});

	it('reads the Visio project: ThisDocument on the Visio document base, no PROJECTCOMPATVERSION', () => {
		const project = readVbaProject(vbaFixture('visio-vbaProject.bin'));
		expect(project.info).toMatchObject({ sysKind: 3, lcid: 0x409, codePage: 1252 });
		expect(project.info.compatVersion).toBeUndefined();
		expect(project.references.map(reference => reference.name)).toEqual(['stdole', 'Office']);
		expect(project.modules.map(module => [module.name, module.kind])).toEqual([['ThisDocument', 'document'], ['Module1', 'procedural'], ['Counter', 'class']]);
		expect(project.modules[0]!.source).toContain('Attribute VB_Base = "0{00021A21-0000-0000-C000-000000000046}"');
		expect(project.report?.diagnostics).toEqual([]);
	});

	it('reads legacy storages by path: .xls _VBA_PROJECT_CUR and .doc Macros', () => {
		const xls = readVbaProject(vbaFixture('excel-modules.xls'), { storagePath: ['_VBA_PROJECT_CUR'] });
		const doc = readVbaProject(vbaFixture('word-modules.doc'), { storagePath: ['Macros'] });
		expect(xls.modules.map(module => module.name)).toContain('UserForm1');
		expect(doc.modules.map(module => module.name)).toEqual(['ThisDocument', 'Module1', 'Counter']);
	});

	it('reads a live CfbStorage handle', () => {
		const document = parseOle2(vbaFixture('word-modules.doc'), { expect: 'cfb' });
		const fromStorage = readVbaProject(document.storage(['Macros']));
		const fromBytes = readVbaProject(vbaFixture('word-modules.doc'), { storagePath: ['Macros'] });
		expect(comparable(fromStorage)).toEqual(comparable(fromBytes));
		expect(document).toBeInstanceOf(CfbDocument);
	});
});

describe('writing projects', () => {
	it.each(FIXTURES)('returns the original bytes for an unchanged %s', name => {
		const bytes = vbaFixture(name);
		const project = readVbaProject(bytes);
		expect(isVbaProjectUnchanged(project)).toBe(true);
		expect(writeVbaProject(project)).toEqual(bytes);
		project.modules[0]!.source += "' edit\r\n";
		expect(isVbaProjectUnchanged(project)).toBe(false);
		expect(writeVbaProject(project)).not.toEqual(bytes);
	});

	it.each(FIXTURES)('regenerates %s and reads back the same model', name => {
		const project = readVbaProject(vbaFixture(name));
		const written = writeVbaProject(project, { reuseOriginal: false });
		const reread = readVbaProject(written);
		expect(reread.report?.diagnostics).toEqual([]);
		expect(comparable(reread)).toEqual(comparable(project));
		expect(reread.report?.vbaProjectVersion).toBe(0xffff);
		const file = parseCompoundFile(written);
		expect([...file.getStreamByPath(['VBA', '_VBA_PROJECT'])!]).toEqual([...VERSION_INDEPENDENT_VBA_PROJECT]);
		expect(file.entries.some(entry => /__SRP_/i.test(entry.name))).toBe(false);
		// Module streams carry no performance cache: MODULEOFFSET 0, the stream is the compressed source.
		for (const module of project.modules) {
			expect(new TextDecoder('windows-1252').decode(decompressVbaContainer(file.getStreamByPath(['VBA', module.streamName])!))).toBe(module.source);
		}
	});

	it('round-trips edits: changed source, a new module, a removed module', () => {
		const project = readVbaProject(vbaFixture('excel-vbaProject.bin'));
		project.modules[2]!.source = project.modules[2]!.source.replace('a + b', 'a + b + 1');
		project.modules.splice(3, 1);
		project.modules.push(createVbaModule({ kind: 'procedural', name: 'Extra', code: 'Sub Hello()\nEnd Sub' }));
		const reread = readVbaProject(writeVbaProject(project));
		expect(reread.modules.map(module => module.name)).toEqual(['ThisWorkbook', 'Sheet1', 'Module1', 'UserForm1', 'Extra']);
		expect(reread.modules[2]!.source).toContain('a + b + 1');
		expect(reread.modules[4]!.source).toBe('Attribute VB_Name = "Extra"\r\nSub Hello()\r\nEnd Sub\r\n');
		expect(reread.workspace.some(line => line.startsWith('Counter='))).toBe(false);
		expect(reread.preserved.some(entry => entry.path.join('/') === 'UserForm1/f')).toBe(true);
	});

	it('splices regenerated nodes into a legacy .doc Macros storage', () => {
		const bytes = vbaFixture('word-modules.doc');
		const project = readVbaProject(bytes, { storagePath: ['Macros'] });
		project.modules[1]!.source += "' spliced\r\n";
		const { nodes, options } = listCompoundFile(bytes);
		const outside = nodes.filter(node => node.path[0]!.toUpperCase() !== 'MACROS' || node.path.length === 1);
		const macros = writeVbaProjectNodes(project).map(node => ({ ...node, path: ['Macros', ...node.path] }));
		const rebuilt = buildCompoundFile([...outside, ...macros], options);
		const reread = readVbaProject(rebuilt, { storagePath: ['Macros'] });
		expect(reread.modules[1]!.source.endsWith("' spliced\r\n")).toBe(true);
		expect(parseCompoundFile(rebuilt).getStreamByPath(['WordDocument'])).toEqual(parseCompoundFile(bytes).getStreamByPath(['WordDocument']));
	});

	it('refuses invalid models with typed errors', () => {
		const project = readVbaProject(vbaFixture('powerpoint-vbaProject.bin'));
		project.modules.push({ ...project.modules[0]! });
		expect(() => writeVbaProject(project)).toThrow(/Duplicate module name/);
		project.modules.pop();
		project.modules[0]!.name = 'Bad Name';
		expect(() => writeVbaProject(project)).toThrow(/Invalid module name/);
		project.modules[0]!.name = 'Module1';
		project.modules[0]!.source = 'Attribute VB_Name = "Module1"\r\n\u3042';
		expect(() => writeVbaProject(project)).toThrow(/cannot be encoded/);
		project.modules[0]!.source = 'Attribute VB_Name = "Other"\r\n';
		expect(() => writeVbaProject(project)).toThrow(/VB_Name/);
		project.modules[0]!.source = 'Attribute VB_Name = "Module1"\r\n';
		project.info.name = 'say "hi"';
		expect(() => writeVbaProject(project)).toThrow(/double quotes/);
		project.info.name = 'VBAProject';
		project.projectId = 'not-a-guid';
		expect(() => writeVbaProject(project)).toThrow(/braced GUID/);
	});
});
