// Builds the vbaProject.bin files the Excel acceptance script loads (run with bun:
// it imports the TypeScript sources). Usage: bun scripts/vba-acceptance-build.mjs <out-dir>
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createVbaModule, createVbaProject, readVbaProject, renameVbaModule, writeVbaProject } from '../src/vba.ts';

const out = process.argv[2];
if (!out) throw new Error('Usage: bun scripts/vba-acceptance-build.mjs <out-dir>');
mkdirSync(out, { recursive: true });
const check = 'Public Function Check() As String\r\n    Check = "caf\u00e9 " & CStr(AddNumbers(2, 3))\r\nEnd Function';

// 1. An Office-saved project, edited and regenerated (version-independent _VBA_PROJECT, no caches).
const edited = readVbaProject(new Uint8Array(readFileSync(new URL('../test/fixtures/vba/excel-vbaProject.bin', import.meta.url))));
const standard = edited.modules.find(module => module.name === 'Module1');
standard.source = standard.source.replace('AddNumbers = a + b', 'AddNumbers = a + b + 100');
edited.modules.push(createVbaModule({ kind: 'procedural', name: 'Accept', code: check }));
// Renaming a designer moves its storage, VB_Name and workspace line together.
renameVbaModule(edited, 'UserForm1', 'MainForm');
writeFileSync(join(out, 'edited-vbaProject.bin'), writeVbaProject(edited));

// 2. A new project from createVbaProject (ThisWorkbook and Sheet1 match the template's code names).
const fresh = createVbaProject({ host: 'excel' });
fresh.modules.push(createVbaModule({ kind: 'procedural', name: 'Module1', code: 'Public Function AddNumbers(ByVal a As Long, ByVal b As Long) As Long\r\n    AddNumbers = a * b\r\nEnd Function' }));
fresh.modules.push(createVbaModule({ kind: 'procedural', name: 'Accept', code: check }));
fresh.modules.push(createVbaModule({ kind: 'class', name: 'Counter', code: 'Private mCount As Long\r\nPublic Sub Increment()\r\n    mCount = mCount + 1\r\nEnd Sub\r\nPublic Property Get Count() As Long\r\n    Count = mCount\r\nEnd Property' }));
fresh.modules[0].source += 'Public Function DocumentAnswer() As Long\r\n    DocumentAnswer = 42\r\nEnd Function\r\n';
writeFileSync(join(out, 'fresh-vbaProject.bin'), writeVbaProject(fresh));
console.log(JSON.stringify({ edited: 'edited-vbaProject.bin', fresh: 'fresh-vbaProject.bin' }));

// 3. New Word, PowerPoint and Visio projects (ThisDocument for Word and Visio).
for (const host of ['word', 'powerpoint', 'visio']) {
	const project = createVbaProject({ host });
	project.modules.push(createVbaModule({ kind: 'procedural', name: 'Module1', code: 'Public Function AddNumbers(ByVal a As Long, ByVal b As Long) As Long\r\n    AddNumbers = a + b + 1\r\nEnd Function' }));
	project.modules.push(createVbaModule({ kind: 'procedural', name: 'Accept', code: check }));
	if (host === 'visio') project.modules[0].source += 'Public Function DocumentAnswer() As Long\r\n    DocumentAnswer = 42\r\nEnd Function\r\n';
	writeFileSync(join(out, `${host}-fresh-vbaProject.bin`), writeVbaProject(project));
}
