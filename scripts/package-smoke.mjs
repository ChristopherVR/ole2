import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { spawnSync } from 'node:child_process';
import assert from 'node:assert/strict';
import { checkBundles } from './bundle-check.mjs';
const directory = await mkdtemp(join(tmpdir(), 'ole2-package-'));
const npm = process.platform === 'win32' ? process.execPath : 'npm';
const npmArgs =
	process.platform === 'win32'
		? [join(dirname(process.execPath), 'node_modules/npm/bin/npm-cli.js')]
		: [];
function run(command, args, cwd = process.cwd(), capture = false) {
	const result = spawnSync(command, args, {
		cwd,
		encoding: 'utf8',
		stdio: capture ? 'pipe' : 'inherit',
	});
	if (result.error) throw result.error;
	if (result.status !== 0)
		throw new Error(`${command} failed (${result.status}): ${result.stderr || ''}`);
	return result.stdout;
}
const packed = JSON.parse(
	run(
		npm,
		[...npmArgs, 'pack', '--ignore-scripts', '--json', '--pack-destination', directory],
		undefined,
		true,
	),
)[0];
assert(packed.files.some((file) => file.path === 'dist/index.js'));
assert(
	!packed.files.some((file) => file.path.includes('docx')),
	'Modern DOCX code must not ship in the legacy package',
);
assert(!packed.files.some((file) => /^(?:src|test|node_modules)\//.test(file.path)));
const tarball = join(directory, packed.filename);
await writeFile(
	join(directory, 'package.json'),
	JSON.stringify({ name: 'ole2-consumer-smoke', private: true, type: 'module' }),
);
run(
	npm,
	[...npmArgs, 'install', '--ignore-scripts', '--no-audit', '--no-fund', tarball],
	directory,
);
const installed = JSON.parse(
	await readFile(join(directory, 'node_modules/@christophervr/ole2/package.json'), 'utf8'),
);
assert.equal(installed.name, '@christophervr/ole2');
await writeFile(join(directory, 'fixture.xls'), await readFile(new URL('../test/fixtures/xls/workbook-features.xls', import.meta.url)));
await writeFile(join(directory, 'fixture-rich-strings.xls'), await readFile(new URL('../test/fixtures/xls/workbook-rich-strings.xls', import.meta.url)));
await writeFile(join(directory, 'fixture-blanks.xls'), await readFile(new URL('../test/fixtures/xls/workbook-blanks.xls', import.meta.url)));
await writeFile(join(directory, 'fixture.doc'), await readFile(new URL('../test/fixtures/doc/main-field.doc', import.meta.url)));
await writeFile(join(directory, 'fixture-size.doc'), await readFile(new URL('../test/fixtures/doc/rich-size-runs.doc', import.meta.url)));
await writeFile(join(directory, 'fixture-alignment.doc'), await readFile(new URL('../test/fixtures/doc/paragraph-alignment.doc', import.meta.url)));
await writeFile(join(directory, 'fixture-underline.doc'), await readFile(new URL('../test/fixtures/doc/underline-runs.doc', import.meta.url)));
await writeFile(join(directory, 'fixture-cell-types.xls'), await readFile(new URL('../test/fixtures/xls/workbook-cell-types.xls', import.meta.url)));
await writeFile(join(directory, 'fixture.ppt'), await readFile(new URL('../test/fixtures/ppt/native-text.ppt', import.meta.url)));
await writeFile(join(directory, 'fixture.vsd'), await readFile(new URL('../test/fixtures/vsd/owned-v11.vsd', import.meta.url)));
await writeFile(join(directory, 'fixture-native.vsd'), await readFile(new URL('../test/fixtures/vsd/native-visio16-v11.vsd', import.meta.url)));
await writeFile(join(directory, 'fixture-literal.vsd'), await readFile(new URL('../test/fixtures/vsd/native-literal-transform.vsd', import.meta.url)));
await writeFile(join(directory, 'fixture-hierarchy.vsd'), await readFile(new URL('../test/fixtures/vsd/native-hierarchy.vsd', import.meta.url)));
await writeFile(join(directory, 'fixture-vbaProject.bin'), await readFile(new URL('../test/fixtures/vba/excel-vbaProject.bin', import.meta.url)));
await writeFile(
	join(directory, 'verify.mjs'),
	`
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { parseDoc, parseXls, parsePpt, parseVsd, parseCompoundFile, Ole2DocumentError } from '@christophervr/ole2';
import { buildCompoundFile, listCompoundFile, repairCompoundFile } from '@christophervr/ole2';
const ticks = 116444736000012345n;
const timed = buildCompoundFile([{path: ['Timed'], data: new Uint8Array([7]), createdFileTime: ticks}], {rootModifiedFileTime: ticks});
const listed = listCompoundFile(timed);
assert.equal(parseCompoundFile(buildCompoundFile(listed.nodes, listed.options)).findEntry('Timed').createdFileTime, ticks);
assert.equal(parseCompoundFile(repairCompoundFile(timed).bytes).findEntry([]).modifiedFileTime, ticks);
import { readVbaProject, writeVbaProject } from '@christophervr/ole2';
import { createVbaProject, createVbaModule, readVbaUserForm, VbaError } from '@christophervr/ole2/vba';
const vbaBytes = new Uint8Array(readFileSync(new URL('./fixture-vbaProject.bin', import.meta.url)));
const vba = readVbaProject(vbaBytes);
assert.equal(readVbaUserForm(vba, 'ThisWorkbook'), undefined);
assert.deepEqual(writeVbaProject(vba), vbaBytes);
vba.modules.push(createVbaModule({ kind: 'procedural', name: 'Smoke', code: 'Sub Smoke(): End Sub' }));
assert(readVbaProject(writeVbaProject(vba)).modules.some(module => module.name === 'Smoke'));
assert.equal(readVbaProject(writeVbaProject(createVbaProject({ host: 'excel' }))).modules.length, 2);
assert.throws(() => readVbaProject(new Uint8Array(600)), VbaError);
const sizedDoc = parseDoc(readFileSync(new URL('./fixture-size.doc', import.meta.url)));
const sizedRun = sizedDoc.paragraphs.flatMap(p => p.runs ?? []).find(r => r.directFontSizePoints === 18);
assert(sizedRun);
sizedRun.directFontSizePoints = 13.5;
assert(parseDoc(sizedDoc.serialize()).paragraphs.flatMap(p => p.runs ?? []).some(r => r.directFontSizePoints === 13.5));
assert.throws(() => { sizedRun.directFontSizePoints = 13.25; });
import { editXlsPreservedStringCell, readXlsWorkbook } from '@christophervr/ole2';
import { editXlsPreservedStringCell as subpathStringEditor } from '@christophervr/ole2/legacy-excel-preserved-string-cell';
import { buildOle2, parseOle2, readCompoundFileStream, replaceCompoundFileStream, resizeCompoundFileStream, readOleXlsGrid, inspectLegacyVisio, inspectLegacyPublisher, writeLegacyOfficeMetadata, editXlsNumericCell, editXlsStringCell, readPptSlideTexts, editPptSlideText, tryWriteOleDocParagraphEdit } from '@christophervr/ole2';
import { buildPptFile } from '@christophervr/ole2/legacy-ppt-writer';
import { readRecord } from '@christophervr/ole2/legacy-ppt-record-stream';
import { readPptSlideTexts as subpathTextReader } from '@christophervr/ole2/legacy-ppt-text';

const bytes = buildOle2(new Map([['Sample', new Uint8Array([1,2,3])]]));
assert.deepEqual([...parseOle2(bytes).getStream('Sample')], [1,2,3]);
const changed = replaceCompoundFileStream(new Uint8Array(bytes), ['Sample'], new Uint8Array([3,2,1]));
assert.deepEqual([...readCompoundFileStream(changed, ['Sample'])], [3,2,1]);
const source = new Uint8Array(buildOle2(new Map([['Target', new Uint8Array(5000)], ['Unknown', new Uint8Array([7,8,9])]])));
const resized = resizeCompoundFileStream(source, ['Target'], new Uint8Array(9000).fill(5));
assert.equal(resized.ok, true);
assert.equal(readCompoundFileStream(resized.bytes, ['Target']).length, 9000);
assert.deepEqual([...readCompoundFileStream(resized.bytes, ['Unknown'])], [7,8,9]);
const mini = resizeCompoundFileStream(source, ['Target'], new Uint8Array([1,2,3]));
assert.equal(mini.ok, true);
assert.deepEqual([...readCompoundFileStream(mini.bytes, ['Target'])], [1,2,3]);
assert.deepEqual([...readCompoundFileStream(mini.bytes, ['Unknown'])], [7,8,9]);
const miniGrowth = resizeCompoundFileStream(mini.bytes, ['Target'], new Uint8Array(4096).fill(4));
assert.equal(miniGrowth.ok, true);
assert.equal(readCompoundFileStream(miniGrowth.bytes, ['Target']).length, 4096);
const large = resizeCompoundFileStream(source, ['Target'], new Uint8Array(8 * 1024 * 1024).fill(6));
assert.equal(large.ok, true);
assert.equal(readCompoundFileStream(large.bytes, ['Target']).length, 8 * 1024 * 1024);
assert.deepEqual([...readCompoundFileStream(large.bytes, ['Unknown'])], [7,8,9]);
const refused = resizeCompoundFileStream(source, ['Missing'], new Uint8Array(9000));
assert.equal(refused.ok, false);
assert.equal(refused.bytes, source);
for (const api of [readOleXlsGrid, inspectLegacyVisio, inspectLegacyPublisher, writeLegacyOfficeMetadata, readRecord, editXlsNumericCell, editXlsStringCell, editPptSlideText, tryWriteOleDocParagraphEdit]) assert.equal(typeof api, 'function');
assert.equal(subpathTextReader, readPptSlideTexts);
assert.equal(subpathStringEditor, editXlsPreservedStringCell);
const workbook = new Uint8Array(readFileSync(new URL('./fixture.xls', import.meta.url)));
const createdWorkbook = parseXls(workbook);
const retainedNumeric = createdWorkbook.sheets[0].cell(2, 5);
const createdNumeric = createdWorkbook.sheets[0].createNumericCell(2, 6, Math.PI, retainedNumeric.xf);
assert.equal(createdNumeric.value, Math.PI);
assert.equal(createdNumeric.xf, retainedNumeric.xf);
createdNumeric.value = 37.125;
assert.equal(parseXls(createdWorkbook.serialize()).sheets[0].cell(2, 6).value, 37.125);
assert.equal(retainedNumeric.value, parseXls(workbook).sheets[0].cell(2, 5).value);
const createdSnapshot = createdWorkbook.serialize(), createdRevision = createdWorkbook.revision;
assert.throws(() => createdWorkbook.sheets[0].createNumericCell(2, 6, 1, retainedNumeric.xf));
assert.deepEqual(createdWorkbook.serialize(), createdSnapshot);
assert.equal(createdWorkbook.revision, createdRevision);
const stringValue = 'Unicode ' + String.fromCodePoint(0x03a9, 0x65e5, 0x1f600);
const stringEdit = editXlsPreservedStringCell(workbook, {row: 1, col: 0, value: stringValue});
assert.equal(stringEdit.status, 'edited');
assert.equal(readXlsWorkbook(stringEdit.bytes).sheets[0].cells.find(cell => cell.row === 1 && cell.col === 0).value, stringValue);
const xlsModel = parseXls(workbook);
xlsModel.sheets[0].cell(1,0).value = stringValue;
assert.equal(parseXls(xlsModel.serialize()).sheets[0].cell(1,0).value, stringValue);
assert.equal(xlsModel.dirty, true);
const blankModel = parseXls(new Uint8Array(readFileSync(new URL('./fixture-blanks.xls', import.meta.url))));
assert.equal(blankModel.sheets[0].cell(0, 0).type, 'blank');
blankModel.sheets[0].cell(0, 0).value = 3.25;
blankModel.sheets[0].cell(0, 1).value = true;
const blankSaved = parseXls(blankModel.serialize());
assert.equal(blankSaved.sheets[0].cell(0, 0).value, 3.25);
assert.equal(blankSaved.sheets[0].cell(0, 1).value, true);
assert.equal(blankSaved.sheets[0].cell(0, 2).type, 'blank');
assert.equal(blankSaved.sheets[1].cell(0, 0).value, 'Later text anchor');
assert.throws(() => parsePpt(workbook), Ole2DocumentError);
const docModel = parseDoc(new Uint8Array(readFileSync(new URL('./fixture.doc', import.meta.url))));
docModel.paragraphs[0].text = 'Model paragraph edit.';
assert.equal(parseDoc(docModel.serialize()).paragraphs[0].text, 'Model paragraph edit.');
const alignedModel = parseDoc(new Uint8Array(readFileSync(new URL('./fixture-alignment.doc', import.meta.url))));
assert.equal(alignedModel.paragraphs[1].directAlignment, 'center');
alignedModel.paragraphs[1].directAlignment = 'justify';
assert.equal(parseDoc(alignedModel.serialize()).paragraphs[1].directAlignment, 'justify');
const underlineModel = parseDoc(new Uint8Array(readFileSync(new URL('./fixture-underline.doc', import.meta.url))));
const underlineSource = underlineModel.serialize();
for (const value of ['double', 'none', 'single']) {
  underlineModel.paragraphs[1].runs[0].directUnderline = value;
  assert.equal(parseDoc(underlineModel.serialize()).paragraphs[1].runs[0].directUnderline, value);
}
assert.deepEqual(underlineModel.serialize(), underlineSource);
for (const col of [1, 2, 3]) for (const value of [37.125, 'Converted Ω 日本']) {
  const scalarModel = parseXls(new Uint8Array(readFileSync(new URL('./fixture-cell-types.xls', import.meta.url))));
  const selected = scalarModel.sheets[0].cell(0, col), xf = selected.xf;
  selected.value = value;
  const reparsed = parseXls(scalarModel.serialize()).sheets[0].cell(0, col);
  assert.equal(reparsed.value, value);
  assert.equal(reparsed.type, typeof value);
  assert.equal(reparsed.xf, xf);
  const saved = scalarModel.serialize(), revision = scalarModel.revision;
  assert.throws(() => { selected.value = undefined; });
  assert.deepEqual(scalarModel.serialize(), saved);
  assert.equal(scalarModel.revision, revision);
}
const fontModel = parsePpt(new Uint8Array(readFileSync(new URL('./fixture.ppt', import.meta.url))));
for (const [slideId, shapeName, before, after] of [[256, 'FixtureTitle', 28, 32], [257, 'FixtureUnicode', 24, 30]]) {
  const text = fontModel.slides.find(slide => slide.slideId === slideId).shapes.find(shape => shape.name === shapeName).texts[0];
  assert.equal(text.runsStatus, 'decoded');
  assert.equal(text.runs[0].directFontSizePoints, before);
  text.runs[0].directFontSizePoints = after;
  assert.equal(text.runs[0].directFontSizePoints, after);
}
const fontSaved = fontModel.serialize();
assert.equal(createHash('sha256').update(fontSaved).digest('hex'), '505d12c3569cba74b5b66a8df93960d1d0c1afdfdc33a598e73d06fcea24cc45');
const fontRevision = fontModel.revision;
assert.throws(() => { fontModel.slides[0].shapes.find(shape => shape.name === 'FixtureTitle').texts[0].runs[0].directFontSizePoints = 1.5; });
assert.deepEqual(fontModel.serialize(), fontSaved);
assert.equal(fontModel.revision, fontRevision);
const pptModel = parsePpt(new Uint8Array(readFileSync(new URL('./fixture.ppt', import.meta.url))));
pptModel.slides[0].texts[0].text = 'Native title updated';
assert.equal(parsePpt(pptModel.serialize()).slides[0].texts[0].text, 'Native title updated');
assert.ok(parseCompoundFile(pptModel.serialize().buffer).getStream('PowerPoint Document'));
assert.equal(pptModel.slides[0].notesStatus, 'present');
const noteBodies = pptModel.slides[0].notes.texts.filter(t => t.role === 'body');
assert.equal(noteBodies.length, 1);
assert.equal(noteBodies[0].text, 'Synthetic notes retained.');
noteBodies[0].text = 'Synthetic notes modified.';
const notesSaved = parsePpt(pptModel.serialize());
assert.equal(notesSaved.slides[0].notes.texts.find(t => t.role === 'body').text, 'Synthetic notes modified.');
assert.equal(notesSaved.slides[0].texts[0].text, 'Native title updated');
const vsdModel = parseVsd(new Uint8Array(readFileSync(new URL('./fixture.vsd', import.meta.url))));
assert.equal(vsdModel.kind, 'vsd');
const shape = vsdModel.pages[0].shapes[0];
assert.equal(shape.text, 'Hello\\n');
shape.text = 'World\\n';
shape.transform = { ...shape.transform, pinX: 6, width: 5 };
const savedVsd = vsdModel.serialize();
assert.equal(parseOle2(savedVsd).kind, 'vsd');
assert.equal(parseVsd(savedVsd).pages[0].shapes[0].text, 'World\\n');
assert.equal(parseVsd(savedVsd).pages[0].shapes[0].transform.pinX, 6);
assert.deepEqual([...vsdModel.getStream('OpaqueUnknown')], [9, 4, 8, 3, 5]);
assert.throws(() => parseVsd(workbook), Ole2DocumentError);
const nativeBytes = new Uint8Array(readFileSync(new URL('./fixture-native.vsd', import.meta.url)));
const nativeVsd = parseVsd(nativeBytes);
const nativeShape = nativeVsd.pages[0].shapes.find(s => s.id === 1);
assert.equal(nativeShape.text, 'Hello\\n\\n');
nativeShape.text = nativeShape.text;
assert.deepEqual(nativeVsd.serialize(), nativeBytes);
assert.equal(nativeVsd.dirty, false);
assert.equal(nativeVsd.revision, 0);
nativeShape.text = 'World\\n\\n';
const nativeSaved = nativeVsd.serialize();
assert.equal(createHash('sha256').update(nativeSaved).digest('hex'), '1d8d6d2c214490d4676adc758e4b1e8a0d383449d2cdb146e9bec47c829050bc');
assert.equal(parseVsd(nativeSaved).pages[0].shapes.find(s => s.id === 1).text, 'World\\n\\n');
assert.equal(nativeSaved.length, nativeBytes.length);
const nativeBeforeStream = readCompoundFileStream(nativeBytes, ['VisioDocument']);
const nativeAfterStream = readCompoundFileStream(nativeSaved, ['VisioDocument']);
assert.equal(nativeAfterStream.length, nativeBeforeStream.length);
assert.deepEqual(nativeAfterStream.subarray(0, 54), nativeBeforeStream.subarray(0, 54));
assert.equal(nativeVsd.dirty, true);
assert.equal(nativeVsd.revision, 1);
const literalBytes = new Uint8Array(readFileSync(new URL('./fixture-literal.vsd', import.meta.url)));
const hierarchyBytes = new Uint8Array(readFileSync(new URL('./fixture-hierarchy.vsd', import.meta.url)));
const hierarchy = parseVsd(hierarchyBytes);
const sections = hierarchy.pages[1].shapes[0].geometrySections;
assert.equal(sections[0].noShow, true);
assert.equal(sections[0].rows.length, 5);
assert.ok(Object.isFrozen(sections[0].rows[0]));
assert.deepEqual(hierarchy.pages.map(page => page.id), [0, 4]);
assert.deepEqual(hierarchy.pages[0].topLevelShapeIds, [2, 1, 5, 6]);
assert.deepEqual(hierarchy.pages[1].topLevelShapeIds, [1, 2, 3]);
assert.deepEqual(hierarchy.pages[0].shapes.map(shape => shape.id), [1, 2, 3, 4, 5, 6]);
assert.deepEqual(hierarchy.pages[0].shapes.find(shape => shape.id === 5).childShapeIds, [3, 4]);
assert.ok(Object.isFrozen(hierarchy.pages[0].topLevelShapeIds));
assert.deepEqual(hierarchy.serialize(), hierarchyBytes);
assert.equal(hierarchy.dirty, false);
const literalVsd = parseVsd(literalBytes), literalShape = literalVsd.pages[0].shapes.find(s => s.id === 1);
literalShape.text = 'Jello\\n\\n';
const literalSaved = literalVsd.serialize();
assert.equal(createHash('sha256').update(literalSaved).digest('hex'), '7cbe62c046c62662dda6edb17dc56828b3eb575060ff9868952b083dce52c832');
assert.equal(parseVsd(literalSaved).pages[0].shapes.find(s => s.id === 1).text, 'Jello\\n\\n');
assert.equal(literalSaved.length, literalBytes.length);
assert.equal(literalVsd.revision, 1);
assert.throws(() => { literalShape.text = 'No terminator'; });
assert.deepEqual(literalVsd.serialize(), literalSaved);
assert.equal(literalVsd.revision, 1);
assert.throws(() => { nativeShape.text = 'No terminator'; });
assert.deepEqual(nativeVsd.serialize(), nativeSaved);
assert.equal(nativeVsd.revision, 1);
nativeShape.text = 'A longer text\\n\\n';
nativeShape.setLine({ weight: 0.05 });
const nativeLonger = parseVsd(nativeVsd.serialize()).pages[0].shapes.find(s => s.id === 1);
assert.equal(nativeLonger.text, 'A longer text\\n\\n');
assert.equal(nativeLonger.line.weight, 0.05);
const invalid = new Uint8Array([1, 2, 3]);
assert.equal(editXlsNumericCell(invalid, { row: 0, col: 0, value: 1 }).bytes, invalid);
const ppt = await buildPptFile({ widthEmu: 9144000, heightEmu: 5143500, slides: [{ shapes: [] }], pictures: [] });
assert.ok(parseOle2(ppt.buffer).getStream('PowerPoint Document')?.length > 0);
assert.equal(readPptSlideTexts(ppt).slides.length, 1);
import { CfbStorage, CfbStream } from '@christophervr/ole2';
import { CfbStorage as subpathStorage } from '@christophervr/ole2/ole2-document';
assert.equal(CfbStorage, subpathStorage);
const structure = parseOle2(new Uint8Array(readFileSync(new URL('./fixture.xls', import.meta.url))), {expect: 'cfb'});
const workbookBefore = structure.getStream('Workbook');
const attachments = structure.root.createStorage('Attachments');
assert(attachments instanceof CfbStorage);
const attachment = attachments.createStream('Note', new Uint8Array([1, 2, 3]));
assert(attachment instanceof CfbStream);
attachments.rename('Renamed');
attachment.move([], 'Moved');
assert.deepEqual(attachment.path, ['Moved']);
attachments.delete();
assert.deepEqual(structure.getStream('Workbook'), workbookBefore);
assert.deepEqual(parseOle2(structure.serialize(), {expect: 'cfb'}).stream(['Moved']).bytes, new Uint8Array([1, 2, 3]));
attachment.delete();
assert.throws(() => attachment.bytes);
const v4Structure = parseOle2(buildCompoundFile(listed.nodes, {...listed.options, majorVersion: 4}), {expect: 'cfb'});
const v4Storage = v4Structure.root.createStorage('V4Attachments');
const v4Stream = v4Storage.createStream('Payload', new Uint8Array([5, 6]));
v4Storage.rename('V4Renamed'); v4Stream.move([], 'V4Moved'); v4Storage.delete();
assert.deepEqual(v4Stream.bytes, new Uint8Array([5, 6]));
const v4Saved = v4Structure.serialize();
assert.equal(new DataView(v4Saved.buffer).getUint16(0x1a, true), 4);
assert.equal(new DataView(v4Saved.buffer).getUint16(0x1e, true), 12);
assert.equal(listCompoundFile(v4Saved).options.majorVersion, 4);
assert.deepEqual(parseCompoundFile(v4Saved, {strict: true}).warnings, []);
v4Stream.delete();
console.log('Packed legacy OLE2 package works in an independent npm consumer.');
import { editXlsStringScalarCell } from '@christophervr/ole2';
import { editXlsStringScalarCell as subpathStringScalar } from '@christophervr/ole2/legacy-excel-string-scalar-conversion';
assert.equal(editXlsStringScalarCell, subpathStringScalar);
for (const value of [37.125, true, {error: '#N/A'}]) {
  const source = new Uint8Array(readFileSync(new URL('./fixture-rich-strings.xls', import.meta.url)));
  const model = parseXls(source);
  model.sheets[0].cell(0, 0).value = value;
  assert.deepEqual(parseXls(model.serialize()).sheets[0].cell(0, 0).value, value);
  assert.equal(model.sheets[0].cell(0, 1).value, 'Shared plain text');
  const result = editXlsStringScalarCell(source, {row: 0, col: 0, value});
  assert.equal(result.status, 'edited');
  assert.deepEqual(parseXls(result.bytes).sheets[0].cell(0, 0).value, value);
}
import { createXlsCell } from '@christophervr/ole2';
import { createXlsCell as subpathCreateCell } from '@christophervr/ole2/legacy-excel-create-cell';
assert.equal(createXlsCell, subpathCreateCell);
for (const value of ['Created Ω 日本', true, {error: '#N/A'}]) {
  const source = new Uint8Array(readFileSync(new URL('./fixture.xls', import.meta.url)));
  const model = parseXls(source);
  const cell = model.sheets[0].createCell(2, 6, value, 15);
  assert.deepEqual(cell.value, value);
  assert.equal(model.revision, 1);
  assert.deepEqual(parseXls(model.serialize()).sheets[0].cell(2, 6).value, value);
  const result = createXlsCell(source, {row: 2, col: 6, value, xf: 15});
  assert.equal(result.status, 'edited');
  assert.deepEqual(parseXls(result.bytes).sheets[0].cell(2, 6).value, value);
}
`,
);
run(process.execPath, [join(directory, 'verify.mjs')], directory);
// Compile an independent consumer constructing the original public interfaces.
// Newly parsed metadata must remain additive for existing TypeScript callers.
await writeFile(join(directory, 'verify-types.ts'), `
import { readDocFib, readFcLcbAt, type DocFib, type DocCfbUnwrap } from '@christophervr/ole2';
import { parseOle2, parseDoc, parseXls, parsePpt, parseVsd, type Ole2File, type PptDocument, type VsdDocument, type DocParagraph } from '@christophervr/ole2';
import { type VsdGeometrySection, type PptTextReadLimits, readPptSlideTexts, buildCompoundFile } from '@christophervr/ole2';
import { type VsdEllipseGeometry, createXlsNumericCell } from '@christophervr/ole2';
import { type CfbEntry, type CfbStorage, type CfbStream } from '@christophervr/ole2';
import { createXlsCell, type XlsCreatableCellValue } from '@christophervr/ole2';
import { editXlsStringScalarCell, type XlsStringScalarEdit } from '@christophervr/ole2';
const stringConversion: XlsStringScalarEdit = {row: 0, col: 0, value: {error: '#N/A'}};
editXlsStringScalarCell(new Uint8Array(), stringConversion);
// @ts-expect-error String-to-string writes use the existing string editor.
editXlsStringScalarCell(new Uint8Array(), {row: 0, col: 0, value: 'text'});
// @ts-expect-error Null clearing is unsupported.
editXlsStringScalarCell(new Uint8Array(), {row: 0, col: 0, value: null});
const scalarValue: XlsCreatableCellValue = {error: '#N/A'};
parseXls(new Uint8Array()).sheets[0]!.createCell(2, 6, scalarValue, 15);
createXlsCell(new Uint8Array(), {row: 2, col: 6, value: true, xf: 15});
// @ts-expect-error Blank creation is unsupported.
parseXls(new Uint8Array()).sheets[0]!.createCell(2, 6, null, 15);
// @ts-expect-error Creation requires an explicit existing cell XF.
parseXls(new Uint8Array()).sheets[0]!.createCell(2, 6, 'text');
// @ts-expect-error Excel error values use defined error codes.
createXlsCell(new Uint8Array(), {row: 2, col: 6, value: {error: '#INVALID!'}, xf: 15});
const rootStorage: CfbStorage = parseOle2(new Uint8Array(), {expect: 'cfb'}).root;
const childStorage: CfbStorage = rootStorage.createStorage('Child');
const childStream: CfbStream = childStorage.createStream('Data', new Uint8Array([1]));
buildCompoundFile([], {majorVersion: 4});
// @ts-expect-error Only supported CFB major versions can be selected.
buildCompoundFile([], {majorVersion: 5});
childStream.rename('NewName'); childStream.move([]); childStream.delete();
for (const entry of rootStorage.children) {
  const typedEntry: CfbEntry = entry;
  if (typedEntry.kind === 'stream') { const data: Uint8Array = typedEntry.bytes; void data; }
  else { const children: readonly CfbEntry[] = typedEntry.children; void children; }
}
// @ts-expect-error Storage navigation takes a single child name.
rootStorage.storage(['Child']);
// @ts-expect-error Paths are immutable snapshots.
childStorage.path.push('Other');
// @ts-expect-error Storage children cannot be directly replaced.
rootStorage.children = [];
const input = new Uint8Array();
const model = parseOle2(input);
const compatible: Ole2File = model;
if (model.kind === 'doc') model.paragraphs[0]!.text = 'paragraph';
if (model.kind === 'xls') model.sheets[0]!.cell(0,0).value = 'cell';
if (model.kind === 'ppt') model.slides[0]!.texts[0]!.text = 'fixed';
if (model.kind === 'vsd') model.pages[0]!.shapes[0]!.text = 'fixed';
const checkedVsd: VsdDocument = parseOle2<'vsd'>(input, {expect: 'vsd'});
const order: readonly number[] | undefined = checkedVsd.pages[0]!.topLevelShapeIds;
const children: readonly number[] | undefined = checkedVsd.pages[0]!.shapes[0]!.childShapeIds;
const section: VsdGeometrySection = checkedVsd.pages[0]!.shapes[0]!.geometrySections[0]!;
// @ts-expect-error Stored geometry rows are inspection-only.
section.rows.push({kind: 'moveTo', id: 0, x: 0, y: 0});
// @ts-expect-error Stored geometry visibility is inspection-only.
section.noShow = false;
const limits: PptTextReadLimits = {maxRecords: 100, maxTextBytes: 1024, maxSlides: 2};
readPptSlideTexts(input, limits);
buildCompoundFile([{path: ['Exact'], createdFileTime: 1n}], {rootModifiedFileTime: 1n});
const createdCell = parseXls(input).sheets[0]!.createNumericCell(2, 6, Math.PI, 15);
createdCell.value = 37.125;
// @ts-expect-error Numeric creation requires a finite number value, not a string.
parseXls(input).sheets[0]!.createNumericCell(2, 6, 'value', 15);
// @ts-expect-error Explicit creation requires a caller-selected existing cell style.
parseXls(input).sheets[0]!.createNumericCell(2, 6, Math.PI);
createXlsNumericCell(input, {row: 2, col: 6, value: Math.PI, xf: 15});
const ellipse: VsdEllipseGeometry = {kind: 'ellipse', id: 1, centerX: 0, centerY: 0, leftX: -1, leftY: 0, topX: 0, topY: 1};
// @ts-expect-error Stored ellipse operands remain readonly.
ellipse.centerX = 1;
// @ts-expect-error Validated order metadata is readonly.
checkedVsd.pages[0]!.topLevelShapeIds = [1];
void order; void children;
// @ts-expect-error Checked VSD parsing requires its runtime expectation.
parseOle2<'vsd'>(input);
// @ts-expect-error VSD expectations cannot be substituted for another generic.
parseOle2<'vsd'>(input, {expect: 'ppt'});
// @ts-expect-error VSD page structure is fixed.
parseVsd(input).pages.push({id: 1, shapes: []});
const checked: PptDocument = parseOle2<'ppt'>(input, {expect: 'ppt'});
const inferred: PptDocument = parseOle2(input, {expect: 'ppt'});
// @ts-expect-error A generic format requires a runtime expectation.
parseOle2<'ppt'>(input);
// @ts-expect-error The explicit generic and runtime expectation must agree.
parseOle2<'ppt'>(input, {expect: 'xls'});
// @ts-expect-error Document classes cannot be used as erased cast generics.
parseOle2<PptDocument>(input, {expect: 'ppt'});
// @ts-expect-error Paragraph insertion is not supported by this model.
parseDoc(input).paragraphs.push({index: 0, text: 'new'});
// @ts-expect-error Model kind is immutable.
parseXls(input).kind = 'doc';
void compatible; void checked; void inferred; void parsePpt;
void checkedVsd;
const sizeHandle = parseDoc(input).paragraphs[0]?.runs?.[0];
if (sizeHandle) sizeHandle.directFontSizePoints = 13.5;
parseDoc(input).paragraphs[0]!.directAlignment = 'justify';
parseDoc(input).paragraphs[0]!.runs[0]!.directUnderline = 'double';
// @ts-expect-error Only the bounded stored underline values are writable.
parseDoc(input).paragraphs[0]!.runs[0]!.directUnderline = 'wavy';
parseXls(input).sheets[0]!.cell(0, 1).value = 37.125;
parseXls(input).sheets[0]!.cell(0, 2).value = 'Converted Ω 日本';
const originalParagraph: DocParagraph = { index: 0, text: 'Caller-created paragraph' };
void originalParagraph;
// @ts-expect-error Alignment names describe logical direction, not physical left/right.
parseDoc(input).paragraphs[0]!.directAlignment = 'left';
const parsedNotes = parsePpt(input).slides[0]!.notes;
const pptRun = parsePpt(input).slides[0]!.texts[0]!.runs[0]!;
pptRun.directFontSizePoints = 32;
const runText: string = pptRun.text;
// @ts-expect-error Character run spans are immutable.
pptRun.start = 1;
// @ts-expect-error Run insertion is unsupported.
parsePpt(input).slides[0]!.texts[0]!.runs.push(pptRun);
void runText;
if (parsedNotes) parsedNotes.texts[0]!.text = 'same-length notes';
// @ts-expect-error Notes ownership cannot be replaced by a caller.
parsePpt(input).slides[0]!.notes = undefined;
const fib: DocFib = {
  flags1Offset: 10, flags1: 0, tableStreamName: '1Table', cbMacOffset: 64,
  cbMac: 4096, ccpTextOffset: 76, ccpText: 0, plcfbteChpx: { fc: 0, lcb: 0 },
  plcfbtePapx: { fc: 0, lcb: 0 }, sed: { fc: 0, lcb: 0 }, clx: { fc: 0, lcb: 0 },
  fibRgFcLcbOffset: 154,
};
const container: DocCfbUnwrap = { wordDocBytes: new Uint8Array(), tableStreamName: '1Table',
  tableBytes: new Uint8Array(), rewrap: bytes => bytes };
const parsedVersion: number = readDocFib(container.wordDocBytes).nFib;
readFcLcbAt(container.wordDocBytes, fib, 0);
void parsedVersion;
`);
run(process.execPath, [join(process.cwd(), 'node_modules/typescript/bin/tsc'),
  '--noEmit', '--strict', '--target', 'ES2022', '--module', 'NodeNext',
  '--moduleResolution', 'NodeNext', join(directory, 'verify-types.ts')], directory);
const fixture = (name) => new URL(`../test/fixtures/${name}`, import.meta.url);
await checkBundles(directory, { workbook: fixture('xls/workbook-features.xls'), drawing: fixture('vsd/native-formulas.vsd') });
console.log(`Verified ${packed.filename}; isolated consumer: ${directory}`);
