/**
 * Bundles the installed package as applications do. Checks that leaving out unused modules
 * (`sideEffects: false`) changes no result, and that single imports stay small.
 */
import assert from 'node:assert/strict';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { build } from 'esbuild';

/** Most KiB, minified, that an application gets with one import. */
const LIMITS = [
	["export * from '@christophervr/ole2/doc-model'", 200],
	["export { readXlsWorkbook } from '@christophervr/ole2/legacy-excel-workbook'", 325],
	["export * from '@christophervr/ole2/legacy-ppt-writer'", 60],
	["export * from '@christophervr/ole2/ole2-parser-read'", 15],
	["export { readVbaProject, writeVbaProject, createVbaProject } from '@christophervr/ole2/vba'", 80],
	["export { buildCompoundFile, listCompoundFile } from '@christophervr/ole2'", 30],
	["export { parseVsd } from '@christophervr/ole2'", 900],
];

/** What an application would see: every worksheet function, and the results and names of two files. */
const APPLICATION = `
import { parseVsd, parseXls } from '@christophervr/ole2';
import { XLS_CALC_FUNCTIONS } from '@christophervr/ole2/legacy-excel-calc-functions';
import { vsdFunctionByNumber } from '@christophervr/ole2/vsd-formula-names';
export function run(workbook, drawing) {
  const visio = parseVsd(drawing);
  const [shape] = visio.pages[0].shapes;
  shape.setFormula('Width', 'ABS(-2)+SIN(1)');
  const document = parseXls(workbook);
  const result = document.recalculate();
  return JSON.stringify({
    functions: [...XLS_CALC_FUNCTIONS.keys()].sort(), result, sheets: document.sheets.map((sheet) => sheet.cells),
    names: Array.from({ length: 256 }, (_, i) => vsdFunctionByNumber(i)?.name), drawing: [...visio.serialize()],
  });
}`;

const bundle = async (directory, contents, minify = true) => {
	const { outputFiles } = await build({
		stdin: { contents, resolveDir: directory }, bundle: true, minify, format: 'esm', platform: 'neutral', write: false, logLevel: 'error',
	});
	return outputFiles[0].contents;
};

export async function checkBundles(directory, { workbook, drawing }) {
	for (const [source, limit] of LIMITS) {
		const size = Math.ceil((await bundle(directory, source)).length / 1024);
		assert(size <= limit, `${source} bundles to ${size} KiB, more than ${limit}`);
	}
	const files = [new Uint8Array(await readFile(workbook)), new Uint8Array(await readFile(drawing))];
	const load = async (name, contents) => {
		await writeFile(join(directory, name), contents);
		return (await import(pathToFileURL(join(directory, name)).href)).run(...files);
	};
	assert.equal(await load('bundled.mjs', await bundle(directory, APPLICATION)), await load('plain.mjs', APPLICATION), 'Bundling changes results');
}
