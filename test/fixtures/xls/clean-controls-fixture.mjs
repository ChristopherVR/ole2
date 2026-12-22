// Removes the temporary folder of the author from the VBA project of workbook-controls.xls, where Excel
// stores it with the reference to its form controls. Run after generate-parts-fixtures.ps1 and `npm run build`:
// node test/fixtures/xls/clean-controls-fixture.mjs
import { readFileSync, writeFileSync } from 'node:fs';
import { buildCompoundFile, listCompoundFile, readVbaProject, writeVbaProjectNodes } from '../../../dist/index.js';

const file = new URL('./workbook-controls.xls', import.meta.url);
const root = '_VBA_PROJECT_CUR';
const { nodes, options } = listCompoundFile(new Uint8Array(readFileSync(file)));
const project = readVbaProject(new Uint8Array(readFileSync(file)), { storagePath: [root] });
const clean = (value) => (typeof value === 'string' ? value.replace(/[A-Z]:\\Users\\.*?\\MSForms\.exd/i, 'C:\\Temp\\MSForms.exd') : value);
project.references = project.references.map((item) =>
	Object.fromEntries(Object.entries(item).map(([key, value]) => [key, value && typeof value === 'object' && !(value instanceof Uint8Array) ? Object.fromEntries(Object.entries(value).map(([k, v]) => [k, clean(v)])) : clean(value)])),
);
const own = writeVbaProjectNodes(project, { reuseOriginal: false }).map((node) => ({ ...node, path: [root, ...node.path] }));
const kept = nodes.filter(({ path }) => path[0] !== root || path.length === 1);
writeFileSync(file, buildCompoundFile([...kept, ...own], options));
