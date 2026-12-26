// Excel 5.0/95 file with embedded and linked files, a picture of cells, a consolidation and sort
// settings. The input is made here, so that no path of the author gets into the links. After `npm run build`:
// node test/fixtures/xls/generate-biff5-parts-fixture.mjs
import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createXls } from '../../../dist/index.js';

/** A placeable metafile with one rectangle. Excel 16 does not open its own file when a preview is a bitmap. */
function metafile() {
	const body = [[5, 0, 0x020b, 0, 0], [5, 0, 0x020c, 1000, 2000], [7, 0, 0x041b, 900, 1900, 100, 100], [3, 0, 0]].flat();
	const head = [0xcdd7, 0x9ac6, 0, 0, 0, 2000, 1000, 1440, 0, 0];
	const sum = head.reduce((a, b) => a ^ b, 0);
	return new Uint8Array(Uint16Array.from([...head, sum, 1, 9, 0x300, 9 + body.length, 0, 0, 7, 0, 0, ...body]).buffer);
}

const preview = metafile();
const inner = createXls({ sheets: ['Inner'] });
inner.sheets[0].setCell(0, 0, 'embedded');
const book = createXls({ sheets: ['Objects', 'Total', 'One', 'Two'] });
const [objects, , one, two] = book.sheets;
objects.insertOleObject({ data: inner.serialize(), preview, row: 1, col: 1, width: 80, height: 40, name: 'File' });
objects.insertOleObject({ path: 'C:\\data\\Prices.xls', preview, row: 6, col: 1, width: 80, height: 40, name: 'Link' });
objects.insertOleObject({ path: 'C:\\data\\Notes.docx', preview, row: 11, col: 1, width: 80, height: 40, autoUpdate: true });
objects.insertOleObject({ range: 'One!$A$1:$B$3', preview, row: 16, col: 1, width: 80, height: 40, name: 'Camera' });
[one, two].forEach((sheet, i) =>
	sheet.setCells([
		{ row: 0, col: 1, value: 'Units' },
		{ row: 1, col: 0, value: 'Tea' },
		{ row: 1, col: 1, value: i + 1 },
		{ row: 2, col: 0, value: 'Milk' },
		{ row: 2, col: 1, value: (i + 1) * 10 },
	]),
);
book.defineName('Area', 'Two!$A$1:$B$3');
const folder = mkdtempSync(join(tmpdir(), 'ole2-biff5-'));
try {
	const input = join(folder, 'input.xls');
	writeFileSync(input, book.serialize());
	const script = fileURLToPath(new URL('./generate-biff5-parts-fixture.ps1', import.meta.url));
	const { status } = spawnSync('pwsh', ['-STA', '-NoProfile', '-File', script, '-Source', input], { stdio: 'inherit', timeout: 120_000 });
	if (status !== 0) process.exitCode = 1;
} finally {
	rmSync(folder, { recursive: true, force: true });
}
