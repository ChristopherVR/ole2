import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

const root = new URL('../src/', import.meta.url);
/** Modules that load with an entry, types aside. */
function loadedBy(entry: string): Set<string> {
	const seen = new Set<string>(), open = [new URL(entry, root).href];
	for (let file = open.pop(); file; file = open.pop()) {
		if (seen.has(file)) continue;
		seen.add(file);
		const text = readFileSync(new URL(file), 'utf8');
		for (const [, names, path] of text.matchAll(/^(?:import|export)\s+(?!type\s)([^;'"]*?from\s*)?['"](\.[^'"]+)['"]/gm)) {
			const listed = /^\{([^}]*)\}/.exec(names?.trim() ?? '')?.[1]?.split(',').map((name) => name.trim()).filter(Boolean);
			if (!listed?.length || !listed.every((name) => name.startsWith('type '))) open.push(new URL(path!.replace(/\.js$/, '.ts'), file).href);
		}
	}
	return new Set([...seen].map((file) => file.slice(root.href.length)));
}

/** Applications bundle these entries one by one, so what they load is part of their size. */
describe('modules that an entry loads', () => {
	it.each([
		['legacy-ppt-writer.ts', ['xls-document.ts', 'legacy-excel-biff8.ts', 'svg-to-emf.ts', 'chart-picture/emf-canvas.ts', 'ppt/edit/session.ts']],
		['legacy-excel-workbook.ts', ['xls-document.ts', 'legacy-excel-calc-functions.ts', 'legacy-excel-comment-edit.ts', 'legacy-excel-filter-rows.ts', 'legacy-excel-chart-layout.ts', 'legacy-excel-shape-edit.ts']],
		['ole2-open.ts', ['doc-document.ts', 'xls-document.ts', 'ppt-document.ts', 'vsd-document.ts', 'pub-document.ts']],
		['doc-model.ts', ['doc-document.ts', 'xls-document.ts', 'svg-to-emf.ts', 'chart-picture/emf-canvas.ts']],
	])('keeps %s free of code it does not need', (entry, unwanted) => {
		const loaded = loadedBy(entry);
		expect(loaded.size).toBeGreaterThan(5);
		expect(unwanted.filter((file) => loaded.has(file))).toEqual([]);
	});
	it('follows imports', () => {
		expect(loadedBy('ppt-deck.ts')).toContain('xls-document.ts');
	});
});
