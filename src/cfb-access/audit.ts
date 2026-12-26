/**
 * Checks before the first edit that every sector has one owner. An edit frees
 * and appends sectors, so a file whose tables contradict each other would lose
 * content that a reader can still reach.
 *
 * @module cfb-access/audit
 */
import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import { DIFSECT, ENDOFCHAIN, ENTRY_TYPE_ROOT, ENTRY_TYPE_STREAM, FATSECT, MAXREGSECT, Ole2ParseError } from '../ole2-parser-types.js';
import { isMini, MINI_SECTOR, type Container } from './container.js';
import type { Step } from './io.js';
import { Runs, SectorSet, type SectorTable } from './tables.js';

const irregular = (what: string): never => { throw new UnsupportedOle2EditError(`irregular-container: ${what}`); };

export function* auditContainer(file: Container): Step<void> {
	if (file.audited) return;
	const { fat, sectorSize, sectorCount } = file;
	const warning = file.warnings.find(({ code }) => code !== 'size-high-bits');
	if (warning) irregular(warning.message);
	const view = new DataView(file.header.buffer);
	if (file.cutoff !== 0 && file.cutoff !== 4096) irregular(`mini stream limit of ${file.cutoff} bytes`);
	if (sectorCount > file.fatIds.length * (sectorSize / 4)) irregular('the FAT does not cover the file');
	if (file.fatIds.length > 109 + file.difatIds.length * (sectorSize / 4 - 1)) irregular('unlisted FAT sectors');
	if (file.majorVersion === 4 && view.getUint32(0x28, true) !== file.directoryRuns.length) irregular('directory sector count');
	const used = new SectorSet(), minis = new SectorSet();
	const claim = (runs: Runs, set: SectorSet, what: string): void => {
		for (const [start, count] of runs) for (let i = 0; i < count; i++) if (!set.add(start + i)) irregular(`${what} shares sector ${start + i}`);
	};
	for (const [ids, mark, what] of [[file.fatIds, FATSECT, 'FAT'], [file.difatIds, DIFSECT, 'DIFAT']] as const) {
		for (const id of ids) if ((yield* fat.get(id)) !== mark) irregular(`${what} sector ${id} is not marked`);
		claim(ids.reduce((runs, id) => runs.add(id), new Runs()), used, `the ${what}`);
	}
	claim(file.directoryRuns, used, 'the directory');
	claim(file.miniFatRuns, used, 'the mini FAT');
	const chain = function* (table: SectorTable, start: number, needed: number, limit: number, what: string): Step<Runs> {
		try {
			const { runs, end } = yield* table.follow(start, limit, needed);
			if (runs.length !== needed || end !== ENDOFCHAIN) irregular(`${what} has another length than its sectors`);
			return runs;
		} catch (error) {
			if (error instanceof Ole2ParseError) return irregular(`${what}: ${error.message}`);
			throw error;
		}
	};
	for (const entry of file.entries) {
		if (entry.type !== ENTRY_TYPE_STREAM && entry.type !== ENTRY_TYPE_ROOT) continue;
		const name = entry.path?.join('/') || 'the mini stream';
		if (!entry.size) {
			if (entry.type === ENTRY_TYPE_ROOT && entry.startSector <= MAXREGSECT && file.rootRuns.length) irregular('the mini stream has sectors but no size');
			continue;
		}
		const mini = isMini(file, entry), unit = mini ? MINI_SECTOR : sectorSize, needed = Math.ceil(entry.size / unit);
		claim(yield* chain(mini ? file.miniFat : fat, entry.startSector, needed, mini ? file.miniFat.size : sectorCount, name), mini ? minis : used, name);
	}
	file.audited = true;
}
