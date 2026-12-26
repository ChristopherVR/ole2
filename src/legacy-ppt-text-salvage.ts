/**
 * Read-only, best-effort slide text recovery for damaged MS-PPT files.
 *
 * `readPptSlideTexts` refuses anything it cannot attribute exactly, which is
 * right for edits but leaves a damaged deck with no text at all. This
 * extractor degrades in steps and says which one it used:
 *
 * 1. `active`: the exact `readPptSlideTexts` model.
 * 2. `persist-scan`: the newest UserEditAtom found by scanning the stream
 *    (for a missing or wrong Current User offset) and its persist
 *    directory, tolerating malformed records slide by slide.
 * 3. `record-scan`: every top-level slide container in stream order, the
 *    approach of SheetJS `ppt`/`ppt-to-text`. Incremental saves can leave
 *    superseded slides in the stream, so this may repeat or resurrect text;
 *    `superseded` says which slides a later save replaced, where the persist
 *    directories in the stream still tell.
 *
 * Results are never valid edit targets. Encrypted documents are refused.
 *
 * @module legacy-ppt-text-salvage
 */

import { parseOle2 } from './ole2-parser-read.js';
import { readPptSlideTexts, PptTextError } from './legacy-ppt-text.js';
import { buildPersistDirectory } from './ppt/persist-directory.js';
import { RT, OA, HEADER_TOKEN_ENCRYPTED } from './legacy-ppt-record-types.js';

export type PptSalvageMode = 'active' | 'persist-scan' | 'record-scan';
export interface PptSalvagedText {
	mode: PptSalvageMode;
	/** One array of text blocks per slide; `\r` and vertical-tab breaks become `\n`. */
	slides: string[][];
	/**
	 * Only in `record-scan`, one value per slide: true for a slide that a later save replaced or no
	 * longer lists, false for one of the last save, undefined when no surviving record names it.
	 */
	superseded?: (boolean | undefined)[];
	/** Why stricter modes were skipped, and caveats for the mode used. */
	diagnostics: string[];
}

interface Rec { type: number; ver: number; data: number; end: number }
const MAX_DEPTH = 64;
/** Text blocks one salvage may return across all slides (real decks hold thousands). */
const MAX_SALVAGED_TEXTS = 1_048_576;
/** Newest UserEditAtom candidates one scan walks; each walk follows a chain of up to 10,000 edits. */
const MAX_CANDIDATES = 64;
/** Bytes of records one salvage may visit: a few passes over the stream plus slack for tiny files. */
const scanBudget = (streamLength: number) => ({ remaining: streamLength * 4 + 1_048_576 });
interface ScanBudget { remaining: number }

function recordAt(view: DataView, at: number, end: number): Rec | undefined {
	if (end - at < 8) return undefined;
	const verInst = view.getUint16(at, true);
	const len = view.getUint32(at + 4, true);
	if (len > end - at - 8) return undefined;
	return { type: view.getUint16(at + 2, true), ver: verInst & 0xf, data: at + 8, end: at + 8 + len };
}
/** Sibling records until the first one that does not fit; never throws. */
function records(view: DataView, start: number, end: number): Rec[] {
	const out: Rec[] = [];
	for (let at = start; at < end;) {
		const rec = recordAt(view, at, end);
		if (!rec) break;
		out.push(rec);
		at = rec.end;
	}
	return out;
}
const tidy = (text: string) => text.replace(/\r\n?|\v/g, '\n');
function atomText(view: DataView, rec: Rec): string | undefined {
	let text = '';
	if (rec.type === RT.TextCharsAtom) for (let at = rec.data; at + 1 < rec.end; at += 2) text += String.fromCharCode(view.getUint16(at, true));
	// TextBytesAtom holds low bytes of UTF-16 code units ([MS-PPT] 2.9.43).
	else if (rec.type === RT.TextBytesAtom) for (let at = rec.data; at < rec.end; at++) text += String.fromCharCode(view.getUint8(at));
	else return undefined;
	return tidy(text);
}
function containerText(view: DataView, container: Rec, budget: ScanBudget, depth = 0): string[] {
	if (depth > MAX_DEPTH) return [];
	const out: string[] = [];
	for (const rec of records(view, container.data, container.end)) {
		budget.remaining -= rec.ver === 0xf ? 8 : rec.end - rec.data + 8;
		if (budget.remaining < 0) throw new PptTextError('corrupt', 'Salvaged text exceeds the processing limit');
		const text = atomText(view, rec);
		if (text !== undefined) out.push(text);
		else if (rec.ver === 0xf || rec.type === OA.ClientTextbox) for (const text of containerText(view, rec, budget, depth + 1)) out.push(text);
	}
	return out;
}

function persistScan(view: DataView, currentUserOffset: number | undefined, diagnostics: string[]): string[][] | undefined {
	const candidates = records(view, 0, view.byteLength).filter((rec) => rec.type === RT.UserEditAtom).map((rec) => rec.data - 8);
	if (currentUserOffset !== undefined && !candidates.includes(currentUserOffset)) candidates.push(currentUserOffset);
	candidates.sort((a, b) => a - b);
	const budget = scanBudget(view.byteLength);
	// Every candidate re-walks its chain suffix, so the walks share one work allowance.
	const work = { remaining: Math.max(2_000_000, view.byteLength) };
	const oldest = Math.max(0, candidates.length - MAX_CANDIDATES);
	if (oldest > 0) diagnostics.push(`Only the newest ${MAX_CANDIDATES} of ${candidates.length} UserEditAtoms were tried`);
	for (let i = candidates.length - 1; i >= oldest; i--) {
		let chain;
		try {
			chain = buildPersistDirectory(view, candidates[i]!, { work });
		} catch (error) {
			diagnostics.push(`UserEditAtom at ${candidates[i]}: ${(error as Error).message}`);
			if (work.remaining < 0) {
				diagnostics.push('Persist scan stopped: save history exceeds the processing limit');
				break;
			}
			continue;
		}
		if (chain.currentEdit.encryptSessionPersistIdRef !== undefined) throw new PptTextError('encrypted', 'Encrypted PPT text is unsupported');
		const docOffset = chain.directory.get(chain.currentEdit.docPersistIdRef);
		const doc = docOffset === undefined ? undefined : recordAt(view, docOffset, view.byteLength);
		if (!doc || doc.type !== RT.Document) {
			diagnostics.push(`UserEditAtom at ${candidates[i]}: missing document container`);
			continue;
		}
		const slides: string[][] = [];
		const slideTexts = new Map<number, string[]>();
		let emitted = 0;
		for (const list of records(view, doc.data, doc.end)) {
			if (list.type !== RT.SlideListWithText || (view.getUint16(list.data - 8, true) >> 4) !== 0) continue;
			let current: { persistId: number; texts: string[] } | undefined;
			const flush = () => {
				if (!current) return;
				const offset = chain.directory.get(current.persistId);
				const slide = offset === undefined ? undefined : recordAt(view, offset, view.byteLength);
				if (slide?.type === RT.Slide) {
					// Many persist ids may name one slide record; extract its text once and share the strings.
					let texts = slideTexts.get(offset!);
					if (!texts) slideTexts.set(offset!, (texts = containerText(view, slide, budget)));
					emitted += texts.length;
					if (emitted > MAX_SALVAGED_TEXTS) throw new PptTextError('corrupt', 'Salvaged text exceeds the processing limit');
					for (const text of texts) current.texts.push(text);
				}
				else diagnostics.push(`Slide persist ${current.persistId}: missing slide container; outline text only`);
				slides.push(current.texts);
			};
			for (const rec of records(view, list.data, list.end)) {
				if (rec.type === RT.SlidePersistAtom && rec.end - rec.data >= 4) {
					flush();
					current = { persistId: view.getUint32(rec.data, true), texts: [] };
				} else {
					const text = atomText(view, rec);
					if (text !== undefined && current) current.texts.push(text);
				}
			}
			flush();
		}
		return slides;
	}
	return undefined;
}

/**
 * State of the slides at `offsets`, from the persist directories and slide list
 * that can be found without the save history. Each save lists only what it wrote,
 * so the last directory that names an object says where it is now.
 */
function supersededSlides(view: DataView, top: readonly Rec[], offsets: readonly number[]): (boolean | undefined)[] {
	const latest = new Map<number, number>();
	const named = new Set<number>();
	for (const rec of top) {
		if (rec.type !== RT.PersistDirectoryAtom) continue;
		for (let at = rec.data; at + 4 <= rec.end;) {
			const word = view.getUint32(at, true);
			const count = word >>> 20;
			at += 4;
			if (!count || count * 4 > rec.end - at) break;
			for (let i = 0; i < count; i++, at += 4) {
				const offset = view.getUint32(at, true);
				latest.set((word & 0xfffff) + i, offset);
				named.add(offset);
			}
		}
	}
	const documentAt = latest.get(1);
	const document = documentAt === undefined ? undefined : recordAt(view, documentAt, view.byteLength);
	const lists = document?.type === RT.Document
		? records(view, document.data, document.end).filter((rec) => rec.type === RT.SlideListWithText && (view.getUint16(rec.data - 8, true) >> 4) === 0) : [];
	const listed = new Set<number>();
	for (const list of lists) for (const rec of records(view, list.data, list.end)) if (rec.type === RT.SlidePersistAtom && rec.end - rec.data >= 4) listed.add(view.getUint32(rec.data, true));
	const current = new Set<number>();
	for (const [id, offset] of latest) if (!lists.length || listed.has(id)) current.add(offset);
	return offsets.map((offset) => (named.has(offset) ? !current.has(offset) : undefined));
}

/** Recover as much slide text as the file allows, preferring exact models. */
export function salvagePptText(input: Uint8Array): PptSalvagedText {
	const diagnostics: string[] = [];
	try {
		const model = readPptSlideTexts(input);
		return { mode: 'active', slides: model.slides.map((slide) => slide.texts.map((atom) => tidy(atom.text))), diagnostics };
	} catch (error) {
		if (error instanceof PptTextError && error.code === 'encrypted') throw error;
		diagnostics.push(`active: ${(error as Error).message}`);
	}
	const file = parseOle2(input);
	const stream = file.getStream('PowerPoint Document');
	if (!stream) throw new PptTextError('corrupt', 'Missing PowerPoint Document stream');
	if (file.getStream('EncryptedSummary')) throw new PptTextError('encrypted', 'Encrypted PPT text is unsupported');
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);

	let currentUserOffset: number | undefined;
	try {
		const current = file.getStream('Current User');
		if (current && current.length >= 24) {
			const cv = new DataView(current.buffer, current.byteOffset, current.byteLength);
			if (cv.getUint32(12, true) === HEADER_TOKEN_ENCRYPTED) throw new PptTextError('encrypted', 'Encrypted PPT text is unsupported');
			currentUserOffset = cv.getUint32(16, true);
		}
	} catch (error) {
		if (error instanceof PptTextError) throw error;
		diagnostics.push(`Current User: ${(error as Error).message}`);
	}

	const scanned = persistScan(view, currentUserOffset, diagnostics);
	if (scanned?.length) return { mode: 'persist-scan', slides: scanned, diagnostics };

	const budget = scanBudget(view.byteLength);
	const top = records(view, 0, view.byteLength);
	const found = top.filter((rec) => rec.type === RT.Slide);
	const slides = found.map((rec) => containerText(view, rec, budget));
	const superseded = supersededSlides(view, top, found.map((rec) => rec.data - 8));
	diagnostics.push('record-scan: slides are in stream order and may include superseded saves');
	return { mode: 'record-scan', slides, superseded, diagnostics };
}
