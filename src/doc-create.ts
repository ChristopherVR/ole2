/**
 * A new, empty Word 97-2003 document: the smallest set of structures Word
 * opens without repair, ready to be filled with {@link DocDocument}
 * ([MS-DOC] 2.5 FIB, 2.7 DOP, 2.8.25 PlcfSed, 2.9.38 Clx, 2.9.271 STSH).
 *
 * @module doc-create
 */
import { DocDocument } from './doc-document.js';
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import { buildFkpPages, papxBlob } from './doc-edit-fkp.js';
import { fontEntry, isFontName } from './doc-edit-fonts.js';
import { characterEdits, integer, paragraphEdits } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { concatBytes, editGrpprl, prl, prl16 } from './doc-edit-prl.js';
import { buildStd } from './doc-edit-styles.js';
import { createOlePropertySetStream } from './ole-property-sets.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from './ole-property-types.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { buildCompoundFile } from './ole2-tree-write.js';

export interface DocCreateOptions {
	/** Font of the Normal style. Default Calibri. */
	font?: string;
	/** Size of the Normal style, in points. Default 11. */
	fontSizePt?: number;
	/** Page size in twips. Default Letter, 12240 by 15840; A4 is 11906 by 16838. */
	pageWidthTwips?: number;
	pageHeightTwips?: number;
	/** All four page margins in twips. Default 1440. */
	marginTwips?: number;
	/** Language of the text as a Windows LCID. Default 0x0409, English (United States). */
	languageId?: number;
	/**
	 * Write the built-in styles, not only Normal and Heading 1 to 9. `'all'` also writes the 245 further table
	 * styles and the three list styles, about 120 KB. Default false.
	 */
	builtInStyles?: boolean | 'all';
}

const FC_TEXT = 0x800;
const PAIRS = 0xb7;
const FIB_PAIRS = 154;
/** Size Word gives the document properties with this version number. */
const DOP_SIZE = 694;
const CB_STD = 18;
/** {00020906-0000-0000-C000-000000000046} */
const WORD_CLSID = Uint8Array.of(6, 9, 2, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46);
const NONE = new Uint8Array(0);

const u16 = (...values: number[]) => Uint8Array.from(values.flatMap((v) => [v & 255, (v >>> 8) & 255]));
const u32 = (...values: number[]) => u16(...values.flatMap((v) => [v & 0xffff, v >>> 16]));

/** Size, colour and space of Heading 1 to 9. */
const HEADINGS: readonly DocCharacterFormatChange[] = [
	{ sizePt: 16, bold: true }, { sizePt: 14, bold: true }, { sizePt: 12, bold: true }, { bold: true, italic: true }, { bold: true },
	{ italic: true }, { underline: 'single' }, { italic: true, color: '595959' }, { color: '595959' },
];

function stylesheet(fontIndex: number, halfPoints: number, language: number): Uint8Array {
	const character = (change: DocCharacterFormatChange) => editGrpprl(NONE, characterEdits(change, { fontIndex: () => fontIndex, isCharacterStyle: () => false }));
	const paragraph = (istd: number, change: DocParagraphFormatChange) =>
		concatBytes([u16(istd), editGrpprl(NONE, paragraphEdits(change, { isParagraphStyle: () => false, listCount: 0, style: {} }))]);
	const std = { cbBase: CB_STD, base: 0xfff };
	const margins = concatBytes([prl(0xd634, 6, 0, 1, 10, 3, 108, 0), prl(0xd634, 6, 0, 1, 5, 3, 0, 0)]);
	const styles: (Uint8Array | undefined)[] = [
		buildStd({ ...std, sti: 0, type: 'paragraph', name: 'Normal', next: 0, flags: 0x1000, sets: [u16(0), concatBytes([
			prl16(0x4a43, halfPoints), prl16(0x4a61, halfPoints), prl16(0x486d, language), prl16(0x4873, language), prl16(0x4874, language),
		])] }),
		...HEADINGS.map((look, i) => buildStd({
			cbBase: CB_STD, sti: i + 1, type: 'paragraph', name: `Heading ${i + 1}`, base: 0, next: 0, flags: i ? 0x1900 : 0x1000, priority: 9,
			sets: [paragraph(i + 1, { keepWithNext: true, keepTogether: true, spaceBeforeTwips: i ? 160 : 320, spaceAfterTwips: 80, outlineLevel: i }), character(look)],
		})),
		buildStd({ ...std, sti: 65, type: 'character', name: 'Default Paragraph Font', next: 10, flags: 0x900, priority: 1, sets: [NONE] }),
		buildStd({ ...std, sti: 105, type: 'table', name: 'Table Normal', next: 11, flags: 0x900, priority: 99, sets: [margins, u16(11), NONE] }),
		buildStd({ ...std, sti: 107, type: 'list', name: 'No List', next: 12, flags: 0x900, priority: 99, sets: [u16(12)] }),
		undefined, undefined, // istd 13 and 14 are reserved
	];
	// Stshif: styles, record size, names are written, highest sti, fixed styles, name version, default fonts.
	const head = concatBytes([u16(styles.length, CB_STD, 1, 0x10f, 15, 7, fontIndex, fontIndex, fontIndex), u16(fontIndex)]);
	return concatBytes([u16(head.length), head, ...styles.flatMap((s) => (s ? [u16(s.length), s] : [u16(0)]))]);
}

function documentProperties(): Uint8Array {
	const dop = new Uint8Array(DOP_SIZE);
	const put = (at: number, ...values: number[]) => dop.set(u16(...values), at);
	put(0, 0x20, 4); // footnotes at the bottom of the page, numbered from 1
	put(0x0a, 720); // default tab stops
	put(0x0e, 360); // hyphenation zone
	put(0x20, 1); // revision
	put(0x34, 4, 3); // endnotes numbered from 1, at the end of the document
	put(0x190, 1440, 1440, 180, 180); // drawing grid
	return dop;
}

/** A document with one empty paragraph. */
export function createDoc(options: DocCreateOptions = {}): DocDocument {
	try {
		const created = new DocDocument(build(options));
		if (!options.builtInStyles) return created;
		created.addBuiltInStyles({ all: options.builtInStyles === 'all' });
		return new DocDocument(created.serialize());
	} catch (error) {
		if (error instanceof DocEditRefusal) throw new UnsupportedOle2EditError(error.reason);
		throw error;
	}
}

function build(options: DocCreateOptions): Uint8Array {
	const { font = 'Calibri', fontSizePt = 11, pageWidthTwips = 12240, pageHeightTwips = 15840, marginTwips = 1440, languageId = 0x409 } = options;
	if (!isFontName(font)) return refuse('invalid-formatting');
	const halfPoints = integer(fontSizePt * 2, 2, 3276);
	// 31680 twips is the largest page Word accepts; the margins have to leave room for text.
	const width = integer(pageWidthTwips, 720, 31680), height = integer(pageHeightTwips, 720, 31680);
	const margin = integer(marginTwips, 0, Math.floor(Math.min(width, height) / 2) - 144);
	const language = integer(languageId, 1, 0xffff);
	const fonts = ['Times New Roman', 'Symbol', 'Arial'];
	let fontIndex = fonts.findIndex((f) => f.toLowerCase() === font.toLowerCase());
	if (fontIndex < 0) fontIndex = fonts.push(font) - 1;

	const text = Uint8Array.of(13);
	const row = { fcStart: FC_TEXT, fcEnd: FC_TEXT + text.length };
	const [chpx] = buildFkpPages('chpx', [{ ...row, blob: NONE }]).pages;
	const [papx] = buildFkpPages('papx', [{ ...row, blob: papxBlob(0, NONE) }]).pages;
	const sepx = concatBytes([
		prl16(0xb01f, width), prl16(0xb020, height), prl16(0xb021, margin), prl16(0xb022, margin), prl16(0x9023, margin), prl16(0x9024, margin),
		prl16(0xb017, 720), prl16(0xb018, 720), prl16(0x900c, 720),
	]);
	const fcChpx = FC_TEXT + 512, fcPapx = fcChpx + 512, fcSepx = fcPapx + 512;
	const word = new Uint8Array(4096); // from this size on the stream has its own sectors
	word.set(text, FC_TEXT);
	word.set(chpx!, fcChpx);
	word.set(papx!, fcPapx);
	word.set(concatBytes([u16(sepx.length), sepx]), fcSepx);

	const tables: readonly (readonly [number, Uint8Array])[] = [
		[1, stylesheet(fontIndex, halfPoints, language)],
		[6, concatBytes([u32(0, text.length), u16(0), u32(fcSepx), u16(0), u32(0xffffffff)])],
		[12, concatBytes([u32(row.fcStart, row.fcEnd), u32(fcChpx / 512)])],
		[13, concatBytes([u32(row.fcStart, row.fcEnd), u32(fcPapx / 512)])],
		[15, concatBytes([u16(fonts.length, 0), ...fonts.map((f) => fontEntry(f, f === 'Symbol' ? 2 : 0))])],
		[31, documentProperties()],
		// One piece of 8 bit text.
		[33, concatBytes([Uint8Array.of(2), u32(16), u32(0, text.length), u16(0), u32((FC_TEXT * 2) | 0x40000000), u16(0)])],
	];
	const view = new DataView(word.buffer);
	word.set(u16(0xa5ec, 0xc1, 0, language, 0, 0x12f0, 0xbf)); // 1Table, extended characters
	word.set(u16(14), 32);
	word.set(u16(language), 60);
	word.set(u16(22), 62);
	view.setUint32(64, fcSepx + 2 + sepx.length, true);
	view.setUint32(76, text.length, true);
	word.set(u16(PAIRS), 152);
	word.set(u16(5, 0x112), FIB_PAIRS + PAIRS * 8);
	const parts: Uint8Array[] = [];
	let at = 0;
	for (let i = 0; i < PAIRS; i++) {
		view.setUint32(FIB_PAIRS + i * 8, at, true);
		const table = tables.find(([index]) => index === i)?.[1];
		if (!table) continue;
		view.setUint32(FIB_PAIRS + i * 8 + 4, table.length, true);
		parts.push(table, new Uint8Array(table.length & 1));
		at += table.length + (table.length & 1);
	}
	return buildCompoundFile([
		{ path: ['1Table'], data: concatBytes(parts) },
		{ path: ['WordDocument'], data: word },
		{ path: ['\u0005SummaryInformation'], data: createOlePropertySetStream() },
		{ path: ['\u0005DocumentSummaryInformation'], data: createOlePropertySetStream(FMTID_DOCUMENT_SUMMARY_INFORMATION) },
	], { rootClsid: WORD_CLSID });
}
