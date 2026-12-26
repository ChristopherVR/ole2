/**
 * The OOXML copy of the text styles of a main master (RoundTripOArtTextStyles12Atom).
 * PowerPoint 16 shows the binary styles; the copy is changed with them so that
 * both state the same.
 *
 * @module ppt/ooxml/styles-copy
 */

import type { PptMasterTextKind } from '../edit/master-styles.js';
import type { PptNode } from '../edit/record-node.js';
import { refuse } from '../edit/text-body.js';
import type { PptCharacterChange, PptParagraphChange } from '../edit/text-format.js';
import { drawing } from './drawing-xml.js';
import { guarded } from './shape-copy.js';
import { writeCharacterXml, writeParagraphXml } from './text-xml.js';
import { child, parseXml, placeChild, writeXml } from './xml.js';
import { ZipPackage } from './zip.js';

/** OOXML has no counterpart of the other styles. */
const STYLES: Readonly<Partial<Record<PptMasterTextKind, string>>> = { title: 'p:titleStyle', body: 'p:bodyStyle' };
const LEVELS = ['a:defPPr', ...Array.from({ length: 9 }, (_, i) => `a:lvl${i + 1}pPr`), 'a:extLst'];

export function editStylesCopy(node: PptNode, kind: PptMasterTextKind, level: number, { character, paragraph }: { character?: PptCharacterChange; paragraph?: PptParagraphChange }): void {
	const name = STYLES[kind];
	if (!name) return;
	guarded(() => {
		const file = new ZipPackage(node.data!);
		const part = file.names.find((item) => /slideMasters\/slideMaster\d*\.xml$/.test(item)) ?? refuse('Master text styles have an unknown OOXML copy');
		const xml = parseXml(new TextDecoder().decode(file.read(part)));
		const style = child(xml.root, name) ?? refuse('Master text styles have an incomplete OOXML copy');
		const settings = child(style, LEVELS[level + 1]!) ?? drawing(LEVELS[level + 1]!);
		if (paragraph) writeParagraphXml(settings, paragraph);
		if (character) {
			const run = child(settings, 'a:defRPr') ?? drawing('a:defRPr');
			writeCharacterXml(run, character);
			placeChild(settings, run, ['a:tabLst', 'a:defRPr', 'a:extLst']);
		}
		placeChild(style, settings, LEVELS);
		file.set(part, new TextEncoder().encode(writeXml(xml)));
		node.data = file.serialize();
	});
}
