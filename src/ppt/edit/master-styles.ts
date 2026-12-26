/**
 * Reading and changing the text styles of a main master
 * (TextMasterStyleAtom, [MS-PPT] 2.9.35-2.9.36).
 *
 * @module ppt/edit/master-styles
 */

import { RT, TEXT_TYPE } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { fontIndex, readFonts } from './fonts.js';
import { atom, childrenOf, type PptNode } from './record-node.js';
import { editStylesCopy } from '../ooxml/styles-copy.js';
import type { EditSession } from './session.js';
import { refuse } from './text-body.js';
import {
	characterChange,
	characterFormat,
	paragraphChange,
	paragraphFormat,
	type PptCharacterChange,
	type PptCharacterFormat,
	type PptParagraphChange,
	type PptParagraphFormat,
} from './text-format.js';
import { writeCf, writePf } from './text-props.js';
import { readMasterStyle, readScheme } from './text-styles.js';

/** Text kinds that take their style from the main master. */
export type PptMasterTextKind = 'title' | 'body' | 'notes' | 'centerBody' | 'centerTitle' | 'halfBody' | 'quarterBody';
export interface PptMasterLevelStyle {
	readonly character: PptCharacterFormat;
	readonly paragraph: PptParagraphFormat;
}
/** OOXML copy of the master's text styles, preferred by newer PowerPoint versions. */
const RT_ROUND_TRIP_STYLES = 0x0423;

const typeOf = (kind: PptMasterTextKind): number => {
	const type = (TEXT_TYPE as Record<string, number>)[kind];
	if (type === undefined || kind === ('other' as string)) refuse('Unknown master text kind');
	return type;
};
const styleAtom = (master: PptNode, type: number): PptNode | undefined =>
	childrenOf(master, RT.TextMasterStyleAtom).find((node) => node.instance === type);

/** What each level of a master style states itself; a level adds to the one above it. */
export function readTextStyle(
	session: EditSession,
	persistId: number,
	kind: PptMasterTextKind,
): PptMasterLevelStyle[] {
	const master = session.read(persistId);
	const node = styleAtom(master, typeOf(kind));
	const scheme = readScheme(master);
	const context = { fonts: readFonts(session.document), ...(scheme ? { scheme } : {}) };
	return Array.from(node ? readMasterStyle(node) : [], (style, level) =>
		Object.freeze({
			character: characterFormat(style ? [style.cf] : [], context),
			paragraph: paragraphFormat(style ? [style.pf] : [], level, undefined, context),
		}),
	);
}

export function writeTextStyle(
	session: EditSession,
	persistId: number,
	kind: PptMasterTextKind,
	level: number,
	change: { character?: PptCharacterChange; paragraph?: PptParagraphChange },
): void {
	const type = typeOf(kind);
	if (!Number.isInteger(level) || level < 0 || level > 4) refuse('Paragraph level must be 0 to 4');
	const master = session.edit(persistId, 'Master');
	if (master.type !== RT.MainMaster) refuse('Only main masters hold text styles');
	const copies = childrenOf(master, RT_ROUND_TRIP_STYLES);
	if (copies.length) {
		if (session.updateMirrors) for (const copy of copies) editStylesCopy(copy, kind, level, change);
		else if (session.discardMirrors) master.children = master.children!.filter((node) => node.type !== RT_ROUND_TRIP_STYLES);
		else refuse('Master text styles have an OOXML mirror');
	}
	const context = {
		fonts: readFonts(session.document),
		fontIndex: (name: string): number => fontIndex(session.editDocument(), name).index,
	};
	let node = styleAtom(master, type);
	if (!node) {
		node = atom(RT.TextMasterStyleAtom, new Uint8Array(2), type);
		const styles = childrenOf(master, RT.TextMasterStyleAtom).filter((item) => item.instance < type);
		const before = styles[styles.length - 1] ?? childrenOf(master, RT.ColorSchemeAtom).pop();
		if (!before) refuse('Master has no place for a text style');
		master.children!.splice(master.children!.indexOf(before) + 1, 0, node);
	}
	const styles = Array.from(readMasterStyle(node), (style) => style ?? { pf: { mask: 0 }, cf: { mask: 0 } });
	while (styles.length <= level) styles.push({ pf: { mask: 0 }, cf: { mask: 0 } });
	const style = styles[level]!;
	if (change.character) characterChange(change.character, context)(style.cf);
	if (change.paragraph) {
		const edit = paragraphChange(change.paragraph, context);
		if (edit.level !== undefined || edit.numbering) refuse('A master level cannot change its level or numbering');
		edit.apply(style.pf);
		for (const [field, bit] of [
			['leftMargin', 0x100],
			['indent', 0x400],
		] as const) {
			const value = edit.margins?.[field];
			if (value === undefined) continue;
			if (value === null) {
				style.pf.mask &= ~bit;
				delete style.pf[field];
			} else {
				style.pf.mask |= bit;
				style.pf[field] = value;
			}
		}
	}
	const w = new ByteWriter().u16(styles.length);
	styles.forEach(({ pf, cf }, index) => {
		if (type >= 5) w.u16(index);
		writePf(w, pf);
		writeCf(w, cf);
	});
	node.data = w.toBytes();
}
