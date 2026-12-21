/**
 * Resolution of inherited text formatting: direct run properties, the text
 * ruler, the main master's TextMasterStyleAtoms and the document defaults
 * ([MS-PPT] 2.9.1, 2.9.13, 2.9.19, 2.9.28-2.9.30, 2.9.35-2.9.36).
 *
 * @module ppt/edit/text-styles
 */

import { RT, TEXT_TYPE } from '../record-types.js';
import { childOf, childrenOf, viewOf, type PptNode } from './record-node.js';
import { PropReader, readCf, readPf, type CfProps, type PfProps } from './text-props.js';

const RT_CF_DEFAULTS = 0x0fa4;
const RT_PF_DEFAULTS = 0x0fa5;

export interface StyleLevel {
	pf: PfProps;
	cf: CfProps;
}
/** Properties to consult in order; the first one that sets a field wins. */
export interface StyleChain {
	pf: PfProps[];
	cf: CfProps[];
}

export function readMasterStyle(node: PptNode): StyleLevel[] {
	const reader = new PropReader(node.data!);
	const count = reader.u16();
	const levels: StyleLevel[] = [];
	for (let i = 0; i < Math.min(count, 5); i++) {
		const level = node.instance >= 5 ? reader.u16() : i;
		const pf = readPf(reader);
		const cf = readCf(reader);
		if (level < 5) levels[level] = { pf, cf };
	}
	return levels;
}
function styleOf(owner: PptNode | undefined, textType: number): StyleLevel[] {
	const node = owner && childrenOf(owner, RT.TextMasterStyleAtom).find((n) => n.instance === textType);
	if (!node?.data) return [];
	return attempt(() => readMasterStyle(node)) ?? [];
}

/** Inherited defaults that cannot be decoded are left out of the chain. */
function attempt<T>(read: () => T): T | undefined {
	try {
		return read();
	} catch {
		return undefined;
	}
}

/** Title and body variants add to the plain title and body styles. */
function baseTypes(textType: number): number[] {
	switch (textType) {
		case TEXT_TYPE.centerTitle:
			return [textType, TEXT_TYPE.title];
		case TEXT_TYPE.centerBody:
		case TEXT_TYPE.halfBody:
		case TEXT_TYPE.quarterBody:
			return [textType, TEXT_TYPE.body];
		default:
			return [textType];
	}
}

/** Everything a paragraph at `level` inherits, nearest first. */
export function inheritedStyles(
	document: PptNode,
	master: PptNode | undefined,
	textType: number,
	level: number,
): StyleChain {
	const chain: StyleChain = { pf: [], cf: [] };
	const environment = childOf(document, RT.Environment);
	const add = (levels: StyleLevel[]): void => {
		// A level only states what differs from the level above it.
		for (let i = level; i >= 0; i--) {
			const style = levels[i];
			if (!style) continue;
			chain.pf.push(style.pf);
			chain.cf.push(style.cf);
		}
	};
	// PowerPoint takes "other" text from the document, even where a master
	// states a style for it (measured with PowerPoint 16).
	if (textType !== TEXT_TYPE.other) for (const type of baseTypes(textType)) add(styleOf(master, type));
	add(styleOf(environment, TEXT_TYPE.other));
	const cf = environment && childOf(environment, RT_CF_DEFAULTS);
	const cfDefault = cf?.data && attempt(() => readCf(new PropReader(cf.data!)));
	if (cfDefault) chain.cf.push(cfDefault);
	const pf = environment && childOf(environment, RT_PF_DEFAULTS);
	const pfDefault = pf?.data && attempt(() => readPf(new PropReader(pf.data!.subarray(2))));
	if (pfDefault) chain.pf.push(pfDefault);
	return chain;
}

/** Margins and indents set for a level by a TextRulerAtom. */
export function rulerProps(ruler: PptNode | undefined, level: number): PfProps {
	const pf: PfProps = { mask: 0 };
	if (!ruler?.data) return pf;
	try {
		const reader = new PropReader(ruler.data);
		const flags = reader.u32();
		if (flags & 0x2) reader.u16();
		if (flags & 0x1) {
			pf.defaultTab = reader.u16();
			pf.mask |= 0x8000;
		}
		if (flags & 0x4) reader.slice(reader.u16() * 4);
		for (let i = 0; i < 5; i++) {
			const margin = flags & (0x8 << i) ? reader.i16() : undefined;
			const indent = flags & (0x100 << i) ? reader.i16() : undefined;
			if (i !== level) continue;
			if (margin !== undefined) {
				pf.leftMargin = margin;
				pf.mask |= 0x100;
			}
			if (indent !== undefined) {
				pf.indent = indent;
				pf.mask |= 0x400;
			}
		}
	} catch {
		return { mask: 0 };
	}
	return pf;
}

/** Eight scheme colours of a sheet as RRGGBB. */
export function readScheme(sheet: PptNode): string[] | undefined {
	const node = sheet.children?.find(
		(child) => child.type === RT.ColorSchemeAtom && child.instance === 1,
	);
	if (!node?.data || node.data.length < 32) return undefined;
	const view = viewOf(node.data);
	return Array.from({ length: 8 }, (_, i) => rgbOf(view.getUint32(i * 4, true)));
}
/** RRGGBB of a value that keeps red in its low byte. */
export const rgbOf = (value: number): string =>
	[value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff]
		.map((part) => part.toString(16).padStart(2, '0').toUpperCase())
		.join('');
