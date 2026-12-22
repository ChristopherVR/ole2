/**
 * New, empty presentations for the editing API.
 *
 * @module create-ppt
 */

import { PptDocument, type PptDocumentOptions } from './ppt-document.js';
import { checkSlideSize } from './ppt/edit/slide-structure.js';
import type { WMasterLevel, WMasterTextStyles } from './ppt/writer/write-model.js';
import { buildPlainPpt } from './ppt/writer/write-ppt.js';

const EMU_PER_UNIT = 1587.5;

export interface CreatePptOptions extends PptDocumentOptions {
	/** Slide width in master units of 1/576 inch; 5760 (10 inches) by default. */
	readonly width?: number;
	/** Slide height in master units; 4320 (7.5 inches) by default. */
	readonly height?: number;
}

const level = (sizePt: number, marginLeftEmu: number, indentEmu: number, bulletChar: string): WMasterLevel => ({
	paragraph: { align: 'l', hasBullet: true, bulletChar, marginLeftEmu, indentEmu },
	run: { sizePt },
});
const STYLES: WMasterTextStyles = {
	title: [{ paragraph: { align: 'ctr', hasBullet: false }, run: { sizePt: 44 } }],
	body: [
		level(32, 342900, -342900, '\u2022'),
		level(28, 742950, -285750, '\u2013'),
		level(24, 1143000, -228600, '\u2022'),
		level(20, 1600200, -228600, '\u2013'),
		level(20, 2057400, -228600, '\u00bb'),
	],
};

/** A presentation with one master and no slides; add slides with `addSlide()`. */
export function createPpt(options: CreatePptOptions = {}): PptDocument {
	const { width = 5760, height = 4320, ...rest } = options;
	checkSlideSize(width, height);
	return new PptDocument(buildPlainPpt({ widthEmu: width * EMU_PER_UNIT, heightEmu: height * EMU_PER_UNIT, slides: [], pictures: [], masterStyles: STYLES }), rest);
}
