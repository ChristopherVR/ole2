/**
 * Shapes whose outline is stored with them: WordArt and freeforms.
 *
 * @module pub/drawn-shapes
 */

import { readPath, writePath, type PptPathCommand } from '../ppt/edit/geometry.js';
import { writeWordArt, type PptWordArtChange } from '../ppt/edit/word-art.js';
import { PO } from './contents.js';
import { baseFields, filled, insertShape } from './edit-shapes.js';
import type { ArtNode } from './escher.js';
import { longField } from './fields.js';
import type { Rect } from './geometry.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

const EMU = 12700;
const WORD_ART = 136;
const TEXT_FLAGS = 255;
/** Kerned and stretched to the frame, as Publisher creates WordArt. */
const STRETCHED = 0xffff5700;
const OPEN_LINE = 0x180018;
const CLOSED_LINE = 0x80008;

/** An object of the kind that Publisher keeps for drawings without text. */
export const insertDrawn = (session: PubSession, page: number, type: number, frame: Rect, properties: readonly (readonly [number, number])[] = []): number =>
	insertShape(session, page, { type, object: PO.line, frame, properties: [...filled, ...properties], fields: [...baseFields(259), longField(0xb7, 0)] });

export function addWordArt(session: PubSession, page: number, frame: Rect, change: PptWordArtChange & { readonly text: string }): number {
	const handle = insertDrawn(session, page, WORD_ART, frame, [[TEXT_FLAGS, STRETCHED]]);
	writeWordArt(session.shape(handle).shape, { fontName: 'Arial', fontSize: 36, ...change, text: change.text ?? refusePub('WordArt needs a text') });
	return handle;
}
const isClosed = (path: readonly PptPathCommand[]): boolean => Array.isArray(path) && path.some((command) => command.type === 'close');
const toEmu = (rect: Rect): Rect => ({ x: Math.round(rect.x * EMU), y: Math.round(rect.y * EMU), width: Math.round(rect.width * EMU), height: Math.round(rect.height * EMU) });

/** The outline in points; returns its frame in EMU. */
export const setPath = (shape: ArtNode, path: readonly PptPathCommand[]): Rect => toEmu(writePath(shape, path));
export function addFreeform(session: PubSession, page: number, path: readonly PptPathCommand[]): number {
	const closed = isClosed(path);
	// The outline decides about the frame, so it is worked out before the shape is placed.
	const probe: ArtNode = { version: 15, instance: 0, type: 0xf004, children: [{ version: 2, instance: 0, type: 0xf00a, data: new Uint8Array(8) }] };
	const frame = setPath(probe, path);
	const handle = insertDrawn(session, page, 0, frame, [[447, closed ? 0x100010 : 0x100000], [511, closed ? CLOSED_LINE : OPEN_LINE]]);
	setPath(session.shape(handle).shape, path);
	return handle;
}
export const pathOf = (shape: ArtNode, frame: Rect): readonly PptPathCommand[] | undefined => readPath(shape, frame);
