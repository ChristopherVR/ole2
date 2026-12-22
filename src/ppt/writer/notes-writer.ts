/**
 * Notes container writer: one notes page with the slide image and the notes
 * text. The notes list of the document names the page by a slide id of its
 * own, the page names its slide by the slide's id, and the slide names the
 * page the same way ([MS-PPT] 2.5.6). None of them uses persist ids:
 * PowerPoint opens such a file but drops the notes.
 *
 * @module ppt/writer/notes-writer
 */

import { RT } from '../record-types.js';
import { ByteWriter, record } from './byte-writer.js';
import { buildColorSchemeAtom } from './color-scheme-writer.js';
import { buildDrawing } from './drawing-writer.js';
import type { HyperlinkCollector } from './hyperlink-writer.js';
import type { MediaCollector } from './media-writer.js';
import type { OleCollector } from './ole-writer.js';
import { buildShapeContainer } from './shape-writer.js';
import type { WParagraph, WRect, WShape } from './write-model.js';

const SLIDE_IMAGE = { id: 11, position: 0 };
const NOTES_BODY = { id: 12, position: 1 };
/** Shapes on a notes page: the slide image and the text. */
export const NOTES_SHAPE_COUNT = 2;
/** Follow the master's objects, scheme and background. */
const FOLLOW_MASTER = 7;

function buildNotesAtom(slideIdRef: number): Uint8Array {
	const data = new ByteWriter().u32(slideIdRef).u16(FOLLOW_MASTER).u16(0).toBytes();
	return record(RT.NotesAtom, data, 0, false, 1);
}

/** The slide in its own proportions at the top of the page, the text below it. */
function placeShapes(page: WRect, slide: WRect): { image: WRect; body: WRect } {
	const scale = Math.min((page.w * 0.8) / slide.w, (page.h * 0.37) / slide.h);
	const w = Math.round(slide.w * scale);
	const h = Math.round(slide.h * scale);
	return {
		image: { x: Math.round((page.w - w) / 2), y: Math.round(page.h * 0.08), w, h },
		body: {
			x: Math.round(page.w * 0.1),
			y: Math.round(page.h * 0.48),
			w: Math.round(page.w * 0.8),
			h: Math.round(page.h * 0.45),
		},
	};
}

/** Build a framed `Notes` container for the slide with the id `slideIdRef`. */
export function buildNotesContainer(
	paragraphs: WParagraph[],
	notesRect: WRect,
	slideRect: WRect,
	slideIdRef: number,
	fonts: string[],
	drawingId: number,
	hyperlinks: HyperlinkCollector,
	oleEmbeds: OleCollector,
	mediaEmbeds: MediaCollector,
): Uint8Array {
	const { image, body } = placeShapes(notesRect, slideRect);
	const imageShape: WShape = { kind: 'shape', spt: 1, isConnector: false, anchor: image };
	const bodyShape: WShape = {
		kind: 'shape',
		spt: 1,
		isConnector: false,
		anchor: body,
		text: { textType: 2, paragraphs },
	};
	const data = new ByteWriter()
		.bytes(buildNotesAtom(slideIdRef))
		.bytes(
			buildDrawing(
				notesRect,
				[],
				undefined,
				fonts,
				drawingId,
				hyperlinks,
				oleEmbeds,
				mediaEmbeds,
				(allocator) => [
					buildShapeContainer(imageShape, fonts, allocator, hyperlinks, false, SLIDE_IMAGE),
					buildShapeContainer(bodyShape, fonts, allocator, hyperlinks, false, NOTES_BODY),
				],
			),
		)
		.bytes(buildColorSchemeAtom())
		.toBytes();
	return record(RT.Notes, data, 0, true);
}
