/**
 * Turns the charts and linked media of a deck into what the format stores:
 * an embedded workbook, a link, and for both the picture that a slide shows.
 * Only `ppt-deck.ts` uses it: the writer itself must not load the code of Excel
 * workbooks and drawings.
 *
 * @module ppt/writer/prepared-content
 */

import { UnsupportedOle2EditError } from '../../ole2-document-error.js';
import { XlsDocument } from '../../xls-document.js';
import { buildChart, drawChart } from '../edit/charts.js';
import { movieIcon, soundIcon } from '../edit/media.js';
import { checkMediaPath, newStorage } from '../edit/objects.js';
import { encodePicture } from '../edit/pictures.js';
import { storedPicture } from './source-picture.js';
import { guarded, ShapeCopy } from '../ooxml/shape-copy.js';
import { drawingPart, drawnShapes } from '../ooxml/smart-art.js';
import { drawDiagram } from '../render/diagram-picture.js';
import { Undrawable } from '../render/shape-picture.js';
import { themeOf, type Theme } from '../render/theme.js';
import type { ChartObject } from './ole-writer.js';
import type { WAnyShape, WChart, WDeck, WLinkedMedia, WPictureData, WSlide, WSmartArt } from './write-model.js';

/** A chart whose workbook and picture exist. */
export type PreparedChart = WChart & { pictureIndex: number; object: ChartObject };
export type PreparedMedia = WLinkedMedia & { pictureIndex: number; prepared: true };

const EMU_PER_POINT = 12700;

/** The deck with a workbook for every chart and a picture for every chart and linked file. */
export function prepareContent(deck: WDeck): WDeck {
	const pictures: WPictureData[] = deck.pictures.map(storedPicture);
	const add = (file: Uint8Array): number => pictures.push(encodePicture(file)) - 1;
	const known = (index: number): number => {
		if (!Number.isInteger(index) || !deck.pictures[index]) throw new UnsupportedOle2EditError(`Deck has no picture ${index}`);
		return index;
	};
	const prepare = (shape: WAnyShape, slide: WSlide): WAnyShape => {
		if (shape.kind === 'group') return { ...shape, children: shape.children.map((child) => prepare(child, slide)) };
		const [width, height] = [shape.anchor.w / EMU_PER_POINT, shape.anchor.h / EMU_PER_POINT];
		if (shape.kind === 'chart') {
			const { chart, pictureIndex } = shape;
			const workbook = chart instanceof Uint8Array ? new XlsDocument(chart) : buildChart(chart, width, height);
			const object = newStorage(workbook.serialize(), { chart: true });
			const prepared: PreparedChart = { ...shape, object, pictureIndex: pictureIndex === undefined ? add(drawChart(workbook, { width, height })) : known(pictureIndex) };
			return prepared;
		}
		if (shape.kind === 'linkedMedia') {
			const draw = shape.media === 'movie' ? movieIcon : soundIcon;
			const prepared: PreparedMedia = { ...shape, prepared: true, path: checkMediaPath(shape.path), pictureIndex: shape.pictureIndex === undefined ? add(draw(width, height)) : known(shape.pictureIndex) };
			return prepared;
		}
		if (shape.kind === 'smartArt') {
			const { pictureIndex, ...rest } = shape;
			const picture = pictureIndex === undefined ? add(diagramPicture(shape, themeFor(deck, slide), width, height)) : known(pictureIndex);
			return { ...rest, kind: 'picture', pictureIndex: picture, metroBlob: placedCopy(shape) };
		}
		return shape;
	};
	return { ...deck, slides: deck.slides.map((slide) => ({ ...slide, shapes: slide.shapes.map((shape) => prepare(shape, slide)) })), pictures };
}

function themeFor(deck: WDeck, slide: WSlide): Theme {
	const source = (deck.masters?.[slide.masterIndex ?? 0] ?? deck.masters?.[0])?.roundTrip ?? deck.master;
	return themeOf(source?.theme, source?.colorMapping);
}
function diagramPicture({ metroBlob }: WSmartArt, theme: Theme, width: number, height: number): Uint8Array {
	return guarded(() => {
		const copy = new ShapeCopy(metroBlob);
		const drawing = copy.kind === 'smartArt' ? drawingPart(copy) : undefined;
		if (!drawing) throw new UnsupportedOle2EditError('SmartArt without a drawing part needs a picture');
		try {
			return drawDiagram(drawnShapes(drawing.xml), theme, { x: 0, y: 0, width, height }).file;
		} catch (error) {
			if (error instanceof Undrawable) throw new UnsupportedOle2EditError(error.message);
			throw error;
		}
	});
}
/** The copy with the place of the shape, and for any records and picture. */
function placedCopy({ metroBlob, anchor }: WSmartArt): Uint8Array {
	return guarded(() => {
		const copy = new ShapeCopy(metroBlob);
		const units = (value: number): number => value / 1587.5;
		const frame = { x: units(anchor.x), y: units(anchor.y), width: units(anchor.w), height: units(anchor.h) };
		if (copy.place) copy.moveFrame(copy.place, frame);
		copy.setPictureFrame(frame);
		return copy.serialize(true);
	});
}
