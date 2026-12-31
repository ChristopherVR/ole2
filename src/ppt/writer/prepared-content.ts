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
import { DEFAULT_SCHEME } from '../color-scheme.js';
import { buildChart, drawChart } from '../edit/charts.js';
import { movieIcon, soundIcon } from '../edit/media.js';
import { checkMediaPath, newStorage } from '../edit/objects.js';
import { encodePicture } from '../edit/pictures.js';
import type { Rect } from '../edit/shape-tree.js';
import { storedPicture } from './source-picture.js';
import { guarded, ShapeCopy } from '../ooxml/shape-copy.js';
import { diagramFile, type PptFallbackPicture } from '../ooxml/redraw.js';
import { createSmartArt } from '../ooxml/smart-art-create.js';
import { layOut } from '../ooxml/smart-art-layout.js';
import { plainTheme } from '../render/plain-theme.js';
import { themeOf, type Theme } from '../render/theme.js';
import type { ChartObject } from './ole-writer.js';
import type { WAnyShape, WChart, WDeck, WLinkedMedia, WNewSmartArt, WPictureData, WSlide, WSmartArt } from './write-model.js';

/** A chart whose workbook and picture exist. */
export type PreparedChart = WChart & { pictureIndex: number; object: ChartObject };
export type PreparedMedia = WLinkedMedia & { pictureIndex: number; prepared: true };

const EMU_PER_POINT = 12700;
const EMU_PER_UNIT = 1587.5;
/** The number of a shape inside its copy; PowerPoint takes the one of the record. */
const COPY_ID = 2;

/** The deck with a workbook for every chart and a picture for every chart and linked file. */
export function prepareContent(deck: WDeck, fallback?: PptFallbackPicture): WDeck {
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
			const theme = themeFor(deck, slide);
			const copy = copyFor(shape, theme);
			const picture = pictureIndex === undefined ? add(pictureOf(shape, copy, theme, fallback)) : known(pictureIndex);
			return { ...rest, kind: 'picture', pictureIndex: picture, metroBlob: copy.serialize(true) };
		}
		return shape;
	};
	return { ...deck, slides: deck.slides.map((slide) => ({ ...slide, shapes: slide.shapes.map((shape) => prepare(shape, slide)) })), pictures };
}

function themeFor(deck: WDeck, slide: WSlide): Theme {
	const master = deck.masters?.[slide.masterIndex ?? 0] ?? deck.masters?.[0];
	const source = master?.roundTrip ?? deck.master;
	const styles = master ? master.styles : deck.masterStyles;
	const { schemeColors } = source ?? {};
	return themeOf(source?.theme, source?.colorMapping, plainTheme(schemeColors?.length === 8 ? schemeColors : DEFAULT_SCHEME, { major: styles?.title?.[0]?.run.fontName, minor: styles?.body?.[0]?.run.fontName }));
}
const frameOf = ({ anchor }: WSmartArt | WNewSmartArt): Rect => ({ x: anchor.x / EMU_PER_UNIT, y: anchor.y / EMU_PER_UNIT, width: anchor.w / EMU_PER_UNIT, height: anchor.h / EMU_PER_UNIT });
/** The copy with the place of the shape, and for any records and picture. */
function copyFor(shape: WSmartArt | WNewSmartArt, theme: Theme): ShapeCopy {
	const frame = frameOf(shape);
	return guarded(() => {
		if (!shape.metroBlob) {
			if (!(frame.width > 0 && frame.height > 0)) throw new UnsupportedOle2EditError('SmartArt needs a width and a height');
			const copy = createSmartArt(COPY_ID, shape.name ?? '', frame, shape);
			layOut(copy, theme);
			return copy;
		}
		const copy = new ShapeCopy(shape.metroBlob);
		const { place } = copy;
		if (place) copy.moveFrame(place, frame);
		copy.setPictureFrame(frame);
		// PowerPoint does not stretch a graphic in another frame but lays it out again.
		if (place && copy.kind === 'smartArt' && Math.abs(place.width - frame.width) + Math.abs(place.height - frame.height) > 1) layOut(copy, theme, true);
		return copy;
	});
}
function pictureOf(shape: WSmartArt | WNewSmartArt, copy: ShapeCopy, theme: Theme, fallback: PptFallbackPicture | undefined): Uint8Array {
	return guarded(() => {
		const file = copy.kind === 'smartArt' ? diagramFile(shape.name ?? '', copy, frameOf(shape), theme, fallback) : undefined;
		if (!file) throw new UnsupportedOle2EditError('SmartArt without a drawing part needs a picture');
		return file;
	});
}
