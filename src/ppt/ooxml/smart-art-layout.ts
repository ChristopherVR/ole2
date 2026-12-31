/**
 * Brings the drawing part of SmartArt in line with its data part.
 *
 * @module ppt/ooxml/smart-art-layout
 */

import { layOutGraphic, Unlaid } from '../diagram/index.js';
import { textFits } from '../render/diagram-picture.js';
import type { Theme } from '../render/theme.js';
import type { ShapeCopy } from './shape-copy.js';
import { smartArtLayouts } from './smart-art-catalog.js';
import { definitionPart, type SmartArtLook } from './smart-art-look.js';
import { Diagram, drawingPart, EMU_PER_UNIT, isMadeHere, listNodes, setDrawnShapes } from './smart-art.js';
import type { XmlElement } from './xml.js';

const builtIn: ReadonlySet<string> = new Set(smartArtLayouts.map(({ id }) => id));

/** Shapes of the graphic, or why they cannot be laid out here. */
function lay(copy: ShapeCopy, theme: Theme): ReturnType<typeof layOutGraphic> | string {
	const place = copy.place;
	if (!place) return 'SmartArt has no frame';
	const part = (look: SmartArtLook): XmlElement | undefined => definitionPart(copy, look)?.root;
	try {
		return layOutGraphic({
			data: new Diagram(copy).xml.root, layout: part('layout'), style: part('style'), colors: part('colors'), theme,
			width: place.width * EMU_PER_UNIT, height: place.height * EMU_PER_UNIT, isBuiltIn: (id) => builtIn.has(id),
		});
	} catch (error) {
		if (error instanceof Unlaid) return error.message;
		throw error;
	}
}
/**
 * Draw the graphic as PowerPoint lays it out. Where that is not possible the drawing
 * becomes a list of the nodes, or stays as it is with `keep`. Says whether it was drawn.
 */
export function layOut(copy: ShapeCopy, theme: Theme, keep = false): boolean {
	const drawing = drawingPart(copy);
	if (!drawing) return false;
	const result = lay(copy, theme);
	if (typeof result !== 'string') {
		setDrawnShapes(drawing.xml, result.shapes);
		copy.replace(drawing.name, drawing.xml);
	} else if (!keep || isMadeHere(drawing.xml, new Diagram(copy))) listNodes(copy, (shape) => textFits(shape, theme));
	return typeof result !== 'string';
}
/** Why the drawing part can differ from what PowerPoint shows; undefined when it does not. */
export function doubtOf(copy: ShapeCopy, theme: Theme): string | undefined {
	const drawing = drawingPart(copy);
	if (!drawing || !isMadeHere(drawing.xml, new Diagram(copy))) return undefined;
	const result = lay(copy, theme);
	if (typeof result === 'string') return `SmartArt has to be laid out again: ${result}`;
	return result.proven ? undefined : 'Layout of the SmartArt was not compared with PowerPoint';
}
