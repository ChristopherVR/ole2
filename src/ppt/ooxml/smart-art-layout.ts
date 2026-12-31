/**
 * Brings the drawing part of SmartArt in line with its data part.
 *
 * @module ppt/ooxml/smart-art-layout
 */

import { textFits } from '../render/diagram-picture.js';
import type { Theme } from '../render/theme.js';
import type { ShapeCopy } from './shape-copy.js';
import { listNodes } from './smart-art.js';

/** Draw the graphic as PowerPoint lays it out, or as a list of its nodes. */
export function layOut(copy: ShapeCopy, theme: Theme): void {
	listNodes(copy, (shape) => textFits(shape, theme));
}
