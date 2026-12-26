/**
 * Step before `buildPptFile` for decks with more than text, shapes and stored
 * pictures. It is a module of its own because it needs the code for Excel
 * workbooks and drawings, which most exports can do without.
 *
 * @module ppt-deck
 */

import { prepareContent } from './ppt/writer/prepared-content.js';
import type { WDeck } from './ppt/writer/write-model.js';

/**
 * Give every chart its workbook, charts, SmartArt and linked media without a
 * picture a drawn one, and GIF, TIFF and SVG pictures a format that PPT holds.
 * The result goes to `buildPptFile`; the given deck stays as it is.
 */
export const preparePptDeck = (deck: WDeck): WDeck => prepareContent(deck);
