/** What a Publisher 98 or 2000 file holds. */

import type { PubFormControl } from './form-controls.js';
import type { PubLayoutGuides } from './layout-guides.js';
import type { PubMargins, PubVerticalAlignment } from './model.js';
import type { PubCharacterFormat, PubColor, PubParagraphFormat } from './text-format.js';

export type Pub98ShapeType = 'textBox' | 'rectangle' | 'ellipse' | 'shape' | 'line' | 'picture' | 'table' | 'group' | 'object' | 'formControl' | 'other';
/** `rgb` is the colour that is seen. */
export interface Pub98Color extends PubColor {
	/** A colour, of the scheme or by itself, that is mixed with black or white. */
	readonly mix?: {
		readonly scheme?: number;
		readonly rgb?: string;
		/** Share of the colour, 0 to 1. */
		readonly amount: number;
		readonly toward: 'black' | 'white';
	};
}
export interface Pub98Line {
	readonly widthPoints: number;
	readonly color?: Pub98Color;
}
export interface Pub98Arrow {
	/** Undefined for an arrowhead without a name here. */
	readonly type?: 'triangle' | 'open' | 'stealth' | 'diamond';
	readonly width?: 'small' | 'medium' | 'large';
	readonly length?: 'small' | 'medium' | 'large';
}
export interface Pub98Shape {
	readonly id: number;
	readonly type: Pub98ShapeType;
	/** Name of the drawn form, for `shape`; undefined for a form that only the old formats have. */
	readonly presetType?: string;
	/** Number of the drawn form in the file, for `shape`. */
	readonly form?: number;
	/** Equal parts into which lines divide form 26. */
	readonly strands?: number;
	readonly alternativeText?: string;
	/** Points from the top left corner of the page, before rotation. */
	readonly frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
	/** Clockwise. */
	readonly rotationDegrees: number;
	readonly flipHorizontal: boolean;
	readonly flipVertical: boolean;
	/** Story shown by a text box or table, and the place in the chain of linked frames. */
	readonly storyId?: number;
	readonly chainIndex?: number;
	/** Colour of a solid fill; `null` without a fill, undefined for a pattern. */
	readonly fillColor?: Pub98Color | null;
	/** Colours of a pattern or gradient, and the number Publisher has for it: from 128 on it is a gradient. */
	readonly patternColor?: Pub98Color;
	readonly patternBackColor?: Pub98Color;
	readonly pattern?: number;
	/** `null` without a line, undefined when the sides differ. */
	readonly line?: Pub98Line | null;
	/** The sides as they are stored, when they differ. */
	readonly sideLines?: readonly (Pub98Line | null)[];
	/**
	 * Art along the sides instead of a line. `picture` is the metafile of the top left corner; `parts` names
	 * one of `pictures` for each corner and side, clockwise from there. `widthsPoints` belong to the art itself.
	 */
	readonly borderArt?: {
		readonly name: string;
		readonly widthPoints: number;
		readonly color?: Pub98Color;
		readonly picture: Uint8Array;
		readonly pictures: readonly Uint8Array[];
		readonly parts: readonly number[];
		readonly widthsPoints: readonly number[];
	};
	/** Handles of a drawn form that were moved, in the units of the current format. */
	readonly adjustments?: readonly number[];
	/** Storage of an embedded or linked file: `Objects/Object <number>` in the container. */
	readonly object?: { readonly number: number; readonly linked: boolean };
	readonly formControl?: PubFormControl;
	/** Arrowheads of a line. */
	readonly start?: Pub98Arrow;
	readonly end?: Pub98Arrow;
	/** Inner margins of a text box. */
	readonly margins?: PubMargins;
	readonly columns?: { readonly count: number; readonly spacingPoints: number };
	readonly verticalAlignment?: PubVerticalAlignment;
	/** Undefined for a picture in a form that is not known here. */
	readonly picture?: { readonly format: string; readonly data: Uint8Array };
	/** Parts of the picture that are cut off, as fractions of its size. */
	readonly crop?: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
	/** How text runs around the shape. The old formats only tell whether it follows the outline of a picture. */
	readonly wrap: 'none' | 'square' | 'through';
	/** Things the shape has that are not read: `shadow`, `border art` that is not one repeated picture, and `stored drawing` for a form saved as a picture. */
	readonly notRead: readonly string[];
	readonly table?: Pub98Table;
	readonly children: readonly Pub98Shape[];
}
export interface Pub98Table {
	readonly columnWidths: readonly number[];
	readonly rowHeights: readonly number[];
	readonly cells: readonly Pub98Cell[];
}
export interface Pub98Cell {
	readonly row: number;
	readonly column: number;
	readonly rowSpan: number;
	readonly columnSpan: number;
	readonly text: string;
	/** Place of the text in the story of the table. */
	readonly start: number;
	readonly end: number;
	/** `null` without a fill, undefined for a pattern. */
	readonly fillColor?: Pub98Color | null;
	readonly margins: PubMargins;
	readonly verticalAlignment: PubVerticalAlignment;
	/** Lines on the left and top; the right and bottom ones belong to the next cell or end the table. */
	readonly borders: { readonly left?: Pub98Line; readonly top?: Pub98Line; readonly right?: Pub98Line; readonly bottom?: Pub98Line };
}
export interface Pub98Page {
	readonly id: number;
	readonly kind: 'page' | 'master' | 'other';
	readonly name?: string;
	/** Master page behind a page. With two masters, pages use them in turn. */
	readonly masterId?: number;
	/** True when the page does not show its master page. */
	readonly ignoreMaster: boolean;
	/** Margins, columns and rows of a master page. */
	readonly layoutGuides?: PubLayoutGuides;
	readonly shapes: readonly Pub98Shape[];
}
export interface Pub98TextRun {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	readonly direct: PubCharacterFormat;
	readonly effective: PubCharacterFormat;
}
export interface Pub98Paragraph {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	/** Without lists, which `notRead` names. */
	readonly direct: Omit<PubParagraphFormat, 'list'>;
	readonly effective: Omit<PubParagraphFormat, 'list'>;
}
export interface Pub98Story {
	readonly id: number;
	readonly text: string;
	readonly runs: readonly Pub98TextRun[];
	readonly paragraphs: readonly Pub98Paragraph[];
	readonly links: readonly { readonly start: number; readonly end: number; readonly url: string }[];
}
export interface Pub98Publication {
	readonly version: '98' | '2000';
	/** In points. */
	readonly pageSize: { readonly width: number; readonly height: number };
	/** RRGGBB colours that `scheme` numbers refer to; undefined for one that is not understood. */
	readonly colorScheme: readonly (string | undefined)[];
	readonly pages: readonly Pub98Page[];
	readonly stories: readonly Pub98Story[];
	/** What the file can hold that this reader does not return. */
	readonly notRead: readonly string[];
}
