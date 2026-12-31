/**
 * What a layout of a Design Gallery object says: parts from back to front, with
 * their places in points at the size Publisher starts with, and their looks.
 *
 * @module pub/design-types
 */

import type { LineArt } from './design-line-art.js';
import type { PubFormControlChange, PubFormControlType } from './form-controls.js';
import type { PubCharacterChange, PubParagraphChange } from './text-format.js';

/** Number of a colour in the scheme of the publication, its value, or a part of a scheme colour in white or in black. */
export type DesignColor = number | string | readonly [scheme: number, part: number] | readonly [scheme: number, part: number, into: 'black'];
/** Width in points, and colour. */
export type DesignLine = readonly [number, DesignColor];
export type DesignFrame = readonly [x: number, y: number, width: number, height: number];
/** Letters of the first paragraph, and of the others if they differ. */
/** Letters, whose colour can be a part of a scheme colour. */
export type DesignFont = Omit<PubCharacterChange, 'color'> & { readonly color?: { readonly scheme: number } | { readonly rgb: string } | { readonly mix: Exclude<DesignColor, number | string> } };
export interface DesignText {
	/** Text of a new part. */
	readonly sample: string;
	readonly font: DesignFont;
	readonly align?: 'left' | 'center' | 'right';
	readonly paragraph?: PubParagraphChange;
	/** Words at the start whose letters are bold, unlike the rest of the line. */
	readonly boldStart?: string;
	/** Look of all paragraphs after the first. */
	readonly rest?: { readonly font: DesignFont; readonly paragraph?: PubParagraphChange };
	/** Left, top, right and bottom; 2.85 points if left out. */
	readonly margins?: readonly [number, number, number, number];
	readonly fit?: 'bestFit' | 'shrink' | 'none';
	readonly anchor?: 'middle' | 'bottom';
	readonly vertical?: boolean;
}
/** A picture of the gallery. It is not in this library: the caller has to supply it. */
export interface DesignPicture {
	/** Name of the file it comes from, in capitals. */
	readonly file: string;
	/** Left, top, right and bottom. */
	readonly crop?: readonly [number, number, number, number];
	readonly recolor?: DesignColor;
	readonly gray?: boolean;
	/** Only an example of what the user puts there, so the place can be empty. */
	readonly example?: boolean;
}
export interface DesignCell {
	readonly fill?: DesignColor;
	readonly font: DesignFont;
	readonly align?: 'center' | 'right';
	readonly paragraph?: PubParagraphChange;
	readonly anchor?: 'middle' | 'bottom';
}
type Edges = 'left' | 'top' | 'right' | 'bottom' | 'across' | 'down';
/** Lines around the table, and across and down in it. `First` is for the first row, and the line under it, if they differ. */
export type DesignEdges = { readonly [K in Edges]?: DesignLine } & { readonly [K in 'leftFirst' | 'rightFirst' | 'downFirst' | 'underFirst']?: DesignLine | null };
export interface DesignTable {
	/** Widths in points; the last one is for all columns that follow. */
	readonly columns: readonly number[];
	/** Height of the first row, and of the others if it differs. */
	readonly rows: readonly [first: number, other?: number];
	/** Heights of the weeks of a month with five of them, where they are not all alike. */
	readonly weeks?: readonly [number, number, number, number, number];
	/** Look of the first row, if it has one of its own. */
	readonly first?: DesignCell;
	/** Look of the other rows by column; the last one is for all columns that follow. */
	readonly body: readonly DesignCell[];
	/** What the letters of the first six days in the first week of a calendar have in place of those of `body`. */
	readonly firstDays?: DesignFont;
	/** One for the table, or one for each column. */
	readonly lines?: DesignEdges | readonly DesignEdges[];
	/** Rows of a new table and what each of them says; a calendar makes its own. */
	readonly texts?: readonly [count: number, ...texts: string[]];
}
export interface DesignPart {
	readonly fill?: DesignColor;
	/** Degrees, or `shape` for one from the outline to the middle, and places from 0 to 1 with their colours. The first one is where Publisher starts. */
	readonly gradient?: readonly [angle: number | 'shape', ...stops: (readonly [number, DesignColor])[]];
	readonly line?: DesignLine;
	readonly dash?: 'systemDot';
	/** Lines of the left, top, right and bottom side, in place of `line`. */
	readonly sides?: readonly [DesignLine | null, DesignLine | null, DesignLine | null, DesignLine | null];
	/** Border art of straight lines by its name in Publisher, its width, and a colour unless it has its own. */
	readonly art?: readonly [name: LineArt, width: number, color?: DesignColor];
	/** Degrees clockwise. */
	readonly turn?: number;
	/** Upside down. */
	readonly flip?: boolean;
	/** Left and right exchanged. */
	readonly mirror?: boolean;
	readonly adjust?: readonly (number | undefined)[];
	/** Unless the page wraps around the frame of a text and the outline of any other shape. */
	readonly wrap?: 'none' | 'square' | 'through';
	readonly text?: DesignText;
	readonly picture?: DesignPicture;
	/** Shapes of a group, in the coordinates of the design before the group is turned. */
	readonly parts?: readonly DesignRow[];
	/** What makes the group an object of the gallery itself: its wizard, and options beside the first one. */
	readonly wizard?: readonly [wizardId: number, ...options: (readonly [id: number, value: number])[]];
	/** The part is another object of the gallery. */
	readonly design?: readonly [wizardId: number, design: number];
	readonly table?: DesignTable;
	readonly control?: PubFormControlChange & { readonly type: PubFormControlType };
	/** Page that a click leads to. */
	readonly link?: 'first';
}
/**
 * Tag, or tag and instance, the form, its place, and its look. From back to front. Tag 0 is
 * a text without a part, as the name of the business.
 */
export type DesignRow = readonly [part: number | readonly [number, number], form: string, frame: DesignFrame, look?: DesignPart];
/** A design with other choices than the ones it starts with. */
export interface DesignVariant {
	readonly design: number;
	/** The options that make it. All others that variants of the design name are not chosen. */
	readonly options: readonly (readonly [id: number, value: number])[];
	readonly size: readonly [width: number, height: number];
	readonly rows: readonly DesignRow[];
}
export interface DesignLayouts {
	/** Options that say which design it is, with their values for each of them; one that is not stored is left out. */
	readonly options: readonly (readonly (readonly [id: number, value: number])[] | undefined)[];
	readonly sizes: readonly (readonly [width: number, height: number] | undefined)[];
	/** Undefined for a number that the gallery has no design for. */
	readonly designs: readonly (readonly DesignRow[] | undefined)[];
	/** Designs, from 1, on a white ground. The others have none. */
	readonly white?: readonly number[] | 'all';
	/** Where the ground is in the whole object, in parts of its width and height, by design. Unless it is listed, it is all of it. */
	readonly grounds?: Readonly<Record<number, DesignFrame>>;
	/** Options beside the design that Publisher gives a new object. */
	readonly beside?: readonly (readonly [id: number, value: number])[];
	/** Letters keep their size when the group is stretched. */
	readonly lettersStay?: boolean;
	readonly variants?: readonly DesignVariant[];
}
