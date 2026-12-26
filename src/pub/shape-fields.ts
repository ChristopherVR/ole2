/**
 * Field numbers of shape objects in the Contents stream.
 *
 * @module pub/shape-fields
 */

export const SHAPE = {
	placed: 3, wrap: 4, wrapSide: 5, borderArt: 9, autoDistance: 0x12, groupCount: 0x14, group: 0x15, story: 0x27, order: 0x28, orientation: 0x34, anchor: 0x35, picture: 0x3a, ole: 0x3b,
	/** Column of the merge list that a picture shows, counted from 1. */
	mergeColumn: 0x4a,
	controlKind: 0x51, controlSettings: 0x52,
	/** Shapes that the text of this frame runs around. */
	wrapped: 0x47,
	/** Which part of a design the shape is, and what a group from the Design Gallery remembers. */
	part: 0x0c, wizard: 0x5c, wizardMark: 0x5d, wizardMade: 0xac,
	rows: 0x66, columns: 0x67, tableWidth: 0x68, tableHeight: 0x69, cells: 0x6b, grid: 0x6d, width: 0xaa, height: 0xab,
} as const;
/** A set of web navigation bars, which look alike and list the same pages. The object has one field for each set. */
export const BAR_SET = { name: 1, count: 4, bars: 5 } as const;
