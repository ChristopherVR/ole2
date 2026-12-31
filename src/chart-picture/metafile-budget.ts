/**
 * What playing one metafile may take. Metafiles inside it draw from the same
 * amounts, because a few bytes can ask for the same picture again and again.
 *
 * @module chart-picture/metafile-budget
 */

import type { Clip } from './metafile-clip.js';

export interface Cost {
	/** Shapes, texts and pictures. */
	steps: number;
	/** Points of outlines, and other work of about that size. */
	points: number;
	/** Pixels of pictures, counted each time they are read or drawn. */
	pixels: number;
	records: number;
}
const LIMITS: Readonly<Cost> = { steps: 50_000, points: 1_200_000, pixels: 1 << 26, records: 500_000 };
const MAX_DEPTH = 4;
/** Pixels that raster operations may look at. */
const MAX_WORK = 25_000_000;

export class Budget {
	readonly #left: Cost;
	/** What raster operations still may do while the outermost file is drawn. */
	readonly work: { left: number };
	private constructor(left: Cost, work: { left: number }, readonly depth: number) {
		[this.#left, this.work] = [left, work];
	}
	static full(): Budget {
		return new Budget({ ...LIMITS }, { left: MAX_WORK }, 0);
	}
	/** For a file in the file: the same amounts. Undefined when they are nested too deeply. */
	inner(): Budget | undefined {
		return this.depth < MAX_DEPTH ? new Budget(this.#left, this.work, this.depth + 1) : undefined;
	}
	spend(kind: keyof Cost, amount: number): void {
		this.#left[kind] -= amount;
		if (this.#left[kind] < 0) throw new RangeError(`The metafile holds too many ${kind}.`);
	}
	/** Give back what was counted twice. */
	refund(cost: Readonly<Cost>): void {
		for (const kind of ['steps', 'points', 'pixels'] as const) this.#left[kind] += cost[kind];
	}
	/** Allow raster operations as much as at the start. */
	renew(): void {
		this.work.left = MAX_WORK;
	}
}
/** Points of all outlines of a clip. */
export const sizeOfClip = (clip: Clip): number => clip?.reduce((sum, choice) => sum + choice.reduce((own, { points }) => own + points.length, 0), 0) ?? 0;
/** About how many bytes a drawing adds to a picture. */
export const bytesOf = ({ steps, points, pixels }: Readonly<Cost>): number => steps * 60 + points * 8 + pixels * 3;
