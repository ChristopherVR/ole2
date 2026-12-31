/**
 * Shapes that belong to a line of text and stand at the left or right side below it.
 *
 * @module pub/text-sides
 */
import type { Span } from './text-flow.js';
import type { ShapeInsert } from './text-inserts.js';
import { NARROWEST } from './text-wrap.js';

const CLOSE = 0.01;

/** The shapes at the sides of one area. A shape waits until the line that it can stand beside. */
export class SideShapes {
	#placed: (Span & { readonly bottom: number; readonly wide: boolean })[] = [];
	#waiting: ShapeInsert[] = [];
	/** Height that a shape takes from the top of the line below its own. */
	static height({ height, gap }: ShapeInsert): number {
		return height + gap.top + gap.bottom;
	}
	/** A new area begins; what still waits goes along. */
	clear(): void {
		this.#placed = [];
	}
	add(shapes: readonly ShapeInsert[]): void {
		this.#waiting.push(...shapes);
	}
	get waits(): boolean {
		return this.#waiting.length > 0;
	}
	/** Lowest edge of the shapes in this area. */
	get bottom(): number {
		return Math.max(0, ...this.#placed.map((shape) => shape.bottom));
	}
	/** Whether a shape is beside or below this height. */
	reaches(top: number): boolean {
		return this.bottom > top + CLOSE;
	}
	/** Whether a shape at the left that is wider than the lines is beside or below this height. */
	isWide(top: number): boolean {
		return this.#placed.some((shape) => shape.wide && shape.bottom > top + CLOSE);
	}
	/** Parts of a line that no shape covers. */
	#parts(whole: Span, top: number): Span[] {
		let parts: Span[] = [whole];
		for (const box of this.#placed) {
			if (box.bottom <= top + CLOSE) continue;
			parts = parts.flatMap((part) => (box.right <= part.left || box.left >= part.right ? [part] : [{ left: part.left, right: box.left }, { left: box.right, right: part.right }].filter((item) => item.right > item.left)));
		}
		return parts;
	}
	/** Place the shapes that wait, at the top of a line that is `width` wide. */
	place(top: number, width: number): void {
		while (this.#waiting.length) {
			const shape = this.#waiting[0]!;
			const whole = { left: 0, right: width };
			const parts = this.reaches(top) ? this.#parts(whole, top) : [whole];
			const fitting = parts.filter(({ left, right }) => shape.width <= right - left + CLOSE);
			const part = this.reaches(top) ? fitting.at(shape.side === 'left' ? 0 : -1) : whole;
			if (!part) return;
			this.#waiting.shift();
			const left = shape.side === 'left' ? part.left : part.right - shape.width;
			this.#placed.push({ left: left - shape.gap.left, right: left + shape.width + shape.gap.right, bottom: top + SideShapes.height(shape), wide: shape.side === 'left' && shape.width > width + CLOSE });
		}
	}
	/** What the shapes leave of the free parts of a line. */
	free(spans: readonly Span[], top: number): readonly Span[] {
		if (!this.reaches(top)) return spans;
		return spans.flatMap((span) => this.#parts(span, top)).filter(({ left, right }) => right - left >= NARROWEST);
	}
}
