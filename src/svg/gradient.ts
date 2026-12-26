/**
 * Linear and radial gradients: as rings and strips of one colour each, or as
 * a small bitmap where they are translucent.
 *
 * @module svg/gradient
 */

import type { EmfWriter, Rgb } from './emf-writer.js';
import { apply, cornersOf, invert, polygonOf, type Box, type Matrix, type Segment } from './geometry.js';
import { arc } from './values.js';

export interface Stop { readonly at: number; readonly rgb: Rgb; readonly alpha: number }
export interface Gradient {
	/** From the gradient's own space to the picture. Linear: from 0 to 1 along x. Radial: circles as given. */
	readonly matrix: Matrix;
	readonly circles?: { readonly from: readonly [x: number, y: number, r: number]; readonly to: readonly [x: number, y: number, r: number] };
	readonly spread: 'pad' | 'repeat' | 'reflect';
	/** At least one, in order. */
	readonly stops: readonly Stop[];
}

const MAX_STEPS = 6000, BITMAP = 256;
export const isOpaque = ({ stops }: Gradient): boolean => stops.every(({ alpha }) => alpha >= 0.998);

function colorAt({ stops, spread }: Gradient, t: number): Stop {
	if (spread === 'repeat') t -= Math.floor(t);
	else if (spread === 'reflect') { t = Math.abs(t) % 2; if (t > 1) t = 2 - t; }
	const next = stops.findIndex(({ at }) => at > t);
	if (next < 0) return stops[stops.length - 1]!;
	if (!next) return stops[0]!;
	const a = stops[next - 1]!, b = stops[next]!, part = (t - a.at) / (b.at - a.at), mix = (from: number, to: number): number => from + (to - from) * part;
	return { at: t, rgb: [Math.round(mix(a.rgb[0], b.rgb[0])), Math.round(mix(a.rgb[1], b.rgb[1])), Math.round(mix(a.rgb[2], b.rgb[2]))], alpha: mix(a.alpha, b.alpha) };
}

/** Position within the gradient of a point of its own space. */
function placeOf({ circles }: Gradient, x: number, y: number): number {
	if (!circles) return x;
	// The largest t whose circle runs through the point: |p - f - t (c - f)| = r0 + t (r1 - r0).
	const { from: [fx, fy, r0], to: [cx, cy, r1] } = circles, [dx, dy, dr, px, py] = [cx - fx, cy - fy, r1 - r0, x - fx, y - fy];
	const a = dx * dx + dy * dy - dr * dr, b = px * dx + py * dy + r0 * dr, c = px * px + py * py - r0 * r0;
	if (Math.abs(a) < 1e-12) return b ? c / (2 * b) : 0;
	const root = Math.sqrt(Math.max(0, b * b - a * c));
	return Math.max((b + root) / a, (b - root) / a);
}

/** Positions where the colour changes, with the colour from there on. */
function steps(gradient: Gradient, from: number, to: number, refuse: (what: string) => never): Stop[] {
	const { stops, spread } = gradient, out: Stop[] = [], pad = spread === 'pad';
	const first = pad ? 0 : Math.floor(from), last = pad ? 0 : Math.ceil(to) - 1;
	if (last - first > 500) refuse('a gradient that repeats more than 500 times');
	for (let period = first; period <= last; period++) {
		const mirrored = spread === 'reflect' && Math.abs(period % 2) === 1, list = mirrored ? [...stops].reverse().map((stop) => ({ ...stop, at: 1 - stop.at })) : stops;
		out.push({ ...list[0]!, at: period });
		for (let i = 1; i < list.length; i++) {
			const a = list[i - 1]!, b = list[i]!, count = b.at > a.at ? Math.max(...a.rgb.map((value, c) => Math.abs(value - b.rgb[c]!))) : 0;
			// Each colour in the middle of its part.
			for (let k = 0; k < count; k++) out.push({ at: period + a.at + ((b.at - a.at) * k) / count, alpha: 1, rgb: a.rgb.map((value, c) => Math.round(value + ((b.rgb[c]! - value) * (k + 0.5)) / count)) as unknown as Rgb });
			out.push({ ...b, at: period + b.at });
		}
	}
	if (out.length > MAX_STEPS) {
		const every = Math.ceil(out.length / MAX_STEPS);
		return out.filter((_, i) => i % every === 0);
	}
	return out;
}

/** Fill an area, which the clipping limits to the shape. */
export function drawGradient(writer: EmfWriter, gradient: Gradient, area: Box, opacity: number, refuse: (what: string) => never): void {
	const back = invert(gradient.matrix), { circles } = gradient;
	if (!back) return;
	const corners = cornersOf(area).map(([x, y]) => apply(back, x, y)), places = corners.map(([x, y]) => placeOf(gradient, x, y)), low = Math.min(...places), high = Math.max(...places);
	if (![low, high].every(Number.isFinite)) return;
	if (opacity < 0.998 || !isOpaque(gradient)) {
		const [w, h] = [area.right - area.left, area.bottom - area.top], line = !circles && (Math.abs(back[2]) * h < 1e-6 || Math.abs(back[0]) * w < 1e-6), size = Math.max(w, h);
		// A gradient along one side needs only one row or column.
		const columns = line && Math.abs(back[0]) * w < 1e-6 ? 1 : Math.max(1, line ? BITMAP : Math.ceil((BITMAP * w) / size)), rows = line && columns > 1 ? 1 : Math.max(1, line ? BITMAP : Math.ceil((BITMAP * h) / size));
		const rgba = new Uint8Array(columns * rows * 4);
		for (let y = 0; y < rows; y++)
			for (let x = 0; x < columns; x++) {
				const { rgb, alpha } = colorAt(gradient, placeOf(gradient, ...apply(back, area.left + ((x + 0.5) * w) / columns, area.top + ((y + 0.5) * h) / rows)));
				rgba.set([...rgb, Math.round(alpha * 255)], (y * columns + x) * 4);
			}
		writer.image(columns, rows, rgba, area, opacity);
		return;
	}
	const whole = polygonOf(cornersOf(area));
	if (!circles) {
		const across = corners.map(([, y]) => y), [near, far] = [Math.min(...across), Math.max(...across)], list = steps(gradient, low, high, refuse);
		writer.fill(whole, false, colorAt(gradient, low).rgb);
		// Every colour covers all that follows, so that no seams show between them.
		list.forEach(({ at, rgb }, i) => {
			if (at <= low || at >= high || list[i + 1]?.at === at) return;
			writer.fill(polygonOf(([[at, near], [high, near], [high, far], [at, far]] as const).map(([x, y]) => apply(gradient.matrix, x, y))), false, rgb);
		});
		return;
	}
	const { from, to } = circles, list = steps(gradient, 0, Math.max(high, 1), refuse);
	writer.fill(whole, false, colorAt(gradient, Math.max(high, 1)).rgb);
	for (let i = list.length - 1; i > 0; i--) {
		const { at } = list[i]!, [x, y, r] = [0, 1, 2].map((n) => from[n]! + (to[n]! - from[n]!) * at) as [number, number, number], inner = list[i - 1]!;
		if (inner.at === at || r <= 0) continue;
		const circle: Segment[] = [['M', x + r, y], ...arc(x + r, y, r, r, 0, false, true, x - r, y), ...arc(x - r, y, r, r, 0, false, true, x + r, y), ['Z']];
		writer.fill(circle.map((part): Segment => (part[0] === 'C' ? ['C', ...apply(gradient.matrix, part[1], part[2]), ...apply(gradient.matrix, part[3], part[4]), ...apply(gradient.matrix, part[5], part[6])] : part[0] === 'Z' ? part : [part[0], ...apply(gradient.matrix, part[1], part[2])])), false, inner.rgb);
	}
}
