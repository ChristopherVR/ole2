/** Colour functions of ShapeSheet formulas. Hue, saturation and luminosity run from 0 to 240, with
 * the whole-number steps of the Windows colour dialog. */
export interface VsdRgb {
	readonly red: number;
	readonly green: number;
	readonly blue: number;
}
export type VsdHsl = readonly [hue: number, saturation: number, luminosity: number];

const RANGE = 240;
const FULL = 255;

export function hslOf({ red, green, blue }: VsdRgb): VsdHsl {
	const most = Math.max(red, green, blue);
	const least = Math.min(red, green, blue);
	const sum = most + least;
	const spread = most - least;
	const luminosity = Math.floor((sum * RANGE + FULL) / (2 * FULL));
	if (!spread) return [0, 0, luminosity];
	const base = luminosity <= RANGE / 2 ? sum : 2 * FULL - sum;
	const saturation = Math.floor((spread * RANGE + Math.floor(base / 2)) / base);
	const part = (value: number): number =>
		Math.floor(((most - value) * (RANGE / 6) + Math.floor(spread / 2)) / spread);
	let hue: number;
	if (red === most) hue = part(blue) - part(green);
	else if (green === most) hue = RANGE / 3 + part(red) - part(blue);
	else hue = (2 * RANGE) / 3 + part(green) - part(red);
	if (hue < 0) hue += RANGE;
	else if (hue > RANGE) hue -= RANGE;
	return [hue, saturation, luminosity];
}

export function rgbOf([hue, saturation, luminosity]: VsdHsl): VsdRgb {
	if (!saturation) {
		const value = Math.floor((luminosity * FULL + RANGE / 2) / RANGE);
		return { red: value, green: value, blue: value };
	}
	const high =
		luminosity <= RANGE / 2
			? Math.floor((luminosity * (RANGE + saturation) + RANGE / 2) / RANGE)
			: luminosity + saturation - Math.floor((luminosity * saturation + RANGE / 2) / RANGE);
	const low = 2 * luminosity - high;
	const channel = (offset: number): number => {
		let at = hue + offset;
		if (at < 0) at += RANGE;
		if (at > RANGE) at -= RANGE;
		let value = low;
		const slope = (steps: number): number =>
			low + Math.floor(((high - low) * steps + RANGE / 12) / (RANGE / 6));
		if (at < RANGE / 6) value = slope(at);
		else if (at < RANGE / 2) value = high;
		else if (at < (RANGE * 2) / 3) value = slope((RANGE * 2) / 3 - at);
		return Math.floor((value * FULL + RANGE / 2) / RANGE);
	};
	return { red: channel(RANGE / 3), green: channel(0), blue: channel(-RANGE / 3) };
}

export function shiftHsl(color: VsdRgb, saturation: number, luminosity: number): VsdRgb {
	const [h, s, l] = hslOf(color);
	const limit = (value: number): number => Math.max(0, Math.min(RANGE, value));
	// Within 100 steps of black or white the change is by percent of what is left.
	const room = Math.min(100, luminosity < 0 ? l : RANGE - l);
	const next = l + Math.trunc((luminosity * room) / 100);
	return rgbOf([h, s && limit(s + saturation), limit(next)]);
}

/** Scale the lightness of a colour toward white or black by a share, as Office themes do. Where a
 * channel comes out whole, Visio's own rounding errors can make it one less; the result is then
 * undefined. */
export function scaleLightness(
	color: VsdRgb,
	share: number,
	light: boolean,
): VsdRgb | undefined {
	const { red, green, blue } = color;
	if (!share) return color;
	const channels = [red / FULL, green / FULL, blue / FULL] as const;
	const most = Math.max(...channels);
	const least = Math.min(...channels);
	const spread = most - least;
	const middle = (most + least) / 2;
	const next = light ? middle * (1 - share) + share : middle * (1 - share);
	const saturation = spread ? spread / (1 - Math.abs(2 * middle - 1)) : 0;
	const reach = (1 - Math.abs(2 * next - 1)) * saturation;
	const exact = channels.map(
		(value) => (next - reach / 2 + (spread ? ((value - least) / spread) * reach : 0)) * FULL,
	);
	const unsure = (value: number): boolean => Math.abs(value - Math.round(value)) < 1e-6;
	if (share < 1 && exact.some(unsure)) return undefined;
	const [r, g, b] = exact.map((value) => Math.trunc(value + 1e-6)) as [number, number, number];
	return { red: r, green: g, blue: b };
}
