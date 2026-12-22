/**
 * Settings of colour scales, data bars, icon sets and top/bottom rules: the
 * `rgbCT` part of a `CF12` record (MS-XLS 2.4.43).
 *
 * @module legacy-excel-condition-visuals
 */
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { EncodedColor, XlsColorInput } from './legacy-excel-style-editor.js';
import type { ByteReader } from './legacy-excel-workbook-records.js';
import { paletteColor } from './legacy-excel-workbook-styles.js';
import type {
	XlsColor,
	XlsConditionalRule,
	XlsConditionValue,
	XlsIconSet,
} from './legacy-excel-workbook-types.js';

/** By `iIconSet`; the leading digit is the number of icons. */
export const XLS_ICON_SETS: readonly XlsIconSet[] = [
	'3Arrows',
	'3ArrowsGray',
	'3Flags',
	'3TrafficLights1',
	'3TrafficLights2',
	'3Signs',
	'3Symbols',
	'3Symbols2',
	'4Arrows',
	'4ArrowsGray',
	'4RedToBlack',
	'4Rating',
	'4TrafficLights',
	'5Arrows',
	'5ArrowsGray',
	'5Rating',
	'5Quarters',
];
/** `cfvoType` by name. */
const VALUE_TYPES: Readonly<Record<XlsConditionValue['type'], number>> = {
	number: 1,
	min: 2,
	max: 3,
	percent: 4,
	percentile: 5,
	formula: 7,
};
const COLOR_SCALE = 3;
const DATA_BAR = 4;
const TOP = 5;
const ICON_SET = 6;

export type XlsVisualSettings = Pick<
	XlsConditionalRule,
	'colorScale' | 'dataBar' | 'iconSet' | 'top10'
>;

/** `CFColor`: like `FullColorExt`, with wider fields. */
function readColor(r: ByteReader, palette: readonly string[]): XlsColor {
	const type = r.u32();
	const value = r.u32();
	const tint = Math.round(r.f64() * 1e6) / 1e6;
	const color: XlsColor =
		type === 1
			? paletteColor(value, palette)
			: type === 2
				? {
						rgb: [0, 8, 16]
							.map((shift) => ((value >>> shift) & 0xff).toString(16).padStart(2, '0'))
							.join('')
							.toUpperCase(),
					}
				: type === 3
					? { theme: value }
					: { auto: true };
	return tint ? { ...color, tint } : color;
}

/** `CFVO` (MS-XLS 2.5.36). */
function readValue(
	r: ByteReader,
	formula: (rgce: Uint8Array) => string | undefined,
): XlsConditionValue {
	const code = r.u8();
	const names = Object.keys(VALUE_TYPES) as XlsConditionValue['type'][];
	const type = names.find((name) => VALUE_TYPES[name] === code) ?? 'number';
	const size = r.u16();
	if (size) {
		const text = formula(r.bytes.subarray(r.pos, r.pos + size));
		r.skip(size);
		return { type, ...(text === undefined ? {} : { formula: text }) };
	}
	return type === 'min' || type === 'max' ? { type } : { type, value: r.f64() };
}

export function readVisuals(
	r: ByteReader,
	type: number,
	palette: readonly string[],
	formula: (rgce: Uint8Array) => string | undefined,
): XlsVisualSettings {
	// Every variant starts with two unused bytes (or a size) and a reserved one.
	r.skip(3);
	if (type === COLOR_SCALE) {
		const count = Math.min(r.u8(), 3);
		r.skip(2);
		const points = Array.from({ length: count }, () => {
			const at = readValue(r, formula);
			r.skip(8);
			return at;
		});
		return {
			colorScale: points.map((at) => {
				r.skip(8);
				return { at, color: readColor(r, palette) };
			}),
		};
	}
	if (type === DATA_BAR) {
		const flags = r.u8();
		const minLength = r.u8();
		const maxLength = r.u8();
		return {
			dataBar: {
				color: readColor(r, palette),
				min: readValue(r, formula),
				max: readValue(r, formula),
				// The name of this bit in the specification, fShowValue, is the opposite.
				showValue: !(flags & 2),
				rightToLeft: (flags & 1) !== 0,
				minLength,
				maxLength,
			},
		};
	}
	if (type === ICON_SET) {
		const count = Math.min(r.u8(), 5);
		const icons = XLS_ICON_SETS[r.u8()];
		const flags = r.u8();
		if (!icons) return {};
		const steps = Array.from({ length: count }, () => {
			const at = readValue(r, formula);
			const orEqual = r.u8() !== 0;
			r.skip(4);
			return { at, orEqual };
		});
		return {
			iconSet: { icons, showValue: !(flags & 1), reverse: (flags & 4) !== 0, thresholds: steps.slice(1) },
		};
	}
	return type === TOP ? readTop(r) : {};
}

/** The flags and count that `CFFilter` and `CFExFilterParams` share. */
export function readTop(r: ByteReader): XlsVisualSettings {
	const flags = r.u8();
	return { top10: { rank: r.u16(), percent: (flags & 2) !== 0, bottom: !(flags & 1) } };
}

interface VisualContext {
	color(input: XlsColorInput): EncodedColor;
	/** Tokens of a formula without relative references. */
	formula(text: string): Uint8Array;
}

const whole = (value: number, low: number, high: number): number =>
	Number.isInteger(value) && value >= low && value <= high ? value : refuse('invalid-rule');

function writeColor(out: ByteWriter, input: XlsColorInput, context: VisualContext): void {
	if (!input || typeof input !== 'object' || input.auto) refuse('invalid-rule');
	const { index, full } = context.color(input);
	if (!full) {
		out.u32(1).u32(index).f64(input.tint ?? 0);
		return;
	}
	const view = viewOf(full);
	out.u32(view.getUint16(0, true)).u32(view.getUint32(4, true)).f64(input.tint ?? 0);
}

function writeValue(out: ByteWriter, input: XlsConditionValue, context: VisualContext): void {
	const code = input && typeof input === 'object' ? VALUE_TYPES[input.type] : undefined;
	if (!code) refuse('invalid-rule');
	out.u8(code);
	const fixed = input.type === 'min' || input.type === 'max';
	if (fixed && (input.value !== undefined || input.formula !== undefined)) refuse('invalid-rule');
	if (fixed) out.u16(0);
	else if (input.formula !== undefined) {
		if (input.value !== undefined) refuse('invalid-rule');
		const rgce = context.formula(input.formula);
		out.u16(rgce.length).bytes(rgce);
	} else {
		const { value } = input;
		if (typeof value !== 'number' || !Number.isFinite(value) || input.type === 'formula')
			refuse('invalid-rule');
		if (input.type.startsWith('percent') && (value < 0 || value > 100)) refuse('invalid-rule');
		out.u16(0).f64(value);
	}
}

/** `CFExFilterParams` of a top/bottom rule. */
export function topParameters({ rank, percent, bottom }: NonNullable<XlsConditionalRule['top10']>): Uint8Array {
	return new ByteWriter()
		.u8((bottom ? 0 : 1) | (percent ? 2 : 0))
		.u16(whole(rank, 1, percent ? 100 : 1000))
		.done();
}

export function writeVisuals(rule: XlsVisualSettings & { type: string }, context: VisualContext): Uint8Array {
	const out = new ByteWriter();
	const { colorScale, dataBar, iconSet, top10 } = rule;
	if (rule.type === 'colorScale' && Array.isArray(colorScale)) {
		const { length } = colorScale;
		if (length !== 2 && length !== 3) refuse('invalid-rule');
		out.u16(0).u8(0).u8(length).u8(length).u8(3);
		colorScale.forEach((point, i) => {
			// Only the ends can be the smallest and largest value.
			if (i > 0 && point.at?.type === 'min') refuse('invalid-rule');
			if (i < length - 1 && point.at?.type === 'max') refuse('invalid-rule');
			writeValue(out, point.at, context);
			out.f64(i / (length - 1));
		});
		colorScale.forEach((point, i) => {
			out.f64(i / (length - 1));
			writeColor(out, point.color, context);
		});
	} else if (rule.type === 'dataBar' && dataBar) {
		const low = whole(dataBar.minLength ?? 0, 0, 99);
		const high = whole(dataBar.maxLength ?? 100, low + 1, 100);
		const { min = { type: 'min' }, max = { type: 'max' } } = dataBar;
		if (min.type === 'max' || max.type === 'min') refuse('invalid-rule');
		out
			.u16(0)
			.u8(0)
			.u8((dataBar.rightToLeft ? 1 : 0) | (dataBar.showValue === false ? 2 : 0))
			.u8(low)
			.u8(high);
		writeColor(out, dataBar.color, context);
		writeValue(out, min, context);
		writeValue(out, max, context);
	} else if (rule.type === 'iconSet' && iconSet) {
		const set = XLS_ICON_SETS.indexOf(iconSet.icons);
		if (set < 0) refuse('invalid-rule');
		const count = Number(iconSet.icons[0]);
		const steps =
			iconSet.thresholds ??
			Array.from({ length: count - 1 }, (_, i) => ({
				at: { type: 'percent' as const, value: Math.round((100 * (i + 1)) / count) },
				orEqual: true,
			}));
		if (!Array.isArray(steps) || steps.length !== count - 1) refuse('invalid-rule');
		out
			.u16(0)
			.u8(0)
			.u8(count)
			.u8(set)
			.u8((iconSet.showValue === false ? 1 : 0) | (iconSet.reverse ? 4 : 0));
		for (const { at, orEqual } of [{ at: { type: 'percent', value: 0 } as const, orEqual: true }, ...steps]) {
			if (at?.type === 'min' || at?.type === 'max') refuse('invalid-rule');
			writeValue(out, at, context);
			out.u8(orEqual === false ? 0 : 1).u32(0);
		}
	} else if (rule.type === 'top10' && top10) {
		out.u16(4).u8(0).bytes(topParameters(top10));
	} else refuse('invalid-rule');
	return out.done();
}
