/**
 * Properties of forms and controls that have one stored value each
 * ([MS-OFORMS] 2.5): how a value reads in the model, and how it is stored.
 *
 * @module vba-form-values
 */

import { VbaError } from './vba-limits.js';

export const invalid = (what: string): never => {
	throw new VbaError('invalid-form', what);
};

/** Points in the model are hundredths of a millimetre in the file. */
export const toMetric = (points: number): number => Math.round((points * 2540) / 72);
export const toPoints = (metric: number): number => Math.round((metric * 7200) / 2540) / 100;

/** One property of the model. */
export interface FormValueRule {
	/** Name of the stored value. */
	readonly field: string;
	readonly read: (stored: number | undefined) => unknown;
	/** The stored value; undefined when there is none. `old` is what is stored now. */
	readonly write: (value: unknown, name: string, old: number | undefined) => number | undefined;
}

export const MOUSE_POINTERS = {
	default: 0, arrow: 1, cross: 2, iBeam: 3, sizeNESW: 6, sizeNS: 7, sizeNWSE: 8, sizeWE: 9, upArrow: 10, hourglass: 11,
	noDrop: 12, appStarting: 13, help: 14, sizeAll: 15, custom: 99,
} as const;
export const EFFECTS = { flat: 0, raised: 1, sunken: 2, etched: 3, bump: 6 } as const;
export const BORDERS = { none: 0, single: 1 } as const;
export const SCROLL_BARS = { none: 0, horizontal: 1, vertical: 2, both: 3 } as const;
export const MATCH_ENTRIES = { firstLetter: 0, complete: 1, none: 2 } as const;
export const LIST_STYLES = { plain: 0, option: 1 } as const;
export const DROP_WHEN = { never: 0, focus: 1, always: 2 } as const;
export const DROP_STYLES = { plain: 0, arrow: 1, ellipsis: 2, reduce: 3 } as const;
export const MULTI_SELECT = { single: 0, multi: 1, extended: 2 } as const;
export const ORIENTATIONS = { auto: 0xffffffff, vertical: 0, horizontal: 1 } as const;
export const TAB_ORIENTATIONS = { top: 0, bottom: 1, left: 2, right: 3 } as const;
export const TAB_STYLES = { tabs: 0, buttons: 1, none: 2 } as const;
export const PICTURE_SIZE_MODES = { clip: 0, stretch: 1, zoom: 3 } as const;
export const PICTURE_ALIGNS = { topLeft: 0, topRight: 1, center: 2, bottomLeft: 3, bottomRight: 4 } as const;
export const CYCLES = { allForms: 0, currentForm: 2 } as const;
export const TRANSITIONS = {
	none: 0, coverUp: 1, coverRightUp: 2, coverRight: 3, coverRightDown: 4, coverDown: 5, coverLeftDown: 6, coverLeft: 7, coverLeftUp: 8,
	pushUp: 9, pushRight: 10, pushDown: 11, pushLeft: 12,
} as const;
/** Colours that follow the settings of Windows, with the names VBA gives them. */
const SYSTEM_COLORS = {
	scrollBars: 0, desktop: 1, activeTitleBar: 2, inactiveTitleBar: 3, menuBar: 4, windowBackground: 5, windowFrame: 6, menuText: 7, windowText: 8,
	titleBarText: 9, activeBorder: 10, inactiveBorder: 11, applicationWorkspace: 12, highlight: 13, highlightText: 14, buttonFace: 15,
	buttonShadow: 16, grayText: 17, buttonText: 18, inactiveCaptionText: 19, highlight3D: 20, darkShadow3D: 21, light3D: 22, infoText: 23, infoBackground: 24,
} as const;
export type VbaSystemColor = keyof typeof SYSTEM_COLORS;

/** A value of a list of names. A number that has no name reads as undefined, and stays. */
export const named = (field: string, names: Readonly<Record<string, number>>, fallback?: number): FormValueRule => ({
	field,
	read: (stored = fallback) => Object.keys(names).find((name) => names[name] === stored),
	write: (value, name) => (typeof value === 'string' && Object.hasOwn(names, value) ? names[value]! : invalid(`${name} must be one of ${Object.keys(names).join(', ')}`)),
});
export const whole = (field: string, fallback: number, low = -0x80000000, high = 0x7fffffff, bits = 32): FormValueRule => ({
	field,
	read: (stored = fallback) => (low < 0 ? (stored << (32 - bits)) >> (32 - bits) : stored),
	write: (value, name) => (Number.isInteger(value) && (value as number) >= low && (value as number) <= high ? (value as number) >>> 0 : invalid(`${name} must be a whole number from ${low} to ${high}`)),
});
export const length = (field: string): FormValueRule => ({
	field,
	read: (stored = 0) => toPoints(stored),
	write: (value, name) => (typeof value === 'number' && value >= 0 && value <= 7200 ? toMetric(value) || undefined : invalid(`${name} must lie between 0 and 7200 points`)),
});
/** RRGGBB, or the name of a colour of Windows; undefined for the usual one. */
export const color = (field: string): FormValueRule => ({
	field,
	read: (stored) => {
		if (stored === undefined) return undefined;
		if (stored >= 0x80000000) return Object.keys(SYSTEM_COLORS).find((name) => SYSTEM_COLORS[name as VbaSystemColor] === stored - 0x80000000);
		const hex = (shift: number): string => ((stored >>> shift) & 255).toString(16).padStart(2, '0');
		return (stored >>> 24) & ~2 ? undefined : (hex(0) + hex(8) + hex(16)).toUpperCase();
	},
	write: (value, name) => {
		if (typeof value === 'string' && Object.hasOwn(SYSTEM_COLORS, value)) return 0x80000000 + SYSTEM_COLORS[value as VbaSystemColor];
		if (typeof value !== 'string' || !/^[0-9a-f]{6}$/i.test(value)) return invalid(`${name} must be RRGGBB or the name of a system colour`);
		return Number.parseInt(value.replace(/(..)(..)(..)/, '$3$2$1'), 16);
	},
});
/** One character, or an empty string for none. */
export const character = (field: string): FormValueRule => ({
	field,
	read: (stored) => (stored ? String.fromCharCode(stored) : ''),
	write: (value, name) => (typeof value === 'string' && value.length < 2 ? value.charCodeAt(0) || undefined : invalid(`${name} must be one character`)),
});
const boolean = (value: unknown, name: string): boolean => (typeof value === 'boolean' ? value : invalid(`${name} must be true or false`));
/** A value that is only there when it is not the usual one. */
export const marked = (field: string, whenStored = true): FormValueRule => ({
	field,
	read: (stored) => (stored !== undefined) === whenStored,
	write: (value, name) => (boolean(value, name) === whenStored ? 1 : undefined),
});
/** One bit of a value; `fallback` is what holds while nothing is stored. */
export const bit = (field: string, mask: number, fallback: number, inverted = false): FormValueRule => ({
	field,
	read: (stored = fallback) => ((stored & mask) !== 0) !== inverted,
	write: (value, name, stored = fallback) => (boolean(value, name) === inverted ? stored & ~mask : stored | mask) >>> 0,
});

export const checkText = (value: unknown, name: string, most = 30000): string =>
	typeof value === 'string' && value.length <= most && !/[\0-\x08\x0b\x0c\x0e-\x1f]/.test(value) ? value : invalid(`${name} must be a string of at most ${most} characters without control characters`);
export const checkPoints = (value: unknown, name: string, low = -7200): number =>
	typeof value === 'number' && value >= low && value <= 7200 ? toMetric(value) : invalid(`${name} must lie between ${low} and 7200 points`);
