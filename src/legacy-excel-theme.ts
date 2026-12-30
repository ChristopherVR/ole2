/**
 * Colours of the theme of a workbook, from its `Theme` record ([MS-XLS] 2.4.326).
 *
 * @module legacy-excel-theme
 */
import { child, elements, attribute, parseXml } from './ppt/ooxml/xml.js';
import { ZipPackage } from './ppt/ooxml/zip.js';

export const THEME_NAMES = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const;
/** Colours of Office 2007, which a workbook without a theme of its own has. */
export const DEFAULT_THEME: readonly string[] = ['000000', 'FFFFFF', '1F497D', 'EEECE1', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
const MAX_THEME = 1 << 20;

/** `parts` are the data of the record and of those that continue it, without their headers. */
export function themeColors(parts: readonly Uint8Array[]): readonly string[] {
	const data = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		data.set(part, at);
		at += part.length;
	}
	// The version of the default theme comes without a package when the workbook has that theme.
	if (data.length < 8 || data[4] !== 0x50 || data[5] !== 0x4b || data.length > MAX_THEME) return DEFAULT_THEME;
	try {
		const zip = new ZipPackage(data.subarray(4));
		const name = zip.names.find((item) => /^theme\/theme\/theme\d*\.xml$/.test(item));
		const file = name && zip.read(name);
		if (!file) return DEFAULT_THEME;
		const scheme = child(child(parseXml(new TextDecoder().decode(file)).root, 'a:themeElements'), 'a:clrScheme');
		return THEME_NAMES.map((key, i) => {
			const found = child(scheme, `a:${key}`);
			const color = found && elements(found)[0];
			const value = color && (attribute(color, 'lastClr') ?? attribute(color, 'val'));
			return value && /^[\da-f]{6}$/i.test(value) ? value.toUpperCase() : DEFAULT_THEME[i]!;
		});
	} catch {
		return DEFAULT_THEME;
	}
}

const THEME = 0x0896;
const GOES_ON = 0x087f;
const CONTINUE = 0x003c;
/** Colours of the theme among the records of a workbook; undefined in files of Excel 2003 and before. */
export function themeIn(records: readonly { op: number; data: Uint8Array }[]): readonly string[] | undefined {
	const start = records.findIndex(({ op }) => op === THEME);
	if (start < 0) return undefined;
	const parts: Uint8Array[] = [];
	for (let at = start; at < records.length; at++) {
		const { op, data } = records[at]!;
		if (at > start && op !== GOES_ON && op !== CONTINUE) break;
		// Records of their own repeat a header.
		parts.push(op === CONTINUE ? data : data.subarray(12));
	}
	return themeColors(parts);
}
