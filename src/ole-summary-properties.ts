import { FMTID_SUMMARY_INFORMATION, type OlePropertyValue } from './ole-property-types.js';
import { editOlePropertySets, readOlePropertySets } from './ole-property-sets.js';

/** MS-OLEPS SummaryInformation, shared by legacy Office applications.
 * https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-oleps/f7933d28-2cc4-4b36-bc23-8861cbcd37c4
 */
export const SUMMARY_STREAM_NAME = '\u0005SummaryInformation';
export const SUMMARY_TEXT_PROPERTIES = {
	title: 2,
	subject: 3,
	author: 4,
	keywords: 5,
	comments: 6,
	template: 7,
	lastAuthor: 8,
	revision: 9,
	application: 18,
} as const;
export type SummaryTextProperty = keyof typeof SUMMARY_TEXT_PROPERTIES;
export type SummaryProperties = Partial<Record<SummaryTextProperty, string>>;

function summaryValues(bytes: Uint8Array): Map<number, OlePropertyValue> | undefined {
	const set = readOlePropertySets(bytes)?.propertySets.find((item) => item.fmtid === FMTID_SUMMARY_INFORMATION);
	return set?.codePage === undefined ? undefined : new Map(set.properties.map((item) => [item.id, item.value]));
}

/** Read text metadata from a raw SummaryInformation stream. Text in unsupported code pages is omitted. */
export function readSummaryProperties(bytes: Uint8Array): SummaryProperties | undefined {
	const values = summaryValues(bytes);
	if (!values) return;
	const result: SummaryProperties = {};
	for (const [key, id] of Object.entries(SUMMARY_TEXT_PROPERTIES)) {
		const value = values.get(id);
		if (value?.type === 'lpstr' || value?.type === 'lpwstr') result[key as SummaryTextProperty] = value.value;
	}
	return result;
}

/** Set a text property in a raw SummaryInformation stream. A value that fits
 * its slot changes only that slot; a longer or missing one is added by moving
 * the other properties unchanged. Returns original bytes for malformed
 * streams, unchanged values and values that cannot be stored.
 */
export function writeSummaryTextProperty(
	bytes: Uint8Array,
	key: SummaryTextProperty,
	value: string,
): Uint8Array {
	const values = summaryValues(bytes), id = SUMMARY_TEXT_PROPERTIES[key];
	if (!values) return bytes;
	const current = values.get(id);
	// Never overwrite a value this package could not read.
	if (current && ((current.type !== 'lpstr' && current.type !== 'lpwstr') || current.value === value)) return bytes;
	return editOlePropertySets(bytes, [
		{ fmtid: FMTID_SUMMARY_INFORMATION, id, value: { type: current?.type ?? 'lpstr', value } as OlePropertyValue },
	]).bytes;
}
