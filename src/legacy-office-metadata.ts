import { editOleDocumentProperties } from './ole-document-properties.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { readSummaryProperties, SUMMARY_STREAM_NAME, writeSummaryTextProperty } from './ole-summary-properties.js';
import type { SummaryProperties, SummaryTextProperty } from './ole-summary-properties.js';

function summaryStream(bytes: Uint8Array): Uint8Array | undefined {
	return readCompoundFileStream(bytes, [SUMMARY_STREAM_NAME]);
}

/** Read standard document text metadata, when present. Does not interpret application content. */
export function readLegacyOfficeMetadata(bytes: Uint8Array): SummaryProperties | undefined {
	const stream = summaryStream(bytes);
	return stream && readSummaryProperties(stream);
}

/** Set one root-level text property, preserving the rest of the compound file.
 * Applies to legacy DOC/XLS/PPT/VSD/PUB containers. A missing property is
 * added, and a missing SummaryInformation stream is created by a canonical
 * container rebuild. Returns the exact original input for refused edits; use
 * `editOleDocumentProperties` to get the reason.
 */
export function writeLegacyOfficeMetadata(
	bytes: Uint8Array,
	key: SummaryTextProperty,
	value: string,
): Uint8Array {
	const stream = summaryStream(bytes);
	if (stream?.length) {
		const replacement = writeSummaryTextProperty(stream, key, value);
		if (replacement === stream) return bytes;
	}
	return editOleDocumentProperties(bytes, [{ builtIn: key, value }]).bytes;
}
