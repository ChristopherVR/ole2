/**
 * The one-call text edit for texts of any length. It names a text like
 * `editPptSlideText`, which keeps the length, and writes it like the document model.
 *
 * @module legacy-ppt-text-replace
 */

import { PptDocument, type PptDocumentOptions } from './ppt-document.js';
import type { PptTextEditResult } from './legacy-ppt-text.js';

/** Replace one text of a slide. The input is returned as it was when the edit is not possible, with the reason. */
export function replacePptSlideText(
	input: Uint8Array,
	edit: { readonly slideIndex: number; readonly textIndex: number; readonly expectedText: string; readonly text: string },
	options: PptDocumentOptions = {},
): PptTextEditResult {
	const { slideIndex, textIndex, expectedText, text } = edit;
	const reject = (reason: string): PptTextEditResult => ({ status: 'unsupported', bytes: input, reason });
	try {
		const document = new PptDocument(input, options);
		const target = document.slides[slideIndex]?.texts[textIndex];
		if (!target || target.text !== expectedText) return reject('Text location or expected text does not match');
		if (text === expectedText) return { status: 'unchanged', bytes: input };
		target.text = text;
		return { status: 'edited', bytes: new Uint8Array(document.serialize()) };
	} catch (error) {
		return reject(error instanceof Error ? error.message : 'Malformed PPT');
	}
}
