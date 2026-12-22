/**
 * New, empty Visio drawings for the editing API.
 *
 * @module create-vsd
 */

import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { buildVsdDrawing, type VsdCreateOptions } from './vsd-create.js';
import { VsdDocument } from './vsd-document.js';
import { VsdError } from './vsd-reader.js';

export type { VsdCreateOptions } from './vsd-create.js';

/** A version 11 drawing with one empty page, or the given pages. */
export function createVsd(options: VsdCreateOptions = {}): VsdDocument {
	try {
		return new VsdDocument(buildVsdDrawing(options));
	} catch (error) {
		if (error instanceof VsdError) throw new UnsupportedOle2EditError(error.reason);
		throw error;
	}
}
