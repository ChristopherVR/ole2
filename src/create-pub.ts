/**
 * New, empty publications for the editing API.
 *
 * @module create-pub
 */

import { PptEditRefusal } from './ppt/edit/text-body.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { PubDocument } from './pub-document.js';
import { buildPublication, type CreatePubOptions } from './pub/create.js';

export type { CreatePubOptions } from './pub/create.js';

/** A publication with one empty page and one empty master page. */
export function createPub(options: CreatePubOptions = {}): PubDocument {
	try {
		return new PubDocument(buildPublication(options));
	} catch (error) {
		if (error instanceof PptEditRefusal) throw new UnsupportedOle2EditError(error.message);
		throw error;
	}
}
