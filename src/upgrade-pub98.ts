/**
 * Publisher 98 and 2000 files as editable publications of the current format.
 *
 * @module upgrade-pub98
 */

import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { PubDocument } from './pub-document.js';
import { PubFormatError, readPublisher98 } from './pub/publisher98.js';
import { refusePub } from './pub/refusal.js';
import { upgradePublication } from './pub/upgrade98.js';

export interface PubUpgradeResult {
	/** The new publication; the old bytes are not changed. */
	readonly document: PubDocument;
	/** What the old file holds that the new publication does not, or shows differently. */
	readonly lost: readonly string[];
}

/**
 * Write the content of a Publisher 98 or 2000 file into the format of
 * Publisher 2002 and later, which this library can edit.
 */
export function upgradePublisher98(bytes: Uint8Array): PubUpgradeResult {
	try {
		const publication = readPublisher98(bytes) ?? refusePub('The file is not a Publisher 98 or 2000 publication');
		const text = readCompoundFileStream(bytes, ['Quill', 'QuillSub', 'CONTENTS'])!;
		const upgraded = upgradePublication(bytes, publication, text);
		return Object.freeze({ document: new PubDocument(upgraded.bytes), lost: Object.freeze(upgraded.lost) });
	} catch (error) {
		if (error instanceof PptEditRefusal || error instanceof PubFormatError) throw new UnsupportedOle2EditError(error.message);
		throw error;
	}
}
