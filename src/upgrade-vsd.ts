/**
 * Drawings of Visio 2 to 2002 as editable drawings of the format of Visio 2003 to 2010.
 *
 * @module upgrade-vsd
 */

import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { VsdDocument } from './vsd-document.js';
import { VsdError } from './vsd-reader.js';
import { upgradeVsdDrawing } from './vsd-upgrade.js';

export interface VsdUpgradeResult {
	/** The new drawing; the old bytes are not changed. */
	readonly document: VsdDocument;
	/** What the old file holds that the new drawing does not, or shows differently. */
	readonly lost: readonly string[];
}

/** Write the content of a drawing of version 2 to 6 into version 11, which this library can edit. */
export function upgradeVsd(bytes: Uint8Array): VsdUpgradeResult {
	try {
		const { bytes: next, lost } = upgradeVsdDrawing(bytes);
		return Object.freeze({ document: new VsdDocument(next), lost: Object.freeze(lost) });
	} catch (error) {
		if (error instanceof VsdError) throw new UnsupportedOle2EditError(error.reason);
		throw error;
	}
}
