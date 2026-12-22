import { UnsupportedOle2EditError } from '../ole2-document-error.js';

/** Stop an edit before anything is written. */
export function refusePub(reason: string): never {
	throw new UnsupportedOle2EditError(reason);
}
