/** Refusal raised by the DOC edit engine. `DocDocument` rethrows it as `UnsupportedOle2EditError`. */
export class DocEditRefusal extends Error {
	constructor(readonly reason: string) {
		super(reason);
		this.name = 'DocEditRefusal';
	}
}

/** Stop an edit with a machine-readable reason. */
export function refuse(reason: string): never {
	throw new DocEditRefusal(reason);
}
