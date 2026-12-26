/** What edits do with a connector whose path in Visio is not known. */

export type VsdConnectorRouting = 'exact' | 'simple';

/** A connector that got a path of this library's own choice. */
export interface VsdSimpleRoute {
	readonly pageId: number;
	readonly connectorId: number;
	/** Why Visio's path is not known, as the refusal would say. */
	readonly reason: 'glued-connector' | 'obstructed-connector';
}

interface Session {
	readonly simple: boolean;
	readonly isNew: boolean;
	/** The last word on each connector: undefined where the path is Visio's. */
	readonly routes: Map<string, VsdSimpleRoute | undefined>;
}

let session: Session | undefined;

/** Run an edit, which may write simple routes if `mode` says so, and tell which it wrote. `isNew` is true for a
 * drawing that was not read from a file. */
export function withVsdRouting<T>(
	mode: VsdConnectorRouting,
	isNew: boolean,
	edit: () => T,
): { readonly result: T; readonly routes: Session['routes'] } {
	const outer = session;
	const routes: Session['routes'] = new Map();
	session = { simple: mode === 'simple', isNew, routes };
	try {
		return { result: edit(), routes };
	} finally {
		session = outer;
	}
}

export const allowsSimpleVsdRoutes = (): boolean => !!session?.simple;

const newDrawings = new WeakSet<object>();

/** Note that a document was made here and not read from a file. */
export const markNewVsdDrawing = (document: object): void => void newDrawings.add(document);
export const isMarkedNewVsdDrawing = (document: object): boolean => newDrawings.has(document);

/** Whether the edit is of a drawing that was not read from a file. In those Visio knows which line is in
 * front of which; in a file that it opened or saved it does not draw jumps by that order again. */
export const isNewVsdDrawing = (): boolean => !!session?.isNew;

export function reportVsdRoute(
	pageId: number,
	connectorId: number,
	reason: VsdSimpleRoute['reason'] | undefined,
): void {
	const route = reason && Object.freeze({ pageId, connectorId, reason });
	session?.routes.set(`${pageId}.${connectorId}`, route);
}
