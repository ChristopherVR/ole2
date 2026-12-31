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
	/** Pages on which the order of the lines is known, or all of them. */
	readonly ordered: 'all' | Set<number>;
	/** The last word on each connector: undefined where the path is Visio's. */
	readonly routes: Map<string, VsdSimpleRoute | undefined>;
}

let session: Session | undefined;

/** Run an edit, which may write simple routes if `mode` says so, and tell which it wrote. `document` is what the
 * order of lines is remembered for. */
export function withVsdRouting<T>(
	mode: VsdConnectorRouting,
	document: object,
	edit: () => T,
): { readonly result: T; readonly routes: Session['routes'] } {
	const outer = session;
	const routes: Session['routes'] = new Map();
	const known = lineOrders.get(document);
	const ordered = known === 'all' ? known : new Set(known);
	session = { simple: mode === 'simple', ordered, routes };
	try {
		const result = edit();
		lineOrders.set(document, ordered);
		return { result, routes };
	} finally {
		session = outer;
	}
}

export const allowsSimpleVsdRoutes = (): boolean => !!session?.simple;

/** For each document the pages on which Visio would know which line is in front of which. */
const lineOrders = new WeakMap<object, Session['ordered']>();

/** Note that a document was made here and not read from a file. */
export const markNewVsdDrawing = (document: object): void => void lineOrders.set(document, 'all');

/** Whether Visio draws jumps by the order of lines when it draws a line of this page again. It does so in a
 * new drawing. In a file that it opened it does so again once a connector of the page got another place in
 * that order. */
export const isVsdLineOrderKnown = (pageId: number): boolean =>
	!!session && (session.ordered === 'all' || session.ordered.has(pageId));

/** Note that a connector of this page got another place in the order. */
export function noteVsdLineOrder(pageId: number): void {
	if (session && session.ordered !== 'all') session.ordered.add(pageId);
}

export function reportVsdRoute(
	pageId: number,
	connectorId: number,
	reason: VsdSimpleRoute['reason'] | undefined,
): void {
	const route = reason && Object.freeze({ pageId, connectorId, reason });
	session?.routes.set(`${pageId}.${connectorId}`, route);
}
