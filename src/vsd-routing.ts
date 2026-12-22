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
	/** The last word on each connector: undefined where the path is Visio's. */
	readonly routes: Map<string, VsdSimpleRoute | undefined>;
}

let session: Session | undefined;

/** Run an edit, which may write simple routes if `mode` says so, and tell which it wrote. */
export function withVsdRouting<T>(
	mode: VsdConnectorRouting,
	edit: () => T,
): { readonly result: T; readonly routes: Session['routes'] } {
	const outer = session;
	const routes: Session['routes'] = new Map();
	session = { simple: mode === 'simple', routes };
	try {
		return { result: edit(), routes };
	} finally {
		session = outer;
	}
}

export const allowsSimpleVsdRoutes = (): boolean => !!session?.simple;

export function reportVsdRoute(
	pageId: number,
	connectorId: number,
	reason: VsdSimpleRoute['reason'] | undefined,
): void {
	const route = reason && Object.freeze({ pageId, connectorId, reason });
	session?.routes.set(`${pageId}.${connectorId}`, route);
}
