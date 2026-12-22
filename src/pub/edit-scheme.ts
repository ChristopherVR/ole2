/**
 * The colour scheme of a publication: eight colours that text, fills and lines
 * refer to by position.
 *
 * @module pub/edit-scheme
 */

import { setFields } from './edit-shapes.js';
import { childrenOf, FT, longField, numberOf, structField, textField, textOf, withField, type PubField } from './fields.js';
import { withoutLayout } from './layout.js';
import { refusePub } from './refusal.js';
import { DOC, type PubSession } from './session.js';
import { encodeColor } from './text-format.js';

const SCHEME = { count: 1, colors: 2, id: 3, name: 6 } as const;
const COLORS = 8;
/** Number of a scheme that is not one of Publisher's own. */
const CUSTOM = 0;

const schemeHandle = (session: PubSession): number | undefined => {
	const handle = numberOf(session.fields(session.document.handle), DOC.scheme);
	return handle !== undefined && session.contents.objects.has(handle) ? handle : undefined;
};
export function colorSchemeName(session: PubSession): string | undefined {
	const handle = schemeHandle(session);
	return handle === undefined ? undefined : textOf(session.fields(handle), SCHEME.name) || undefined;
}
export function setColorScheme(session: PubSession, colors: readonly (string | undefined)[], name: string): void {
	const handle = schemeHandle(session);
	if (handle === undefined) refusePub('The publication has no colour scheme');
	if (!Array.isArray(colors) || colors.length > COLORS) refusePub(`A colour scheme has ${COLORS} colours`);
	if (typeof name !== 'string' || !name || name.length > 64 || /\p{Cc}/u.test(name)) refusePub('Invalid colour scheme name');
	const old = childrenOf(session.fields(handle), SCHEME.colors);
	const slots = Array.from({ length: Math.max(COLORS, old.length) }, (_, i): PubField => {
		const rgb = colors[i];
		if (rgb === undefined) return old[i] ?? { id: 0, type: FT.empty, data: new Uint8Array() };
		const value = encodeColor({ rgb });
		return value ? structField(0, [longField(1, value)]) : { id: 0, type: FT.empty, data: new Uint8Array() };
	});
	setFields(session, handle, (fields) => {
		const changes: PubField[] = [
			longField(SCHEME.count, slots.length),
			{ id: SCHEME.colors, type: FT.array, fields: slots },
			longField(SCHEME.id, CUSTOM),
			textField(SCHEME.name, `${name}\0`),
		];
		return changes.reduce<readonly PubField[]>((list, field) => withField(list, field.id, field), fields);
	});
	session.quill = withoutLayout(session.quill);
}
