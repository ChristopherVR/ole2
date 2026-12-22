import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parsePub, readPublisher98, upgradePublisher98 } from '../src/index.js';
import { childHandles, withChildren } from '../src/pub/contents.js';
import { putObjects, reowned, setFields } from '../src/pub/edit-shapes.js';
import { ART, clientFields, clientRecord } from '../src/pub/escher.js';
import { longField, signedOf } from '../src/pub/fields.js';
import { PubSession } from '../src/pub/session.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
const [PAGE, SCRATCH_AREA, ELLIPSE] = [266, 269, 305];
/**
 * Publisher was asked for a shape 150 points left of the page and 20 down, 100
 * by 30. It reported exactly that, moved the shape to the scratch area, and
 * stored these sides in EMU.
 */
const REPORTED = { x: -150, y: 20, width: 100, height: 30 };
const STORED = [-1905000, 254000, -635000, 635000];

/** The publication with its ellipse in the scratch area, at the place Publisher stored. */
function withScratchShape(): Uint8Array {
	const session = new PubSession(load('publication.pub'));
	putObjects(session, [reowned(session.object(ELLIPSE), SCRATCH_AREA)]);
	setFields(session, PAGE, (fields) => withChildren(fields, childHandles(fields).filter((handle) => handle !== ELLIPSE)));
	setFields(session, SCRATCH_AREA, (fields) => withChildren(fields, [ELLIPSE]));
	const anchor = session.shape(ELLIPSE).shape.children!.find((node) => node.type === ART.anchor)!;
	anchor.data = clientRecord(ART.anchor, STORED.map((side, i) => longField(i + 1, side))).data!;
	return session.encode();
}
const storedSides = (bytes: Uint8Array): (number | undefined)[] => {
	const fields = clientFields(new PubSession(bytes).shape(ELLIPSE).shape.children!.find((node) => node.type === ART.anchor));
	return [1, 2, 3, 4].map((id) => signedOf(fields, id));
};

describe('positions of shapes that are not on an ordinary page', () => {
	it('counts beside the pages from the corner of the page', () => {
		const document = parsePub(withScratchShape());
		const [shape] = document.scratchArea;
		expect(shape!.id).toBe(ELLIPSE);
		expect(shape!.frame).toEqual(REPORTED);
		shape!.setFrame({ x: -200, width: 60 });
		const bytes = document.serialize();
		expect(storedSides(bytes)).toEqual([-2540000, 254000, -1778000, 635000]);
		expect(parsePub(bytes).scratchArea[0]!.frame).toEqual({ ...REPORTED, x: -200, width: 60 });
	});
	it.each(['98', '2000'])('counts on paired master pages of a Publisher %s file from the corner of the page', (version) => {
		const { masters } = JSON.parse(new TextDecoder().decode(load('publication.expected.json'))) as { masters: { shapes: { x: number; y: number }[] }[] };
		const [reported] = masters[0]!.shapes;
		const file = load(`publication-${version}.pub`);
		const old = readPublisher98(file)!.pages.filter((page) => page.kind === 'master');
		expect(old).toHaveLength(2);
		const { document } = upgradePublisher98(file);
		for (const shape of [old[0]!.shapes[0]!, document.masterPages[0]!.shapes[0]!]) {
			expect(shape.frame.x).toBeCloseTo(reported!.x, 1);
			expect(shape.frame.y).toBeCloseTo(reported!.y, 1);
		}
	});
}, 30_000);
