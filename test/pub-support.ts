/** Shared by the tests of the Publisher editor. */

import { readFileSync } from 'node:fs';
import { expect } from 'vitest';
import { parsePub, type PubDocument, type PubShape } from '../src/index.js';
import { objectType, PO } from '../src/pub/contents.js';
import { childrenOf, numberOf } from '../src/pub/fields.js';
import { PubSession } from '../src/pub/session.js';

export const bytes = new Uint8Array(readFileSync(new URL('./fixtures/pub/publication.pub', import.meta.url)));
export const PNG = new Uint8Array(
	Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'),
);

/** Publisher refuses a file whose lists of frames and stories disagree with its shapes and text. */
export function expectIndexes(document: PubDocument): void {
	const session = new PubSession(document.serialize());
	const objects = [...session.contents.objects.values()];
	const list = (type: number): number[] =>
		childrenOf(objects.find((object) => objectType(object) === type)?.fields, 2).map(
			(item) => numberOf(item.fields, type === PO.frameIndex ? 3 : 1) ?? 0,
		);
	expect(list(PO.storyIndex)).toEqual(session.quill.stories.map((story) => story.id));
	const frames = objects.filter((object) => objectType(object) === PO.shape && numberOf(object.fields, 0x27) !== undefined);
	expect([...list(PO.frameIndex)].sort()).toEqual(frames.map((object) => object.handle).sort());
}
/** Apply an edit, then check what a freshly opened copy reads. */
export function edit(change: (document: PubDocument) => void): PubDocument {
	const document = parsePub(bytes);
	change(document);
	expect(document.dirty).toBe(true);
	expectIndexes(document);
	return parsePub(document.serialize());
}
export const describeShape = (shape: PubShape): unknown => ({
	id: shape.id,
	type: shape.type,
	frame: shape.frame,
	rotation: shape.rotationDegrees,
	fill: shape.fill,
	line: shape.line,
	text: shape.text?.text,
	runs: shape.text?.runs,
	children: shape.children.map(describeShape),
});
export const describePage = (document: PubDocument, index: number): unknown => document.pages[index]!.shapes.map(describeShape);
export const ofType = (document: PubDocument, type: string): PubShape => document.pages[0]!.shapes.find((shape) => shape.type === type)!;
export const near = (value: number, expected: number): void => expect(value).toBeCloseTo(expected, 2);
