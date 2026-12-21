import { readFileSync } from 'node:fs';
import { expect } from 'vitest';
import { PptDocument, type PptDocumentOptions } from '../src/ppt-document.js';
import { entryOf } from '../src/ppt/edit/outline.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { atom, childOf, patched } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { shapesOf } from '../src/ppt/edit/shape-tree.js';

export const fixture = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
export const editing = (options: PptDocumentOptions = { ooxmlMirror: 'discard' }): PptDocument =>
	new PptDocument(fixture('ppt/editing.ppt'), options);
export const reopen = (document: PptDocument): PptDocument => new PptDocument(document.serialize());

export function shapeNamed(document: PptDocument, slide: number, name: string) {
	const shape = document.slides[slide]!.shapes.find((item) => item.name === name);
	if (!shape) throw new Error(`No shape ${name}`);
	return shape;
}

/** Everything the model reports about a slide except where it is stored. */
export function describeSlide(slide: PptDocument['slides'][number]) {
	const text = (item: (typeof slide.texts)[number]) => ({
		text: item.text,
		runs: item.runs.map((run) => [run.start, run.end, run.direct, run.effective]),
		paragraphs: item.paragraphs.map((paragraph) => [paragraph.direct, paragraph.effective]),
	});
	return JSON.parse(
		JSON.stringify({
			texts: slide.texts.map(text),
			shapes: slide.shapes.map((shape) => [
				shape.shapeId,
				shape.name,
				shape.bounds,
				shape.absoluteBounds,
				shape.rotation,
				shape.fill,
				shape.line,
				shape.text,
			]),
			notes: slide.notes?.texts.map(text),
		}),
	);
}

/** A refused edit must leave the document exactly as it was. */
export function expectRefusal(document: PptDocument, edit: () => unknown, reason: RegExp): void {
	const before = document.serialize();
	const { dirty, revision } = document;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(document.serialize(), before)).toBe(0);
	expect([document.dirty, document.revision]).toEqual([dirty, revision]);
}

/**
 * Move the text of the first slide into the outline, which is where
 * PowerPoint 97-2003 stores placeholder text.
 */
export function outlineDeck(input: Uint8Array): Uint8Array {
	const session = new EditSession(new PptPackage(input), true);
	const entry = entryOf(session.editDocument(), 0, 16);
	const moved = [];
	let index = 0;
	for (const found of shapesOf(session.edit(16))) {
		const box = childOf(found.shape, 0xf00d);
		if (!box) continue;
		session.releaseMirrors(found, '');
		box.children![0]!.instance = index;
		moved.push(...box.children!);
		box.children = [atom(0x0f9e, Uint8Array.of(index, 0, 0, 0))];
		index++;
	}
	const list = entry.list.children!;
	list.splice(list.indexOf(entry.persistAtom) + 1, 0, ...moved);
	patched(entry.persistAtom, (view) => view.setInt32(8, index, true));
	return session.commit(session.pkg.baseline);
}
