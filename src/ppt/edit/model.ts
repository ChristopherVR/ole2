/**
 * Read model of the live sheets of a presentation at one revision. Texts and
 * shapes are identified by their owner, not by stream offsets, so handles
 * survive edits that move records.
 *
 * @module ppt/edit/model
 */

import { readPptSlideNotes, type PptSlideNotes } from '../../legacy-ppt-notes.js';
import {
	readPptSheetShapes,
	readPptSlideShapes,
	type PptShapeRecord,
} from '../../legacy-ppt-shape-reader.js';
import { readPptIndexedTexts, readPptSheetTexts, type PptTextAtom } from '../../legacy-ppt-text.js';
import { readRecordOrThrow } from '../record-stream.js';
import { RT } from '../record-types.js';
import { childOf, viewOf } from './record-node.js';
import { LIST_MASTERS, listEntries } from './outline.js';
import type { PptPackage } from './persist-package.js';
import type { TextRef } from './text-access.js';

export interface TextRecord {
	key: string;
	ref: TextRef;
	atom: PptTextAtom;
	index: number;
}
export interface SheetRecord {
	/** Slide, notes or master identifier. */
	id: number;
	persistId: number;
	texts: TextRecord[];
	shapes: PptShapeRecord[];
	byKey: ReadonlyMap<string, TextRecord>;
}
export interface PptModel {
	slides: SheetRecord[];
	notes: PptSlideNotes[];
	notesDiagnostic?: string;
}

function sheetRecord(
	id: number,
	persistId: number,
	atoms: readonly PptTextAtom[],
	shapes: PptShapeRecord[],
	outline?: ReadonlyMap<number, number>,
): SheetRecord {
	const owners = new Map<number, number>();
	for (const shape of shapes)
		if (shape.textReference === 'inline') for (const index of shape.textIndexes) owners.set(index, shape.shapeId);
	const byKey = new Map<string, TextRecord>();
	const texts = atoms.map((atom, index): TextRecord => {
		const position = outline?.get(atom.headerOffset);
		const shapeId = position === undefined ? owners.get(index) : undefined;
		const base = `${persistId}:${position === undefined ? `s${shapeId ?? ''}` : `o${position}`}`;
		let key = base;
		for (let n = 1; byKey.has(key); n++) key = `${base}:${n}`;
		const ref: TextRef = {
			slideId: id,
			persistId,
			...(position === undefined ? {} : { outline: position }),
			...(shapeId === undefined ? {} : { shapeId }),
		};
		const record = { key, ref, atom, index };
		byKey.set(key, record);
		return record;
	});
	return { id, persistId, texts, shapes, byKey };
}

export function readModel(bytes: Uint8Array): PptModel {
	const shapes = readPptSlideShapes(bytes);
	const { slides, outlineIndexes } = readPptIndexedTexts(bytes);
	let notes: PptSlideNotes[] = [];
	let notesDiagnostic: string | undefined;
	try {
		notes = readPptSlideNotes(bytes);
	} catch (error) {
		notesDiagnostic = error instanceof Error ? error.message : 'Notes decoding unsupported';
	}
	return {
		slides: slides.map((slide, index) =>
			sheetRecord(slide.slideId, slide.persistId, slide.texts, shapes[index]!.shapes, outlineIndexes[index]),
		),
		notes,
		...(notesDiagnostic === undefined ? {} : { notesDiagnostic }),
	};
}
/** Read a master or notes page the same way as a slide. */
export function readSheet(pkg: PptPackage, id: number, persistId: number): SheetRecord {
	const offset = pkg.directory.get(persistId);
	if (offset === undefined) throw new Error('Missing sheet persist object');
	const view = viewOf(pkg.stream);
	const record = readRecordOrThrow(view, offset);
	const texts = readPptSheetTexts(view, record);
	return sheetRecord(id, persistId, texts, readPptSheetShapes(view, record, texts));
}

export type PptMasterKind = 'main' | 'title' | 'notes' | 'handout';
/** Masters in file order, followed by the notes and handout masters. */
export function listMasters(pkg: PptPackage): Array<{ id: number; persistId: number; kind: PptMasterKind }> {
	const document = pkg.document;
	const masters = listEntries(document, LIST_MASTERS)
		.filter((entry) => pkg.directory.has(entry.persistId))
		.map((entry) => ({
			id: entry.id,
			persistId: entry.persistId,
			kind: (pkg.object(entry.persistId).type === RT.MainMaster ? 'main' : 'title') as PptMasterKind,
		}));
	const data = childOf(document, RT.DocumentAtom)?.data;
	if (data && data.length >= 32)
		for (const [at, kind] of [
			[24, 'notes'],
			[28, 'handout'],
		] as const) {
			const persistId = viewOf(data).getUint32(at, true);
			if (persistId && pkg.directory.has(persistId)) masters.push({ id: 0, persistId, kind });
		}
	return masters;
}
