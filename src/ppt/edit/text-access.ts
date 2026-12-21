/**
 * Finds a text body by the shape or outline position that owns it and applies
 * text and formatting edits to it.
 *
 * @module ppt/edit/text-access
 */

import { OA, RT } from '../record-types.js';
import { fontIndex, readFonts } from './fonts.js';
import {
	entryOf,
	LIST_MASTERS,
	LIST_SLIDES,
	listEntries,
	outlineHeader,
	outlineReference,
} from './outline.js';
import { outlineProp9, shapeProp9 } from './prog-tags.js';
import { atom, childOf, childrenOf, container, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { findShape, shapeFlags, shapesOf, type FoundShape } from './shape-tree.js';
import { refuse, RT_TEXT_RULER, TextBody, textGroupEnd } from './text-body.js';
import {
	characterChange,
	characterFormat,
	editRuler,
	effectiveCharacter,
	numberingOf,
	paragraphChange,
	paragraphFormat,
	type FormatContext,
	type PptCharacterChange,
	type PptCharacterFormat,
	type PptParagraphChange,
	type PptParagraphFormat,
} from './text-format.js';
import { runAt, withAutoNumber } from './text-props.js';
import { inheritedStyles, readScheme, rulerProps } from './text-styles.js';

/** Identity of a text that survives rewriting its records. */
export interface TextRef {
	slideId: number;
	persistId: number;
	shapeId?: number;
	/** Position among the slide's outline texts. */
	outline?: number;
}
export interface TextTarget {
	body: TextBody;
	ref: TextRef;
	/** Container that holds the text records. */
	owner: PptNode;
	/** Shape that shows the text; an outline text may have none. */
	found?: FoundShape;
}

const HEADERLESS = 'Text atom has no unique valid TextHeader owner';
export const TEXT_MIRROR = 'Text has an OOXML mirror that could override the binary text';

/** ClientData of a shape, created in front of its text box when missing. */
function clientData(shape: PptNode): PptNode {
	const existing = childOf(shape, OA.ClientData);
	if (existing) return existing;
	const node = container(OA.ClientData, []);
	const at = shape.children!.findIndex((child) => child.type === OA.ClientTextbox);
	shape.children!.splice(at < 0 ? shape.children!.length : at, 0, node);
	return node;
}

export function locateText(session: EditSession, ref: TextRef, write: boolean): TextTarget {
	const open = (id: number, what: string): PptNode => (write ? session.edit(id, what) : session.read(id));
	const sheet = open(ref.persistId, 'Text owning');
	if (ref.outline !== undefined) {
		const document = open(session.pkg.documentPersistId, 'Text owning');
		const entry = entryOf(document, LIST_SLIDES, ref.persistId);
		const header = outlineHeader(entry, ref.outline) ?? refuse(HEADERLESS);
		const textType = header.data?.length === 4 ? viewOf(header.data).getUint32(0, true) : 0;
		const shapes = [...shapesOf(sheet)].filter(({ shape }) => {
			const reference = outlineReference(shape);
			return reference && viewOf(reference.data!).getUint32(0, true) === ref.outline;
		});
		if (shapes.length > 1) refuse('Outline text is shown by more than one shape');
		return {
			body: new TextBody(entry.list, header, outlineProp9(document, entry.id, ref.outline, textType)),
			ref,
			owner: entry.list,
			...(shapes[0] ? { found: shapes[0] } : {}),
		};
	}
	if (ref.shapeId === undefined) refuse(HEADERLESS);
	const found = findShape(sheet, ref.shapeId);
	const boxes = childrenOf(found.shape, OA.ClientTextbox);
	const headers = boxes.flatMap((box) => childrenOf(box, RT.TextHeaderAtom));
	const owner = boxes[0];
	if (boxes.length !== 1 || headers.length !== 1 || !owner?.children) refuse(HEADERLESS);
	return {
		body: new TextBody(
			owner,
			headers[0]!,
			shapeProp9(found.shape, () => clientData(found.shape)),
		),
		ref,
		owner,
		found,
	};
}

/** Text body of a shape, wherever it is stored; undefined for shapes without text. */
export function shapeTextRef(session: EditSession, slideId: number, persistId: number, shapeId: number): TextRef | undefined {
	const { shape } = findShape(session.read(persistId), shapeId);
	const reference = outlineReference(shape);
	if (reference) return { slideId, persistId, outline: viewOf(reference.data!).getUint32(0, true) };
	const box = childOf(shape, OA.ClientTextbox);
	return box?.children && childOf(box, RT.TextHeaderAtom) ? { slideId, persistId, shapeId } : undefined;
}
/** Give a shape an empty text body so that text can be set on it. */
export function addTextBody(session: EditSession, persistId: number, shapeId: number): void {
	const found = findShape(session.edit(persistId, 'Text owning'), shapeId);
	if (shapeFlags(found.shape) & 0x111) refuse('Groups, connectors and embedded objects have no text');
	if (childOf(found.shape, OA.ClientTextbox)) refuse(HEADERLESS);
	found.shape.children!.push({
		...container(OA.ClientTextbox, [atom(RT.TextHeaderAtom, Uint8Array.of(4, 0, 0, 0))]),
		version: 0,
	});
}

/** Main master whose text styles a sheet inherits, and the sheet whose colours it uses. */
function inheritance(session: EditSession, persistId: number): { master?: PptNode; scheme?: string[] } {
	const document = session.document;
	const masters = listEntries(document, LIST_MASTERS);
	const byId = (id: number): PptNode | undefined => {
		const entry = masters.find((item) => item.id === id);
		return entry && session.pkg.directory.has(entry.persistId) ? session.read(entry.persistId) : undefined;
	};
	const slideMaster = (sheet: PptNode): PptNode | undefined => {
		const data = childOf(sheet, RT.SlideAtom)?.data;
		return data && data.length >= 16 ? byId(viewOf(data).getUint32(12, true)) : undefined;
	};
	const sheet = session.read(persistId);
	if (sheet.type === RT.MainMaster) return { master: sheet, scheme: readScheme(sheet) };
	if (sheet.type === RT.Notes) {
		const flags = childOf(sheet, RT.NotesAtom)?.data;
		const documentAtom = childOf(document, RT.DocumentAtom)?.data;
		const notesMaster = documentAtom && documentAtom.length >= 28 ? viewOf(documentAtom).getUint32(24, true) : 0;
		const follows = flags && flags.length >= 6 && (viewOf(flags).getUint16(4, true) & 2) !== 0;
		const source = follows && notesMaster && session.pkg.directory.has(notesMaster) ? session.read(notesMaster) : sheet;
		const master = masters[0] && byId(masters[0].id);
		return { ...(master ? { master } : {}), scheme: readScheme(source) };
	}
	const direct = slideMaster(sheet);
	const flags = childOf(sheet, RT.SlideAtom)?.data;
	const follows = flags && flags.length >= 22 && (viewOf(flags).getUint16(20, true) & 2) !== 0;
	// A title master is itself a slide that follows a main master.
	const master = direct?.type === RT.MainMaster ? direct : direct && slideMaster(direct);
	const scheme = readScheme(follows && direct ? direct : sheet);
	return { ...(master ? { master } : {}), ...(scheme ? { scheme } : {}) };
}
export const sheetScheme = (session: EditSession, persistId: number): string[] | undefined =>
	inheritance(session, persistId).scheme;

function context(session: EditSession, persistId: number, write: boolean): FormatContext {
	const scheme = inheritance(session, persistId).scheme;
	return {
		fonts: readFonts(session.document),
		...(scheme ? { scheme } : {}),
		...(write ? { fontIndex: (name) => fontIndex(session.editDocument(), name).index } : {}),
	};
}

export interface CharacterFormats {
	direct: PptCharacterFormat;
	effective: PptCharacterFormat;
}
export interface ParagraphRecord {
	start: number;
	/** Exclusive, without the paragraph mark. */
	end: number;
	direct: PptParagraphFormat;
	effective: PptParagraphFormat;
}
/** Formatting reader for one text; resolved styles are cached per level. */
export class TextFormats {
	readonly #target: TextTarget;
	readonly #context: FormatContext;
	readonly #chain: (level: number) => ReturnType<typeof inheritedStyles>;

	constructor(session: EditSession, target: TextTarget) {
		this.#target = target;
		this.#context = context(session, target.ref.persistId, false);
		const { master } = inheritance(session, target.ref.persistId);
		const levels = new Map<number, ReturnType<typeof inheritedStyles>>();
		this.#chain = (level) => {
			let chain = levels.get(level);
			if (!chain) {
				chain = inheritedStyles(session.document, master, target.body.textType, level);
				levels.set(level, chain);
			}
			return chain;
		};
	}
	characters(position: number): CharacterFormats {
		const { body } = this.#target;
		const { cf } = runAt(body.cf, position);
		return {
			direct: characterFormat([cf], this.#context),
			effective: effectiveCharacter(cf, this.#chain(body.levelAt(position)), this.#context),
		};
	}
	paragraphs(): ParagraphRecord[] {
		const { body } = this.#target;
		const starts = body.paragraphStarts();
		return starts.slice(0, -1).map((start, index) => {
			const level = body.levelAt(start);
			const { pf } = runAt(body.pf, start);
			const ruler = rulerProps(body.ruler, level);
			const numbering = numberingOf(body.extAt(start));
			return {
				start,
				end: starts[index + 1]! - 1,
				direct: paragraphFormat([pf, ruler], level, numbering, this.#context),
				effective: paragraphFormat(
					[pf, ruler, ...this.#chain(level).pf],
					level,
					numbering,
					this.#context,
				),
			};
		});
	}
}

export function formatCharacters(
	session: EditSession,
	target: TextTarget,
	start: number,
	end: number,
	change: PptCharacterChange,
	keepRuns = false,
): void {
	const apply = characterChange(change, context(session, target.ref.persistId, true));
	target.body.formatCharacters(start, end, apply, keepRuns);
}
export function formatParagraphs(
	session: EditSession,
	target: TextTarget,
	start: number,
	end: number,
	change: PptParagraphChange,
): void {
	const { body, owner } = target;
	const edit = paragraphChange(change, context(session, target.ref.persistId, true));
	const touched: Array<{ index: number; level: number }> = [];
	body.formatParagraphs(start, end, (run, index) => {
		const level = edit.level ?? run.level;
		touched.push({ index, level });
		const pf = edit.apply(run.pf);
		// Margins of this text live in its ruler; a paragraph must not override it.
		for (const [field, bit] of [
			['leftMargin', 0x100],
			['indent', 0x400],
		] as const)
			if (edit.margins?.[field] !== undefined) {
				pf.mask &= ~bit;
				delete pf[field];
			}
		return { level, pf };
	});
	if (edit.margins) {
		const records = owner.children!;
		for (const level of new Set(touched.map((item) => item.level))) {
			const old = body.ruler;
			const next = editRuler(old, RT_TEXT_RULER, level, edit.margins);
			if (old) records[records.indexOf(old)] = next;
			else {
				const header = records.findIndex((node) => node.type === RT.TextHeaderAtom && body.owns(node));
				records.splice(textGroupEnd(records, header), 0, next);
			}
		}
	}
	if (edit.numbering === undefined) return;
	const starts = body.paragraphStarts();
	for (const { index } of touched) {
		if (edit.numbering === null && !numberingOf(body.extAt(starts[index]!))) continue;
		body.extendCharacters(starts[index]!, starts[index + 1]!, (ext) =>
			withAutoNumber(ext, edit.numbering ?? undefined),
		);
	}
}
