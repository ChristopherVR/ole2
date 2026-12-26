/**
 * The macro project of a presentation: a compound file in a persist object that
 * VBAInfoAtom ([MS-PPT] 2.4.11) refers to. Slides with controls have a document
 * module, which PowerPoint finds by the identifier of the slide.
 *
 * @module ppt/edit/vba
 */

import { VbaError } from '../../vba-limits.js';
import type { VbaDocumentPart } from '../../vba-document-types.js';
import type { VbaProject } from '../../vba-model.js';
import { removeVbaModule, renameVbaModule } from '../../vba-project-edit.js';
import { readVbaProject } from '../../vba-project-read.js';
import { writeVbaProject } from '../../vba-project-write.js';
import { dropPropertySignature } from '../../vba-signature.js';
import { RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { allShapes } from './drawing-ids.js';
import { kindOf, objectOf, storedBytes } from './objects.js';
import { listEntries, LIST_MASTERS, LIST_SLIDES } from './outline.js';
import { atom, childOf, container, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { drawingOf } from './shape-tree.js';
import { refuse } from './text-body.js';

const RT_LIST = 0x07d0;
const RT_VBA_INFO = 0x03ff;
const RT_VBA_INFO_ATOM = 0x0400;
const SLIDE_BASE = '0{91493445-5A91-11CF-8700-00AA0060263B}';
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Name of the module of a slide; PowerPoint gives it back when a module was renamed. */
const slideModule = (slideId: number): string => `Slide${slideId - 255}`;

function infoAtom(document: PptNode): PptNode | undefined {
	const list = childOf(document, RT_LIST);
	const info = list && childOf(list, RT_VBA_INFO);
	const found = info && childOf(info, RT_VBA_INFO_ATOM);
	return found?.data?.length === 12 ? found : undefined;
}

function projectId(session: EditSession): number | undefined {
	const info = infoAtom(session.document);
	const id = info && viewOf(info.data!).getUint32(0, true);
	return id && session.has(id) && session.read(id).type === RT.ExternalOleObjectStg ? id : undefined;
}

export const hasProject = (session: EditSession): boolean => projectId(session) !== undefined;

export function readProject(session: EditSession): VbaProject | undefined {
	const id = projectId(session);
	const file = id === undefined ? undefined : storedBytes(session.read(id));
	return file && readVbaProject(file);
}

const changed = new WeakSet<EditSession>();

/** The committed file without the signature of a project that the session changed. */
export const settleProject = (session: EditSession, file: Uint8Array): Uint8Array => (changed.has(session) ? dropPropertySignature(file) : file);

export function writeProject(session: EditSession, project: VbaProject | undefined): void {
	changed.add(session);
	const id = projectId(session);
	const document = session.editDocument();
	if (project) {
		const data = writeVbaProject(project);
		if (id !== undefined) {
			const node = session.edit(id, 'Macro project');
			node.data = data;
			node.instance = 0;
			return;
		}
		dropInfo(document);
		const info = atom(RT_VBA_INFO_ATOM, new ByteWriter().u32(session.create(atom(RT.ExternalOleObjectStg, data))).u32(1).u32(2).toBytes(), 0, 2);
		const list = childOf(document, RT_LIST) ?? addList(document);
		list.children = [container(RT_VBA_INFO, [info], 1), ...list.children!];
	} else {
		if (id !== undefined) session.remove(id);
		dropInfo(document);
	}
}

/** Add the list of document information, which follows that of the masters ([MS-PPT] 2.4.1). */
function addList(document: PptNode): PptNode {
	const at = document.children!.findIndex((node) => node.type === RT.SlideListWithText && node.instance === LIST_MASTERS);
	if (at < 0) refuse('Presentation has no list of masters');
	const list = container(RT_LIST, []);
	document.children!.splice(at + 1, 0, list);
	return list;
}

function dropInfo(document: PptNode): void {
	const list = childOf(document, RT_LIST);
	if (list) list.children = list.children!.filter((node) => node.type !== RT_VBA_INFO);
}

/** The slides, each with its module. A slide without controls needs none. */
export function slideParts(session: EditSession, project: VbaProject | undefined): VbaDocumentPart[] {
	return listEntries(session.document, LIST_SLIDES).map(({ id, persistId }) => {
		const name = slideModule(id);
		const module = project?.modules.find((item) => item.kind === 'document' && same(item.name, name))?.name;
		const controls = (): boolean =>
			[...allShapes(drawingOf(session.read(persistId)))].some((shape) => {
				const object = objectOf(session.document, shape);
				return object !== undefined && kindOf(object) === 'control';
			});
		return { owner: { kind: 'slide', slideId: id }, base: SLIDE_BASE, stem: name, fixed: true, expected: !project && controls(), ...(module === undefined ? {} : { module }) };
	});
}

/** Change the project in step with the slides. */
function follow(session: EditSession, slideId: number, change: (project: VbaProject, name: string) => void): void {
	try {
		const project = readProject(session);
		const name = slideModule(slideId);
		if (!project?.modules.some((item) => item.kind === 'document' && same(item.name, name))) return;
		change(project, name);
		writeProject(session, project);
	} catch (error) {
		if (error instanceof VbaError) refuse(`Macro project cannot follow the slides: ${error.message}`);
		throw error;
	}
}

export function removeSlideModule(session: EditSession, slideId: number): void {
	follow(session, slideId, (project, name) => removeVbaModule(project, name));
}

/** Give the copy of a slide a copy of its module. */
export function copySlideModule(session: EditSession, slideId: number, copyId: number): void {
	follow(session, slideId, (project, name) => {
		const next = slideModule(copyId);
		if (project.modules.some((item) => same(item.name, next) || same(item.streamName, next))) refuse('The name for the module of the copied slide is taken');
		const module = structuredClone(project.modules.find((item) => same(item.name, name))!);
		delete module.originalSource;
		renameVbaModule({ ...project, modules: [module], workspace: [], preserved: [] }, module.name, next);
		module.streamName = next;
		project.modules.push(module);
	});
}
