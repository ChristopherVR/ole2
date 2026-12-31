/**
 * New SmartArt: an OOXML copy with nodes and the names of a layout, a quick style
 * and colours. PowerPoint lays it out when it opens the file.
 *
 * @module ppt/ooxml/smart-art-create
 */

import type { Rect } from '../edit/shape-tree.js';
import { ShapeCopy } from './shape-copy.js';
import { writeLook } from './smart-art-look.js';
import { newId, plantNodes, type PptSmartArtNodeInput } from './smart-art-nodes.js';
import { element, writeXml, type XmlElement } from './xml.js';
import { ZipPackage } from './zip.js';

const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const DIAGRAM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const DRAWN = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const EMU_PER_UNIT = 1587.5;
const BASE = 'urn:microsoft.com/office/officeart/2005/8/';

export interface PptSmartArtContent {
	/** Identifier of a built-in layout from `pptSmartArtLayouts()`, or the XML of a layout definition. */
	readonly layout: string;
	/** Nodes in reading order, each before the ones below it, such as `nodes` of another graphic. */
	readonly nodes: readonly PptSmartArtNodeInput[];
	/** Identifier from `pptSmartArtStyles()` or XML of a style definition. Without it the simple fill that PowerPoint starts with. */
	readonly style?: string;
	/** Identifier from `pptSmartArtColors()` or XML of a colour definition. Without it the first accent colour. */
	readonly colors?: string;
}

/** Package of a graphic without nodes. */
function emptyPackage(shapeId: number, name: string, place: Rect): Uint8Array {
	const emu = (value: number): number => Math.round(value * EMU_PER_UNIT);
	const body = element('dgm:t', {}, [element('a:bodyPr'), element('a:lstStyle'), element('a:p', {}, [element('a:endParaRPr', { lang: 'en-US' })])]);
	const data = element('dgm:dataModel', { 'xmlns:dgm': DIAGRAM, 'xmlns:a': DRAWING }, [
		element('dgm:ptLst', {}, [element('dgm:pt', { modelId: newId(), type: 'doc' }, [element('dgm:prSet'), element('dgm:spPr'), body])]),
		element('dgm:cxnLst'),
		element('dgm:bg'),
		element('dgm:whole'),
		element('dgm:extLst', {}, [element('a:ext', { uri: DRAWN }, [element('dsp:dataModelExt', { 'xmlns:dsp': DRAWN, relId: 'rId2', minVer: DIAGRAM })])]),
	]);
	const drawing = element('dsp:drawing', { 'xmlns:dgm': DIAGRAM, 'xmlns:dsp': DRAWN, 'xmlns:a': DRAWING }, [
		element('dsp:spTree', {}, [element('dsp:nvGrpSpPr', {}, [element('dsp:cNvPr', { id: 0, name: '' }), element('dsp:cNvGrpSpPr')]), element('dsp:grpSpPr')]),
	]);
	const frame = element('p:E2oFrame', { 'xmlns:p': 'http://schemas.openxmlformats.org/presentationml/2006/main', 'xmlns:a': DRAWING }, [
		element('p:nvGraphicFramePr', {}, [element('p:cNvPr', { id: shapeId, name }), element('p:cNvGraphicFramePr'), element('p:nvPr')]),
		element('p:xfrm', {}, [element('a:off', { x: emu(place.x), y: emu(place.y) }), element('a:ext', { cx: emu(place.width), cy: emu(place.height) })]),
		element('a:graphic', {}, [element('a:graphicData', { uri: DIAGRAM }, [element('dgm:relIds', { 'xmlns:dgm': DIAGRAM, 'xmlns:r': OFFICE, 'r:dm': 'rId1', 'r:lo': 'rIdLo', 'r:qs': 'rIdQs', 'r:cs': 'rIdCs' })])]),
	]);
	const relations = (items: readonly (readonly [id: string, type: string, target: string])[]): XmlElement =>
		element('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' }, items.map(([Id, Type, Target]) => element('Relationship', { Id, Type, Target })));
	const types = element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, [
		element('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' }),
		element('Default', { Extension: 'xml', ContentType: 'application/xml' }),
		...([
			['/drs/e2oDoc.xml', 'application/vnd.ms-office.DrsE2oDoc+xml'],
			['/drs/diagrams/data1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml'],
			['/drs/diagrams/drawing1.xml', 'application/vnd.ms-office.drawingml.diagramDrawing+xml'],
			['/drs/downrev.xml', 'application/vnd.ms-office.DrsDownRev+xml'],
		] as const).map(([PartName, ContentType]) => element('Override', { PartName, ContentType })),
	]);
	const zip = new ZipPackage();
	const parts: readonly (readonly [string, XmlElement])[] = [
		['[Content_Types].xml', types],
		['_rels/.rels', relations([['rId2', 'http://schemas.microsoft.com/office/2006/relationships/downRev', 'drs/downrev.xml'], ['rId1', 'http://schemas.microsoft.com/office/2006/relationships/graphicFrameDoc', 'drs/e2oDoc.xml']])],
		['drs/e2oDoc.xml', frame],
		['drs/_rels/e2oDoc.xml.rels', relations([['rId1', `${OFFICE}/diagramData`, 'diagrams/data1.xml'], ['rId2', 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing', 'diagrams/drawing1.xml']])],
		['drs/diagrams/data1.xml', data],
		['drs/diagrams/drawing1.xml', drawing],
		['drs/downrev.xml', element('a:downRevStg', { 'xmlns:a': DRAWING, shapeCheckSum: '', textCheckSum: '', shapeId, ver: 1 })],
	];
	for (const [part, root] of parts) zip.set(part, new TextEncoder().encode(writeXml({ before: HEAD, root, after: '' })));
	return zip.serialize();
}

/** A graphic that is not drawn yet. */
export function createSmartArt(shapeId: number, name: string, place: Rect, { layout, nodes, style = `${BASE}quickstyle/simple1`, colors = `${BASE}colors/accent1_2` }: PptSmartArtContent): ShapeCopy {
	const copy = new ShapeCopy(emptyPackage(shapeId, name, place));
	writeLook(copy, 'layout', layout);
	writeLook(copy, 'style', style);
	writeLook(copy, 'colors', colors);
	plantNodes(copy, nodes);
	copy.setPictureFrame(place);
	return copy;
}
