/**
 * The colours and the quick style of SmartArt: definition parts of its OOXML copy
 * (ECMA-376 part 1, 21.4.4 and 21.4.5) that the data part names.
 *
 * @module ppt/ooxml/smart-art-look
 */

import { refuse } from '../edit/text-body.js';
import type { ShapeCopy } from './shape-copy.js';
import { Diagram } from './smart-art.js';
import { attribute, child, element, parseXml, setAttribute, writeXml, XmlError, type XmlDocument } from './xml.js';

export type SmartArtLook = 'style' | 'colors';
const PARTS = {
	style: { type: 'diagramQuickStyle', root: 'dgm:styleDef', id: 'qsTypeId', category: 'qsCatId' },
	colors: { type: 'diagramColors', root: 'dgm:colorsDef', id: 'csTypeId', category: 'csCatId' },
} as const;
const NAMESPACE = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';

const partOf = (copy: ShapeCopy, look: SmartArtLook): string => copy.related({ type: PARTS[look].type }) ?? refuse(`OOXML copy of the SmartArt has no definition of its ${look}`);

export const readDefinition = (copy: ShapeCopy, look: SmartArtLook): string => writeXml(copy.open(partOf(copy, look)));

export function writeDefinition(copy: ShapeCopy, look: SmartArtLook, source: string): void {
	const { root: name, id: idName, category: categoryName } = PARTS[look];
	const definition = parsed(source, name);
	const id = attribute(definition.root, 'uniqueId') || refuse(`Definition of the ${look} has no uniqueId`);
	const category = child(child(definition.root, 'dgm:catLst'), 'dgm:cat');
	const part = partOf(copy, look);
	const diagram = new Diagram(copy);
	let settings = child(diagram.root, 'dgm:prSet');
	if (!settings) diagram.root.children.unshift((settings = element('dgm:prSet')));
	setAttribute(settings, idName, id);
	setAttribute(settings, categoryName, category && attribute(category, 'type'));
	copy.replace(part, definition);
	copy.replace(diagram.name, diagram.xml);
}
function parsed(source: string, name: string): XmlDocument {
	let xml: XmlDocument;
	try {
		xml = parseXml(source);
	} catch (error) {
		if (error instanceof XmlError) return refuse(`Definition cannot be read: ${error.message}`);
		throw error;
	}
	if (xml.root.name !== name || attribute(xml.root, 'xmlns:dgm') !== NAMESPACE) refuse(`Definition must be a ${name} element of the DrawingML diagram namespace`);
	return xml;
}
