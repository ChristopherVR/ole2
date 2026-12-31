/**
 * The layout, quick style and colours of SmartArt: definition parts of its OOXML
 * copy (ECMA-376 part 1, 21.4.2, 21.4.4 and 21.4.5) that the data part names.
 *
 * PowerPoint 16 takes a definition from its own stock when the data part names
 * one that it knows and the copy has no part for it, so a built-in layout,
 * style or set of colours needs its identifier only.
 *
 * @module ppt/ooxml/smart-art-look
 */

import { refuse } from '../edit/text-body.js';
import type { ShapeCopy } from './shape-copy.js';
import { smartArtColors, smartArtLayouts, smartArtStyles, type PptSmartArtDefinitionName } from './smart-art-catalog.js';
import { numberNodes } from './smart-art-numbers.js';
import { Diagram } from './smart-art.js';
import { attribute, child, childrenNamed, element, isElement, parseXml, setAttribute, writeXml, XmlError, type XmlDocument } from './xml.js';

export type SmartArtLook = 'layout' | 'style' | 'colors';
interface Part {
	readonly type: string;
	readonly root: string;
	readonly id: string;
	readonly category: string;
	readonly contentType: string;
	readonly name: string;
	/** Attribute of the shape that leads to the part, and the relationship that this package gives it. */
	readonly reference: string;
	readonly relationship: string;
	readonly known: readonly PptSmartArtDefinitionName[];
}
const CONTENT = 'application/vnd.openxmlformats-officedocument.drawingml.';
const PARTS: Readonly<Record<SmartArtLook, Part>> = {
	layout: { type: 'diagramLayout', root: 'dgm:layoutDef', id: 'loTypeId', category: 'loCatId', contentType: `${CONTENT}diagramLayout+xml`, name: 'layout', reference: 'r:lo', relationship: 'rIdLo', known: smartArtLayouts },
	style: { type: 'diagramQuickStyle', root: 'dgm:styleDef', id: 'qsTypeId', category: 'qsCatId', contentType: `${CONTENT}diagramStyle+xml`, name: 'quickStyle', reference: 'r:qs', relationship: 'rIdQs', known: smartArtStyles },
	colors: { type: 'diagramColors', root: 'dgm:colorsDef', id: 'csTypeId', category: 'csCatId', contentType: `${CONTENT}diagramColors+xml`, name: 'colors', reference: 'r:cs', relationship: 'rIdCs', known: smartArtColors },
};
const NAMESPACE = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';

const partOf = (copy: ShapeCopy, look: SmartArtLook): string | undefined => {
	const name = copy.related({ type: PARTS[look].type });
	return name !== undefined && copy.parts.includes(name) ? name : undefined;
};
/** Definition in the copy as a document; undefined while there is none. */
export const definitionPart = (copy: ShapeCopy, look: SmartArtLook): XmlDocument | undefined => {
	const name = partOf(copy, look);
	return name === undefined ? undefined : copy.open(name);
};
/** Definition in the copy; undefined while PowerPoint takes its own. */
export const readDefinition = (copy: ShapeCopy, look: SmartArtLook): string | undefined => {
	const part = definitionPart(copy, look);
	return part && writeXml(part);
};

/** Take a built-in definition by its identifier, or any other from its XML. */
export function writeLook(copy: ShapeCopy, look: SmartArtLook, source: string): void {
	if (typeof source !== 'string') refuse(`The ${look} of SmartArt must be an identifier or the XML of a definition`);
	if (/^\s*</.test(source)) return writeDefinition(copy, look, source);
	const known = PARTS[look].known.find((item) => item.id === source) ?? refuse(`PowerPoint has no built-in SmartArt ${look} with the identifier ${source}; pass its definition as XML`);
	const part = partOf(copy, look);
	if (part) copy.dropPart(part);
	refer(copy, look);
	name(copy, look, known.id, known.category);
}
export function writeDefinition(copy: ShapeCopy, look: SmartArtLook, source: string): void {
	const { type, root, contentType, name: file, relationship } = PARTS[look];
	const definition = parsed(source, root);
	const id = attribute(definition.root, 'uniqueId') || refuse(`Definition of the ${look} has no uniqueId`);
	if (look === 'layout' && !child(definition.root, 'dgm:layoutNode')) refuse('Definition of the layout has no layout node');
	const category = child(child(definition.root, 'dgm:catLst'), 'dgm:cat');
	const part = partOf(copy, look);
	if (part) copy.replace(part, definition);
	else {
		copy.addPart({ id: relationship, relation: type, contentType, name: `drs/diagrams/${file}`, xml: definition });
		refer(copy, look);
	}
	name(copy, look, id, category && attribute(category, 'type'));
}
/** Let the shape name the relationship of a part that was added here, or of none. The old number may get another use. */
function refer(copy: ShapeCopy, look: SmartArtLook): void {
	const ids = child(child(child(copy.root, 'a:graphic'), 'a:graphicData'), 'dgm:relIds');
	if (ids) setAttribute(ids, PARTS[look].reference, PARTS[look].relationship);
}
function name(copy: ShapeCopy, look: SmartArtLook, id: string, category: string | undefined): void {
	const { id: idName, category: categoryName } = PARTS[look];
	const diagram = new Diagram(copy);
	let settings = child(diagram.root, 'dgm:prSet');
	if (!settings) diagram.root.children.unshift((settings = element('dgm:prSet')));
	setAttribute(settings, idName, id);
	setAttribute(settings, categoryName, category);
	if (look === 'layout') {
		forgetShapes(diagram);
		numberNodes(copy, diagram, true);
	}
	copy.replace(diagram.name, diagram.xml);
}
/**
 * Another layout has other shapes. What the user gave a node (text, fill, line, size of
 * the text) stays with the node; sizes, places and turns of the old shapes go, as in PowerPoint.
 */
function forgetShapes({ xml: { root } }: Diagram): void {
	const gone = new Set<string>();
	const points = child(root, 'dgm:ptLst');
	const links = child(root, 'dgm:cxnLst');
	if (points) {
		for (const point of childrenNamed(points, 'dgm:pt')) if (attribute(point, 'type') === 'pres') gone.add(attribute(point, 'modelId') ?? '');
		points.children = points.children.filter((item) => !isElement(item) || attribute(item, 'type') !== 'pres');
	}
	if (links) links.children = links.children.filter((item) => !isElement(item) || !(/^pres/.test(attribute(item, 'type') ?? '') || gone.has(attribute(item, 'srcId') ?? '-') || gone.has(attribute(item, 'destId') ?? '-')));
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
