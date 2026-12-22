/**
 * Connection sites of shapes: measured in Excel 16 for the presets, by the
 * formulas of the shared Office geometry for presets with moved handles, and
 * the list in the file for freeforms. Excel gives groups none.
 *
 * @module legacy-excel-connection-sites
 */
import { freeformSites, isOutline } from './legacy-excel-shape-path.js';
import type { ArtNode } from './legacy-excel-drawing.js';
import type { ShapeFrame } from './legacy-excel-shape-frame.js';
import { connectionSites } from './ppt/edit/connection-sites.js';
import { childOf } from './ppt/edit/record-node.js';
import { readAdjustments } from './ppt/edit/shape-insert.js';
import { presetName } from './ppt/edit/shape-presets.js';
import { FSP, shapeFlags } from './ppt/edit/shape-tree.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';
import { OA } from './ppt/record-types.js';

type Site = readonly [number, number] | undefined;
type Sites = readonly (readonly [number, number])[];
const RECTANGLE: Sites = [
	[0.5, 0],
	[0, 0.5],
	[0.5, 1],
	[1, 0.5],
];
const EDGE = (1 - Math.SQRT1_2) / 2;
const ELLIPSE: Sites = [
	[0.5, 0],
	[EDGE, EDGE],
	[0, 0.5],
	[EDGE, 1 - EDGE],
	[0.5, 1],
	[1 - EDGE, 1 - EDGE],
	[1, 0.5],
	[1 - EDGE, EDGE],
];
/** Types with these sites whatever their handles: rectangles, a diamond, flowchart shapes, a picture and a text box. */
const FIXED = new Map<number, Sites>([
	...[1, 2, 4, 75, 109, 110, 116, 176, 202].map((type) => [type, RECTANGLE] as const),
	[3, ELLIPSE],
	[120, ELLIPSE],
]);

/**
 * Shapes and their sites in the order files count them, which differs from the
 * one of Excel's object model. A site is `x,y` as fractions of the frame; two
 * more numbers add fractions of its shorter side, and `-` is an unused number.
 */
const SITES: readonly (readonly [names: string, sites: string])[] = [
	[
		'rectangle roundedRectangle diamond plus plaque star32 foldedCorner ' +
			'leftRightArrowCallout upDownArrowCallout star24 flowchartProcess flowchartDecision ' +
			'flowchartPredefinedProcess flowchartInternalStorage flowchartTerminator ' +
			'flowchartPreparation flowchartCard flowchartSort flowchartSequentialAccessStorage ' +
			'flowchartDisplay flowchartDelay flowchartAlternateProcess flowchartOffpageConnector ' +
			'sun bracketPair bracePair star4',
		'.5,0 0,.5 .5,1 1,.5',
	],
	[
		'callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 ' +
			'borderCallout1 borderCallout2 borderCallout3 accentBorderCallout1 ' +
			'accentBorderCallout2 accentBorderCallout3',
		'- .5,0 .5,1 0,.5 1,.5',
	],
	[
		'actionButtonCustom actionButtonHome actionButtonHelp actionButtonInformation ' +
			'actionButtonForward actionButtonBack actionButtonEnd actionButtonBeginning ' +
			'actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie',
		'0,.5 - .5,1 - 1,.5 - .5,0',
	],
	[
		'ellipse donut noSymbol smileyFace flowchartConnector flowchartSummingJunction ' +
			'flowchartOr',
		'.5,0 .146,.146 0,.5 .146,.854 .5,1 .854,.854 1,.5 .854,.146',
	],
	[
		'quadArrow quadArrowCallout callout90 accentCallout90 borderCallout90 ' +
			'accentBorderCallout90',
		'1,.5 .5,1 0,.5 .5,0',
	],
	[
		'rightArrow thickArrow stripedRightArrow',
		'.75,0 0,.5 .75,1 1,.5',
	],
	[
		'seal star16',
		'.854,.146 .962,.309 1,.5 .962,.691 .854,.854 .691,.962 .5,1 .309,.962 .146,.854 ' +
			'.038,.691 0,.5 .038,.309 .146,.146 .309,.038 .5,0 .691,.038',
	],
	[
		'rectangularCallout roundedRectangularCallout',
		'.5,0 0,.5 .5,1 1,.5 .062,1.2',
	],
	[
		'upArrowCallout downArrowCallout',
		'.5,0 0,.333 .5,1 1,.333',
	],
	[
		'leftBracket leftBrace',
		'1,0 0,.5 1,1',
	],
	[
		'circularArrow notchedCircularArrow',
		'.5,0 .125,.5 .5,.25 1.125,.5 .875,.75 .625,.5',
	],
	[
		'flowchartExtract flowchartMerge',
		'.5,0 .25,.5 .5,1 .75,.5',
	],
	[
		'triangle',
		'.5,0 .25,.5 0,1 .5,1 1,1 .75,.5',
	],
	[
		'rightTriangle',
		'0,0 0,.5 0,1 .5,1 1,1 .5,.5',
	],
	[
		'parallelogram',
		'.5,0 .625,0 .875,.5 .375,1 .5,1 .125,.5',
	],
	[
		'trapezoid',
		'.875,.5 .5,1 .125,.5 .5,0',
	],
	[
		'hexagon',
		'1,.5 .75,1 .25,1 0,.5 .25,0 .75,0',
	],
	[
		'octagon',
		'1,0,0,.293 1,1,0,-.293 1,1,-.293,0 0,1,.293,0 0,1,0,-.293 0,0,0,.293 0,0,.293,0 ' +
			'1,0,-.293,0',
	],
	[
		'star5',
		'.5,0 0,.382 .191,1 .809,1 1,.382',
	],
	[
		'pentagonArrow',
		'.375,0 0,.5 .375,1 1,.5',
	],
	[
		'cube',
		'.5,0,.125,0 .5,0,-.125,.25 0,.5,0,.125 .5,1,-.125,0 1,.5,-.25,.125 1,.5,0,-.125',
	],
	[
		'balloon',
		'.5,0 0,.5 .5,1 1,.5 .083,1.167',
	],
	[
		'arc',
		'0,0 1,1 0,1',
	],
	[
		'can',
		'.5,.25 .5,0 0,.5 .5,1 1,.5',
	],
	[
		'ribbonDown',
		'.5,.125 .125,.438 .5,1 .875,.438',
	],
	[
		'ribbonUp',
		'.5,0 .125,.562 .5,.875 .875,.562',
	],
	[
		'chevron',
		'.375,0 .25,.5 .375,1 1,.5',
	],
	[
		'pentagon',
		'.5,0 0,.382 .191,1 .5,1 .809,1 1,.382',
	],
	[
		'star8',
		'1,.5 .854,.854 .5,1 .146,.854 0,.5 .146,.146 .5,0 .854,.146',
	],
	[
		'ovalCallout',
		'.5,0 .146,.146 0,.5 .146,.854 .5,1 .854,.854 1,.5 .854,.146 .062,1.2',
	],
	[
		'wave',
		'.5,.13 0,.5 .5,.87 1,.5',
	],
	[
		'leftArrow',
		'.25,0 0,.5 .25,1 1,.5',
	],
	[
		'downArrow',
		'.5,0 0,.75 .5,1 1,.75',
	],
	[
		'upArrow',
		'.5,0 0,.25 .5,1 1,.25',
	],
	[
		'leftRightArrow',
		'.8,0 .5,.25 .2,0 0,.5 .2,1 .5,.75 .8,1 1,.5',
	],
	[
		'upDownArrow',
		'.5,0 0,.2 .25,.5 0,.8 .5,1 1,.8 .75,.5 1,.2',
	],
	[
		'explosion1',
		'.672,0 0,.399 .393,1 1,.615',
	],
	[
		'explosion2',
		'.45,.087 0,.596 .538,.872 1,.308',
	],
	[
		'lightningBolt',
		'.392,0 0,.18 .233,.449 .464,.691 1,1 .767,.556 .595,.281',
	],
	[
		'heart',
		'.503,.101 .136,.5 .503,1 .864,.5',
	],
	[
		'leftArrowCallout',
		'.667,0 0,.5 .667,1 1,.5',
	],
	[
		'rightArrowCallout',
		'.333,0 0,.5 .333,1 1,.5',
	],
	[
		'bevel',
		'0,.5 0,.5,.125,0 .5,1 .5,1,0,-.125 1,.5 1,.5,-.125,0 .5,0 .5,0,0,.125',
	],
	[
		'rightBracket',
		'0,0 0,1 1,.5',
	],
	[
		'rightBrace',
		'0,0 1,.5 0,1',
	],
	[
		'leftUpArrow',
		'.714,0 .429,.286 .286,.429 0,.714 .286,1 .571,.857 .857,.571 1,.286',
	],
	[
		'bentUpArrow',
		'.714,0 .429,.333 0,.833 .429,1 .857,.694 1,.333',
	],
	[
		'bentArrow',
		'.7,0 .7,.563 .15,1 1,.281',
	],
	[
		'notchedRightArrow',
		'.75,0 .125,.5 .75,1 1,.5',
	],
	[
		'blockArc',
		'.5,0 .125,.5 .5,.25 .875,.5',
	],
	[
		'verticalScroll',
		'.5,0 0,.5,.125,0 .5,1 1,.5,-.125,0',
	],
	[
		'horizontalScroll',
		'.5,0,0,.125 0,.5 .5,1,0,-.125 1,.5',
	],
	[
		'uTurnArrow',
		'.428,0 .141,1 .45,.385 .725,.661 1,.385',
	],
	[
		'curvedRightArrow',
		'0,.45 .667,.98 1,.8 .667,.58 1,.1',
	],
	[
		'curvedLeftArrow',
		'0,.1 .333,.58 0,.8 .333,.98 1,.45',
	],
	[
		'curvedUpArrow',
		'.8,0 .58,.333 .1,0 .45,1 .98,.333',
	],
	[
		'curvedDownArrow',
		'.45,0 .1,1 .58,.667 .8,1 .98,.667',
	],
	[
		'cloudCallout',
		'.003,.5 .5,1 1,.5 .5,.057 .062,1.2',
	],
	[
		'ellipseRibbonDown',
		'.5,.25 .125,.43 .5,1 .875,.43',
	],
	[
		'ellipseRibbonUp',
		'.5,0 .125,.57 .5,.75 .875,.57',
	],
	[
		'flowchartData',
		'.6,0 .5,0 .1,.5 .4,1 .5,1 .9,.5',
	],
	[
		'flowchartDocument',
		'.5,0 0,.5 .5,.934 1,.5',
	],
	[
		'flowchartMultidocument',
		'.569,0 0,.5 .43,.962 1,.5',
	],
	[
		'flowchartManualInput',
		'.5,.1 0,.5 .5,1 1,.5',
	],
	[
		'flowchartManualOperation',
		'.5,0 .1,.5 .5,1 .9,.5',
	],
	[
		'flowchartPunchedTape',
		'.5,.1 0,.5 .5,.9 1,.5',
	],
	[
		'flowchartCollate',
		'.5,0 .5,.5 .5,1',
	],
	[
		'flowchartOfflineStorage',
		'.75,.5 .5,1 .25,.5 .5,0',
	],
	[
		'flowchartStoredData',
		'.5,0 0,.5 .5,1 .833,.5',
	],
	[
		'flowchartMagneticDisk',
		'.5,.333 .5,0 0,.5 .5,1 1,.5',
	],
	[
		'flowchartDirectAccessStorage',
		'.5,0 0,.5 .5,1 .667,.5 1,.5',
	],
	[
		'leftRightUpArrow',
		'.5,0 0,.714 .5,.857 1,.714',
	],
	[
		'moon',
		'1,0 0,.5 1,1 .5,.5',
	],
	[
		'doubleWave',
		'.5,.065 0,.5 .5,.935 1,.5',
	],
];
/** Shapes whose handles move a line outside of the outline the sites are on. */
const FREE_HANDLES = /^(accent|border)*callout/i;
const PICTURE_CONTROL = 201;
const FIRST_WORD_ART = 136;
const LAST_WORD_ART = 175;

let table: Map<string, (number[] | undefined)[]> | undefined;
function measured(name: string): (number[] | undefined)[] | undefined {
	table ??= new Map(
		SITES.flatMap(([names, sites]) => {
			const values = sites.split(' ').map((site) => (site === '-' ? undefined : site.split(',').map(Number)));
			return names.split(' ').map((item) => [item, values] as const);
		}),
	);
	return table.get(name);
}

/** Place of a site on the sheet, with the shape turned and flipped. */
export function sitePosition(
	{ left, top, width, height, rotation, flipH, flipV }: ShapeFrame,
	at: readonly [number, number],
): { x: number; y: number } {
	const across = flipH ? 1 - at[0] : at[0];
	const down = flipV ? 1 - at[1] : at[1];
	const dx = (across - 0.5) * width;
	const dy = (down - 0.5) * height;
	const angle = (rotation * Math.PI) / 180;
	const turned = 1 - Math.cos(angle);
	// Counted from the corner, so that a site on the edge of an upright shape is exactly there.
	return {
		x: left + across * width - (dx * turned + dy * Math.sin(angle)),
		y: top + down * height - (dy * turned - dx * Math.sin(angle)),
	};
}

/**
 * Sites of a preset with moved handles. The formulas count the sites in
 * another order, which the positions they have by default tell.
 */
function adjusted(node: ArtNode, type: number, name: string, width: number, height: number): Site[] | undefined {
	const plain = { ...node, children: node.children!.filter((child) => child.type === OA.FSP) };
	const usual = measured(name);
	try {
		const before = connectionSites(plain, type, width, height);
		const after = connectionSites(node, type, width, height);
		if (!usual || !before || !after) return undefined;
		const side = Math.min(width, height);
		const taken = new Set<number>();
		const sites = usual.map((site) => {
			if (!site) return undefined;
			const [x, y] = place(site, width, height, side);
			const at = before.findIndex((item, i) => !taken.has(i) && Math.abs(item[0] - x) < 0.01 && Math.abs(item[1] - y) < 0.01);
			taken.add(at);
			return after[at];
		});
		return taken.has(-1) ? undefined : sites;
	} catch (error) {
		if (error instanceof PptEditRefusal) return undefined;
		throw error;
	}
}
const place = ([x = 0, y = 0, dx = 0, dy = 0]: readonly number[], width: number, height: number, side: number): [number, number] => [
	x + (width ? (dx * side) / width : 0),
	y + (height ? (dy * side) / height : 0),
];

/** Positions of the sites of a shape as fractions of its frame; undefined when unknown. */
export function sitesOf(node: ArtNode, { width, height }: { width: number; height: number }): Site[] | undefined {
	if (shapeFlags(node) & FSP.group) return undefined;
	const type = childOf(node, OA.FSP)!.instance;
	const fixed = FIXED.get(type === PICTURE_CONTROL ? 1 : type);
	if (fixed) return [...fixed];
	if (isOutline(node)) return freeformSites(node);
	if (type >= FIRST_WORD_ART && type <= LAST_WORD_ART) return [...RECTANGLE];
	const name = presetName(type);
	if (!name) return undefined;
	if (readAdjustments(node).length && !FREE_HANDLES.test(name)) return adjusted(node, type, name, width, height);
	const side = Math.min(width, height);
	return measured(name)?.map((site) => site && place(site, width, height, side));
}
