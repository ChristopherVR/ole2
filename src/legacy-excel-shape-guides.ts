/**
 * Preset outlines of DrawingML by the shape type of the records (MSOSPT), with
 * their guides. Measured from the shapes that Excel 16 converts.
 *
 * A guide is `name:standard:side:constant:terms`. A term `i*m` adds m times
 * adjustment i, whose unit is 1/21600 of the shape where that of a guide is
 * 1/100000. `w` or `h` says that the guide counts in the shorter side of the
 * shape and the adjustment in its width or height. `@` gives the standard value of
 * an adjustment that shares its guide with another one.
 *
 * Types that Excel turns into freeforms, because the preset of DrawingML has
 * another outline, are left out.
 *
 * @module legacy-excel-shape-guides
 */

const PRESETS: Readonly<Record<number, string>> = {
	1: 'rect',
	2: 'roundRect adj:16667::0:0*1',
	3: 'ellipse',
	4: 'diamond',
	5: 'triangle adj:50000::0:0*1',
	6: 'rtTriangle',
	7: 'parallelogram adj:25000:w:0:0*1',
	9: 'hexagon adj:25000:w:0:0*1 vf:115470::0:',
	10: 'octagon adj:29287::0:0*1',
	11: 'plus adj:25000::0:0*1',
	12: 'star5',
	13: 'rightArrow adj1:50000::100000:1*-2 adj2:25000:w:100000:0*-1',
	15: 'homePlate adj:25000:w:100000:0*-1',
	16: 'cube adj:25000::0:0*1',
	20: 'line',
	21: 'plaque adj:16667::0:0*1',
	22: 'can adj:25000:h:0:0*1',
	32: 'straightConnector1',
	34: 'bentConnector3 adj1:50000::0:0*1',
	38: 'curvedConnector3 adj1:50000::0:0*1',
	41: 'callout1 adj1:18750::0:3*1 adj2:-8333::0:2*1 adj3:112500::0:1*1 adj4:-38333::0:0*1',
	42: 'callout2 adj1:18750::0:5*1 adj2:-8333::0:4*1 adj3:18750::0:3*1 adj4:-16667::0:2*1 adj5:112500::0:1*1 adj6:-46667::0:0*1',
	43: 'callout3 adj1:18750::0:7*1 adj2:108333::0:6*1 adj3:18750::0:5*1 adj4:116667::0:4*1 adj5:100000::0:3*1 adj6:116667::0:2*1 adj7:112963::0:1*1 adj8:108333::0:0*1',
	44: 'accentCallout1 adj1:18750::0:3*1 adj2:-8333::0:2*1 adj3:112500::0:1*1 adj4:-38333::0:0*1',
	45: 'accentCallout2 adj1:18750::0:5*1 adj2:-8333::0:4*1 adj3:18750::0:3*1 adj4:-16667::0:2*1 adj5:112500::0:1*1 adj6:-46667::0:0*1',
	46: 'accentCallout3 adj1:18750::0:7*1 adj2:108333::0:6*1 adj3:18750::0:5*1 adj4:116667::0:4*1 adj5:100000::0:3*1 adj6:116667::0:2*1 adj7:112963::0:1*1 adj8:108333::0:0*1',
	47: 'borderCallout1 adj1:18750::0:3*1 adj2:-8333::0:2*1 adj3:112500::0:1*1 adj4:-38333::0:0*1',
	48: 'borderCallout2 adj1:18750::0:5*1 adj2:-8333::0:4*1 adj3:18750::0:3*1 adj4:-16667::0:2*1 adj5:112500::0:1*1 adj6:-46667::0:0*1',
	49: 'borderCallout3 adj1:18750::0:7*1 adj2:108333::0:6*1 adj3:18750::0:5*1 adj4:116667::0:4*1 adj5:100000::0:3*1 adj6:116667::0:2*1 adj7:112963::0:1*1 adj8:108333::0:0*1',
	50: 'accentBorderCallout1 adj1:18750::0:3*1 adj2:-8333::0:2*1 adj3:112500::0:1*1 adj4:-38333::0:0*1',
	51: 'accentBorderCallout2 adj1:18750::0:5*1 adj2:-8333::0:4*1 adj3:18750::0:3*1 adj4:-16667::0:2*1 adj5:112500::0:1*1 adj6:-46667::0:0*1',
	52: 'accentBorderCallout3 adj1:18750::0:7*1 adj2:108333::0:6*1 adj3:18750::0:5*1 adj4:116667::0:4*1 adj5:100000::0:3*1 adj6:116667::0:2*1 adj7:112963::0:1*1 adj8:108333::0:0*1',
	53: 'ribbon adj1:12500::0:1*1 adj2:50000::100000:0*-2',
	54: 'ribbon2 adj1:12500::100000:1*-1 adj2:50000::100000:0*-2',
	55: 'chevron adj:25000:w:100000:0*-1',
	56: 'pentagon',
	58: 'star8 adj:38250::50000:0*-1',
	59: 'star16 adj:37500::50000:0*-1',
	60: 'star32 adj:37500::50000:0*-1',
	61: 'wedgeRectCallout adj1:-43750::-50000:0*1 adj2:70000::-50000:1*1',
	62: 'wedgeRoundRectCallout adj1:-43750::-50000:0*1 adj2:70000::-50000:1*1 adj3:16667::0:',
	63: 'wedgeEllipseCallout adj1:-43750::-50000:0*1 adj2:70000::-50000:1*1',
	64: 'wave adj1:13005::0:0*1 adj2:0::-50000:1*1',
	65: 'foldedCorner adj:12500::100000:0*-1',
	66: 'leftArrow adj1:50000::100000:1*-2 adj2:25000:w:0:0*1',
	67: 'downArrow adj1:50000::100000:1*-2 adj2:25000:h:100000:0*-1',
	68: 'upArrow adj1:50000::100000:1*-2 adj2:25000:h:0:0*1',
	69: 'leftRightArrow adj1:50000::100000:1*-2 adj2:20000:w:0:0*1',
	70: 'upDownArrow adj1:50000::100000:0*-2 adj2:20000:h:0:1*1',
	71: 'irregularSeal1',
	72: 'irregularSeal2',
	73: 'lightningBolt',
	77: 'leftArrowCallout adj1:25000:h:100000:3*-2 adj2:25000:h:50000:1*-1 adj3:16667:w:0:2*1 adj4:66667::100000:0*-1',
	78: 'rightArrowCallout adj1:25000:h:100000:3*-2 adj2:25000:h:50000:1*-1 adj3:16667:w:100000:2*-1 adj4:66667::0:0*1',
	79: 'upArrowCallout adj1:25000:w:100000:3*-2 adj2:25000:w:50000:1*-1 adj3:16667:h:0:2*1 adj4:66667::100000:0*-1',
	80: 'downArrowCallout adj1:25000:w:100000:3*-2 adj2:25000:w:50000:1*-1 adj3:16667:h:100000:2*-1 adj4:66667::0:0*1',
	81: 'leftRightArrowCallout adj1:25000:h:100000:3*-2 adj2:25000:h:50000:1*-1 adj3:12500:w:0:2*1 adj4:50000::100000:0*-2',
	82: 'upDownArrowCallout adj1:25000:w:100000:3*-2 adj2:25000:w:50000:1*-1 adj3:12500:h:0:2*1 adj4:50000::100000:0*-2',
	84: 'bevel adj:12500::0:0*1',
	85: 'leftBracket adj:8333:h:0:0*1',
	86: 'rightBracket adj:8333:h:0:0*1',
	87: 'leftBrace adj1:8333:h:0:0*1 adj2:50000::0:1*1',
	88: 'rightBrace adj1:8333:h:0:0*1 adj2:50000::0:1*1',
	92: 'star24 adj:37500::50000:0*-1',
	94: 'notchedRightArrow adj1:50000::100000:1*-2 adj2:25000:w:100000:0*-1',
	96: 'smileyFace adj:4653::-76458:0*1',
	97: 'verticalScroll adj:12500::0:0*1',
	98: 'horizontalScroll adj:12500::0:0*1',
	102: 'curvedRightArrow adj1:20000:h:-100000:0*-1@12960/1*2@19440 adj2:40000:h:100000:0*-1 adj3:33333:w:100000:2*-1',
	103: 'curvedLeftArrow adj1:20000:h:-100000:0*-1@12960/1*2@19440 adj2:40000:h:100000:0*-1 adj3:33333:w:0:2*1',
	104: 'curvedUpArrow adj1:20000:w:-100000:0*-1@12960/1*2@19440 adj2:40000:w:100000:0*-1 adj3:33333:h:0:2*1',
	105: 'curvedDownArrow adj1:20000:w:-100000:0*-1@12960/1*2@19440 adj2:40000:w:100000:0*-1 adj3:33333:h:100000:2*-1',
	106: 'cloudCallout adj1:-43750::-50000:0*1 adj2:70000::-50000:1*1',
	107: 'ellipseRibbon adj1:25000::0:1*1 adj2:50000::100000:0*-2 adj3:12500::100000:2*-1',
	108: 'ellipseRibbon2 adj1:25000::100000:1*-1 adj2:50000::100000:0*-2 adj3:12500::0:2*1',
	109: 'flowChartProcess',
	110: 'flowChartDecision',
	111: 'flowChartInputOutput',
	112: 'flowChartPredefinedProcess',
	113: 'flowChartInternalStorage',
	114: 'flowChartDocument',
	115: 'flowChartMultidocument',
	116: 'flowChartTerminator',
	117: 'flowChartPreparation',
	118: 'flowChartManualInput',
	119: 'flowChartManualOperation',
	120: 'flowChartConnector',
	121: 'flowChartPunchedCard',
	122: 'flowChartPunchedTape',
	123: 'flowChartSummingJunction',
	124: 'flowChartOr',
	125: 'flowChartCollate',
	126: 'flowChartSort',
	127: 'flowChartExtract',
	128: 'flowChartMerge',
	129: 'flowChartOfflineStorage',
	130: 'flowChartOnlineStorage',
	131: 'flowChartMagneticTape',
	132: 'flowChartMagneticDisk',
	133: 'flowChartMagneticDrum',
	134: 'flowChartDisplay',
	135: 'flowChartDelay',
	176: 'flowChartAlternateProcess',
	177: 'flowChartOffpageConnector',
	183: 'sun adj:25000::0:0*1',
	184: 'moon adj:50000::0:0*1',
	185: 'bracketPair adj:16667::0:0*1',
	186: 'bracePair adj:8333::0:0*1',
	187: 'star4 adj:12500::50000:0*-1',
	188: 'doubleWave adj1:6500::0:0*1 adj2:0::-50000:1*1',
	189: 'actionButtonBlank',
	190: 'actionButtonHome',
	191: 'actionButtonHelp',
	192: 'actionButtonInformation',
	193: 'actionButtonForwardNext',
	194: 'actionButtonBackPrevious',
	195: 'actionButtonEnd',
	196: 'actionButtonBeginning',
	197: 'actionButtonReturn',
	198: 'actionButtonDocument',
	199: 'actionButtonSound',
	200: 'actionButtonMovie',
};

const BINARY = 21600;
const DRAWING = 100000;

export interface PresetOutline {
	/** Name of the outline, such as `roundRect`. */
	name: string;
	guides: { name: string; value: number }[];
}

/** The outline of a shape type with its adjustments, for a shape of this size; undefined when DrawingML has no such outline. */
export function presetOutline(type: number, adjustments: readonly (number | undefined)[], { width, height }: { width: number; height: number }): PresetOutline | undefined {
	const [name, ...guides] = PRESETS[type]?.split(' ') ?? [];
	if (!name) return undefined;
	const shorter = Math.min(width, height);
	return {
		name,
		guides: guides.map((text) => {
			const [guide, standard, side, constant, formula] = text.split(':') as [string, string, string, string, string];
			const scale = side && shorter > 0 ? (side === 'w' ? width : height) / shorter : 1;
			const terms = formula ? formula.split('/').map((term) => /^(\d)\*(-?\d)(?:@(\d+))?$/.exec(term)!) : [];
			if (!terms.some(([, index]) => adjustments[Number(index)] !== undefined)) return { name: guide, value: Math.round(Number(standard) * scale) };
			const sum = terms.reduce((total, [, index, times, usual]) => total + ((adjustments[Number(index)] ?? Number(usual ?? 0)) * Number(times) * DRAWING) / BINARY, Number(constant));
			return { name: guide, value: Math.round(sum * scale) };
		}),
	};
}
