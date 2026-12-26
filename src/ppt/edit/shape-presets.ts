/**
 * Names of the preset shapes, indexed by MSOSPT value ([MS-ODRAW] 2.4.24).
 * WordArt text shapes (24-31, 136-175) have no name here.
 *
 * @module ppt/edit/shape-presets
 */

const NAMES = [
	'freeform rectangle roundedRectangle ellipse diamond triangle rightTriangle parallelogram trapezoid hexagon',
	'octagon plus star5 rightArrow thickArrow pentagonArrow cube balloon seal arc',
	'line plaque can donut - - - - - -',
	'- - straightConnector elbowConnector2 elbowConnector3 elbowConnector4 elbowConnector5 curvedConnector2 curvedConnector3 curvedConnector4',
	'curvedConnector5 callout1 callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3',
	'accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 ribbonDown ribbonUp chevron pentagon noSymbol star8 star16',
	'star32 rectangularCallout roundedRectangularCallout ovalCallout wave foldedCorner leftArrow downArrow upArrow leftRightArrow',
	'upDownArrow explosion1 explosion2 lightningBolt heart pictureFrame quadArrow leftArrowCallout rightArrowCallout upArrowCallout',
	'downArrowCallout leftRightArrowCallout upDownArrowCallout quadArrowCallout bevel leftBracket rightBracket leftBrace rightBrace leftUpArrow',
	'bentUpArrow bentArrow star24 stripedRightArrow notchedRightArrow blockArc smileyFace verticalScroll horizontalScroll circularArrow',
	'notchedCircularArrow uTurnArrow curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow cloudCallout ellipseRibbonDown ellipseRibbonUp flowchartProcess',
	'flowchartDecision flowchartData flowchartPredefinedProcess flowchartInternalStorage flowchartDocument flowchartMultidocument flowchartTerminator flowchartPreparation flowchartManualInput flowchartManualOperation',
	'flowchartConnector flowchartCard flowchartPunchedTape flowchartSummingJunction flowchartOr flowchartCollate flowchartSort flowchartExtract flowchartMerge flowchartOfflineStorage',
	'flowchartStoredData flowchartSequentialAccessStorage flowchartMagneticDisk flowchartDirectAccessStorage flowchartDisplay flowchartDelay - - - -',
	'- - - - - - - - - -',
	'- - - - - - - - - -',
	'- - - - - - - - - -',
	'- - - - - - flowchartAlternateProcess flowchartOffpageConnector callout90 accentCallout90',
	'borderCallout90 accentBorderCallout90 leftRightUpArrow sun moon bracketPair bracePair star4 doubleWave actionButtonCustom',
	'actionButtonHome actionButtonHelp actionButtonInformation actionButtonForward actionButtonBack actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound',
	'actionButtonMovie hostControl textBox',
].flatMap((row) => row.split(' '));

/** Name of a shape type, or undefined for text effects and unknown values. */
export const presetName = (type: number): string | undefined => {
	const name = NAMES[type];
	return name === '-' ? undefined : name;
};
/** Types that need more than a frame: custom geometry, lines, pictures, controls and text boxes. */
const SPECIAL = new Set(['-', 'freeform', 'line', 'pictureFrame', 'hostControl', 'textBox']);
/** Value of a preset that can be drawn from its frame alone. */
export function presetType(name: string): number | undefined {
	const type = NAMES.indexOf(name);
	return type < 0 || SPECIAL.has(name) || (type >= 32 && type <= 40) ? undefined : type;
}
export const presetNames = (): string[] => NAMES.filter((name) => presetType(name) !== undefined);
/** Value of any shape with a name, also of those that need more than a frame. */
export const typeOfPreset = (name: string): number | undefined => {
	const type = NAMES.indexOf(name);
	return type < 0 || name === '-' ? undefined : type;
};
