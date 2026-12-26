/**
 * Preset shapes in both formats: the names of the OOXML presets, and how the
 * adjustments of the binary format ([MS-ODRAW] 2.3.6.10) become those of
 * DrawingML (ECMA-376 part 1, 20.1.9.5).
 *
 * The rules were measured in PowerPoint 16 with 15,708 shapes that it converted
 * from the binary format, and checked on 3,908 that it converted to it.
 *
 * @module ppt/ooxml/preset-map
 */

import { presetName } from '../edit/shape-presets.js';

/**
 * Rules and the shapes that follow them. A rule is `name:side:offset:terms`: the sum
 * of the terms and the offset, in 21600ths, of a length. The length is that of the
 * shape itself, or with a side `w` or `h` the width or height in units of the shorter
 * side. `name=value` never changes. A shape is written `binary=ooxml@defaults`.
 */
const RULES: ReadonlyArray<readonly [rules: string, shapes: string]> = [
	// Without adjustments.
	['', `rectangle=rect textBox=rect ellipse diamond rightTriangle=rtTriangle star5 pentagon explosion1=irregularSeal1 explosion2=irregularSeal2 lightningBolt flowchartProcess=flowChartProcess flowchartDecision=flowChartDecision flowchartData=flowChartInputOutput flowchartPredefinedProcess=flowChartPredefinedProcess flowchartInternalStorage=flowChartInternalStorage flowchartDocument=flowChartDocument flowchartMultidocument=flowChartMultidocument flowchartTerminator=flowChartTerminator flowchartPreparation=flowChartPreparation flowchartManualInput=flowChartManualInput flowchartManualOperation=flowChartManualOperation flowchartConnector=flowChartConnector flowchartCard=flowChartPunchedCard flowchartPunchedTape=flowChartPunchedTape flowchartSummingJunction=flowChartSummingJunction flowchartOr=flowChartOr flowchartCollate=flowChartCollate flowchartSort=flowChartSort flowchartExtract=flowChartExtract flowchartMerge=flowChartMerge flowchartOfflineStorage=flowChartOfflineStorage flowchartStoredData=flowChartOnlineStorage flowchartSequentialAccessStorage=flowChartMagneticTape flowchartMagneticDisk=flowChartMagneticDisk flowchartDirectAccessStorage=flowChartMagneticDrum flowchartDisplay=flowChartDisplay flowchartDelay=flowChartDelay flowchartAlternateProcess=flowChartAlternateProcess flowchartOffpageConnector=flowChartOffpageConnector actionButtonCustom=actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation actionButtonForward=actionButtonForwardNext actionButtonBack=actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie line straightConnector=straightConnector1 elbowConnector2=bentConnector2 curvedConnector2`],
	['adj::0:b0', 'roundedRectangle=roundRect@3600 triangle@10800 octagon@6326 plus@5400 cube@5400 plaque@3600 bevel@2700 verticalScroll@2700 horizontalScroll@2700 sun@5400 moon@10800 bracketPair@3600 bracePair@1800'],
	['adj:w:0:b0', 'parallelogram@5400'],
	['adj:w:0:b0 vf=115470', 'hexagon@5400'],
	['adj1::21600:-2b1 adj2:w:21600:-b0', 'rightArrow@16200,5400 thickArrow=rightArrow@16200,5400 notchedRightArrow@16200,5400'],
	['adj:w:21600:-b0', 'pentagonArrow=homePlate@16200 chevron@16200'],
	['adj::10800:-b0', 'star16@2700 seal=star16@2700 star8@2538 star32@2700 star24@2700 star4@8100'],
	['adj:h:0:b0', 'can@5400 leftBracket@1800 rightBracket@1800'],
	['adj1::0:b3 adj2::0:b2 adj3::0:b1 adj4::0:b0', 'callout1@-8280,24300,-1800,4050 accentCallout1@-8280,24300,-1800,4050 borderCallout1@-8280,24300,-1800,4050 accentBorderCallout1@-8280,24300,-1800,4050 callout90=callout1@-1800,24300,-1800,4050 accentCallout90=callout1@-1800,24300,-1800,4050 borderCallout90=borderCallout1@-1800,24300,-1800,4050 accentBorderCallout90=borderCallout1@-1800,24300,-1800,4050'],
	['adj1::0:b5 adj2::0:b4 adj3::0:b3 adj4::0:b2 adj5::0:b1 adj6::0:b0', 'callout2@-10080,24300,-3600,4050,-1800,4050 accentCallout2@-10080,24300,-3600,4050,-1800,4050 borderCallout2@-10080,24300,-3600,4050,-1800,4050 accentBorderCallout2@-10080,24300,-3600,4050,-1800,4050'],
	['adj1::0:b7 adj2::0:b6 adj3::0:b5 adj4::0:b4 adj5::0:b3 adj6::0:b2 adj7::0:b1 adj8::0:b0', 'callout3@23400,24400,25200,21600,25200,4050,23400,4050 accentCallout3@23400,24400,25200,21600,25200,4050,23400,4050 borderCallout3@23400,24400,25200,21600,25200,4050,23400,4050 accentBorderCallout3@23400,24400,25200,21600,25200,4050,23400,4050'],
	['adj1::0:b1 adj2::21600:-2b0', 'ribbonDown=ribbon@5400,2700'],
	['adj1::21600:-b1 adj2::21600:-2b0', 'ribbonUp=ribbon2@5400,18900'],
	['adj1::-10800:b0 adj2::-10800:b1', 'rectangularCallout=wedgeRectCallout@1350,25920 ovalCallout=wedgeEllipseCallout@1350,25920 cloudCallout@1350,25920'],
	['adj1::-10800:b0 adj2::-10800:b1 adj3=16667', 'roundedRectangularCallout=wedgeRoundRectCallout@1350,25920'],
	['adj1::-10800:b0 adj2=66667 adj3=16667', 'balloon=wedgeRoundRectCallout@1800'],
	['adj1::0:b0 adj2::-10800:b1', 'wave@2809,10800 doubleWave@1404,10800'],
	['adj::21600:-b0', 'foldedCorner@18900'],
	['adj1::21600:-2b1 adj2:w:0:b0', 'leftArrow@5400,5400 leftRightArrow@4320,5400'],
	['adj1::21600:-2b1 adj2:h:21600:-b0', 'downArrow@16200,5400'],
	['adj1::21600:-2b1 adj2:h:0:b0', 'upArrow@5400,5400'],
	['adj1::21600:-2b0 adj2:h:0:b1', 'upDownArrow@5400,4320'],
	['adj1:h:21600:-2b3 adj2:h:10800:-b1 adj3:w:0:b2 adj4::21600:-b0', 'leftArrowCallout@7200,5400,3600,8100'],
	['adj1:h:21600:-2b3 adj2:h:10800:-b1 adj3:w:21600:-b2 adj4::0:b0', 'rightArrowCallout@14400,5400,18000,8100'],
	['adj1:w:21600:-2b3 adj2:w:10800:-b1 adj3:h:0:b2 adj4::21600:-b0', 'upArrowCallout@7200,5400,3600,8100'],
	['adj1:w:21600:-2b3 adj2:w:10800:-b1 adj3:h:21600:-b2 adj4::0:b0', 'downArrowCallout@14400,5400,18000,8100'],
	['adj1:h:21600:-2b3 adj2:h:10800:-b1 adj3:w:0:b2 adj4::21600:-2b0', 'leftRightArrowCallout@5400,5400,2700,8100'],
	['adj1:w:21600:-2b3 adj2:w:10800:-b1 adj3:h:0:b2 adj4::21600:-2b0', 'upDownArrowCallout@5400,5400,2700,8100'],
	['adj1:h:0:b0 adj2::0:b1', 'leftBrace@1800,10800 rightBrace@1800,10800'],
	['adj::-16515:b0', 'smileyFace@17520'],
	['adj1:h:-21600:-b0+2b1 adj2:h:21600:-b0 adj3:w:21600:-b2', 'curvedRightArrow@12960,19440,14400'],
	['adj1:h:-21600:-b0+2b1 adj2:h:21600:-b0 adj3:w:0:b2', 'curvedLeftArrow@12960,19440,7200'],
	['adj1:w:-21600:-b0+2b1 adj2:w:21600:-b0 adj3:h:0:b2', 'curvedUpArrow@12960,19440,7200'],
	['adj1:w:-21600:-b0+2b1 adj2:w:21600:-b0 adj3:h:21600:-b2', 'curvedDownArrow@12960,19440,14400'],
	['adj1::0:b1 adj2::21600:-2b0 adj3::21600:-b2', 'ellipseRibbonDown=ellipseRibbon@5400,5400,18900'],
	['adj1::21600:-b1 adj2::21600:-2b0 adj3::0:b2', 'ellipseRibbonUp=ellipseRibbon2@5400,16200,2700'],
	['adj1::0:b0', 'elbowConnector3=bentConnector3@10800 curvedConnector3@10800'],
	['adj1::0:b0 adj2::0:b1', 'elbowConnector4=bentConnector4@10800,10800 curvedConnector4@10800,10800'],
	['adj1::0:b0 adj2::0:b1 adj3::0:b2', 'elbowConnector5=bentConnector5@10800,10800,10800 curvedConnector5@10800,10800,10800'],
];
const SCALE = 100000 / 21600;

interface Term {
	name: string;
	side: string;
	/** A constant in OOXML units when there are no factors, else an offset in 21600ths. */
	offset: number;
	factors: Array<readonly [index: number, factor: number]>;
}
interface Preset {
	/** Value of ST_ShapeType. */
	name: string;
	terms: readonly Term[];
	defaults: readonly number[];
}
const PRESETS = new Map<string, Preset>(
	RULES.flatMap(([rules, shapes]) => {
		const terms = rules.split(' ').filter(Boolean).map((rule): Term => {
			const [name, constant] = rule.split('=') as [string, string?];
			if (constant) return { name, side: '', offset: Number(constant), factors: [] };
			const [key, side, offset, sum] = rule.split(':') as [string, string, string, string];
			return { name: key, side, offset: Number(offset), factors: [...sum.matchAll(/([+-]?\d*)b(\d)/g)].map(([, factor, index]) => [Number(index), factor === '' || factor === '+' ? 1 : factor === '-' ? -1 : Number(factor)] as const) };
		});
		return shapes.split(/\s+/).map((shape): [string, Preset] => {
			const [names, defaults = ''] = shape.split('@') as [string, string?];
			const [binary, ooxml = binary] = names.split('=') as [string, string?];
			return [binary, { name: ooxml, terms, defaults: defaults ? defaults.split(',').map(Number) : [] }];
		});
	}),
);

/** A preset of DrawingML with all of its adjustments; PowerPoint takes a file as damaged when it lists only some. */
export interface OoxmlPreset {
	name: string;
	adjustments: Array<{ name: string; value: number; fixed: boolean }>;
}
/**
 * The OOXML preset that shows a binary shape of this type, size and adjustments.
 * Undefined for types that PowerPoint 16 turns into freeforms, because their outline
 * stretches in another way: trapezoid, arc, donut, block arrows with a bend and others.
 */
export function ooxmlPreset(type: number, stored: readonly (number | undefined)[], width: number, height: number): OoxmlPreset | undefined {
	const preset = PRESETS.get(presetName(type) ?? '');
	if (!preset) return undefined;
	const short = Math.min(width, height) || 1;
	const value = (index: number): number => stored[index] ?? preset.defaults[index]!;
	return {
		name: preset.name,
		adjustments: preset.terms.map(({ name, side, offset, factors }) => ({
			name,
			fixed: !factors.length,
			value: factors.length ? Math.round(factors.reduce((sum, [index, factor]) => sum + factor * value(index), offset) * SCALE * (side === 'w' ? width / short : side === 'h' ? height / short : 1)) : offset,
		})),
	};
}

/** The binary type and adjustments of an OOXML preset; undefined where the binary format has no such outline. */
export function binaryPreset(name: string, adjustments: ReadonlyMap<string, number>, width: number, height: number): { type: string; adjustments: (number | undefined)[] } | undefined {
	const found = [...PRESETS].find(([, preset]) => preset.name === name);
	if (!found) return undefined;
	const [type, { terms, defaults }] = found;
	const short = Math.min(width, height) || 1;
	const values: (number | undefined)[] = [...defaults];
	// A rule with two terms needs the one that another rule states alone.
	for (const { name: key, side, offset, factors } of [...terms].sort((a, b) => a.factors.length - b.factors.length)) {
		const given = adjustments.get(key);
		if (given === undefined || !factors.length) continue;
		const rest = factors.slice(0, -1).reduce((sum, [index, factor]) => sum + factor * values[index]!, offset);
		const [index, factor] = factors[factors.length - 1]!;
		values[index] = Math.round((given / SCALE / (side === 'w' ? width / short : side === 'h' ? height / short : 1) - rest) / factor);
	}
	return { type, adjustments: values.map((value, i) => (value === defaults[i] ? undefined : value)) };
}
