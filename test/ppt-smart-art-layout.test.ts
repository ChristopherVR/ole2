import { describe, expect, it } from 'vitest';
import { PptDocument, type PptFallbackRequest, type PptShape, type PptSmartArtOptions } from '../src/ppt-document.js';
import { layOutGraphic } from '../src/ppt/diagram/index.js';
import { readLayout, Unlaid } from '../src/ppt/diagram/definition.js';
import { isProven, layoutId } from '../src/ppt/diagram/proven.js';
import { stockColors, stockStyle } from '../src/ppt/diagram/stock.js';
import { parseXml, writeXml } from '../src/ppt/ooxml/xml.js';
import { drawDiagram } from '../src/ppt/render/diagram-picture.js';
import type { Theme } from '../src/ppt/render/theme.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/animation-copy.ppt');
const BASE = 'urn:microsoft.com/office/officeart/2005/8/';
const deck = (fallbackPicture?: (request: PptFallbackRequest) => Uint8Array | undefined): PptDocument => new PptDocument(DECK, { ooxmlMirror: 'update', ...(fallbackPicture ? { fallbackPicture } : {}) });
const part = (shape: PptShape, name: RegExp): string => {
	const zip = new ZipPackage(shape.ooxmlCopy!.data);
	return new TextDecoder().decode(zip.read(zip.names.find((item) => name.test(item))!));
};
const nodesOf = (tree: string): { text: string; level: number }[] => tree.split('|').map((text) => ({ text: text.replace(/^-+/, ''), level: 1 + /^-*/.exec(text)![0].length }));
interface Drawn { readonly place: readonly number[]; readonly size: number; readonly text: string }
const shapesIn = (xml: string): Drawn[] =>
	[...xml.matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/g)].map(([shape]) => ({
		place: /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(shape)!.slice(1).map(Number),
		size: Number(/ sz="(\d+)"/.exec(shape)?.[1] ?? 0) / 100,
		text: [...shape.matchAll(/<a:t>([^<]*)/g)].map((item) => item[1]).join('|'),
	}));
const added = (layout: string, tree: string, width: number, height: number, more: Partial<PptSmartArtOptions> = {}): PptShape =>
	deck().slides[0]!.addSmartArt({ bounds: { x: 80, y: 80, width: width * 8, height: height * 8 }, layout: BASE + 'layout/' + layout, nodes: nodesOf(tree), ...more });
const drawing = (shape: PptShape): string => part(shape, /drawing1\.xml$/);
/** Every value within 0.4 % of the width of the frame, as measured drawings are compared. */
function expectPlaces(found: readonly Drawn[], expected: readonly (readonly number[])[], width: number): void {
	expect(found).toHaveLength(expected.length);
	expected.forEach((place, i) => place.forEach((value, k) => expect(Math.abs(found[i]!.place[k]! - value), `shape ${i}`).toBeLessThan(width * 12700 * 0.004)));
}

const THEME: Theme = { fonts: { major: 'Aptos', minor: 'Aptos' }, colors: new Map([['dk1', '000000'], ['lt1', 'FFFFFF'], ['tx1', '000000'], ['bg1', 'FFFFFF'], ['accent1', '336699']]), fills: ['a', 'b', 'c'].map(() => parseXml('<a:solidFill xmlns:a="a"><a:schemeClr val="phClr"/></a:solidFill>').root), lines: ['a', 'b', 'c'].map(() => parseXml('<a:ln xmlns:a="a" w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>').root), effects: ['a', 'b', 'c'].map(() => parseXml('<a:effectStyle xmlns:a="a"><a:effectLst/></a:effectStyle>').root) } as unknown as Theme;
const NS = 'xmlns:dgm="d" xmlns:a="a"';
const box = (name: string, algorithm: string, shape: string, rest: string, label = ''): string => `<dgm:layoutNode name="${name}"${label && ` styleLbl="${label}"`}>${algorithm}<dgm:shape${shape && ` type="${shape}"`}><dgm:adjLst/></dgm:shape>${rest}</dgm:layoutNode>`;
const alg = (type: string, params: Record<string, string> = {}): string => `<dgm:alg type="${type}">${Object.entries(params).map(([name, value]) => `<dgm:param type="${name}" val="${value}"/>`).join('')}</dgm:alg>`;
const nodes = (count: number): string => {
	const ids = Array.from({ length: count }, (_, i) => i + 1);
	return `<dgm:dataModel ${NS}><dgm:ptLst><dgm:pt modelId="0" type="doc"><dgm:prSet loTypeId="urn:test:own" qsTypeId="${BASE}quickstyle/simple1" csTypeId="${BASE}colors/accent1_2"/></dgm:pt>${ids.map((id) => `<dgm:pt modelId="${id}"><dgm:prSet/><dgm:t><a:p><a:r><a:t>N${id}</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="p${id}" type="parTrans"/><dgm:pt modelId="s${id}" type="sibTrans"/>`).join('')}</dgm:ptLst><dgm:cxnLst>${ids.map((id) => `<dgm:cxn modelId="c${id}" srcId="0" destId="${id}" srcOrd="${id - 1}" destOrd="0" parTransId="p${id}" sibTransId="s${id}"/>`).join('')}</dgm:cxnLst></dgm:dataModel>`;
};
const lay = (root: string, count = 3): Drawn[] =>
	shapesIn(layOutGraphic({ data: parseXml(nodes(count)).root, layout: parseXml(`<dgm:layoutDef ${NS} uniqueId="urn:test:own">${root}</dgm:layoutDef>`).root, style: stockStyle(`${BASE}quickstyle/simple1`), colors: stockColors(`${BASE}colors/accent1_2`), theme: THEME, width: 300 * 12700, height: 200 * 12700, isBuiltIn: () => false }).shapes.map((root) => writeXml({ before: '', root, after: '' })).join(''));
const loop = (body: string, axis = 'ch', type = 'node'): string => `<dgm:forEach axis="${axis}" ptType="${type}">${body}</dgm:forEach>`;
const constraints = (...list: readonly string[]): string => `<dgm:constrLst>${list.map((item) => `<dgm:constr ${item}/>`).join('')}</dgm:constrLst>`;

describe('drawing of SmartArt', () => {
	it.each([
		['an endless margin', 'type="lMarg" val="INF"', ''],
		['a margin that is no number', 'type="tMarg" val="wide"', ''],
		['a size below nothing', 'type="w" val="-5"', ''],
		['an adjustment without a number', 'type="h" val="20"', '<dgm:adj val="0.1"/>'],
	])('refuses a definition that leads to %s', (_, constraint, adjustment) => {
		const node = box('item', alg('tx'), 'roundRect', `<dgm:presOf axis="self"/>${constraints(constraint)}`, 'node1').replace('<dgm:adjLst/>', `<dgm:adjLst>${adjustment}</dgm:adjLst>`);
		expect(() => lay(box('all', alg('lin'), '', loop(node)))).toThrow(new Unlaid('Layout leads to sizes or places that cannot be drawn'));
	});
	// Places in EMU and sizes of texts in points as PowerPoint 16 stored them for the same graphics.
	it.each([
		['default', 'Water|Air|Fire and light|Earth|Wood', 700, 260, [[381992, 403, 2539379, 1523627], [3175310, 403, 2539379, 1523627], [5968627, 403, 2539379, 1523627], [1778651, 1777968, 2539379, 1523627], [4571968, 1777968, 2539379, 1523627]], [42, 42, 42, 42, 42]],
		['vList2', 'One|Two|-Two a|-Two b|--Deep|Three', 600, 400, [[0, 3214, 7620000, 1056509], [0, 1183564, 7620000, 1056509], [0, 2240074, 7620000, 1780200], [0, 4020275, 7620000, 1056509]], [43, 43, 34, 43]],
		['process1', 'Water|Air|Fire and light|Earth|Wood', 420, 380, [[2604, 1932349, 807392, 961301], [890736, 2312883, 171167, 200233], [1132954, 1932349, 807392, 961301], [2021085, 2312883, 171167, 200233], [2263303, 1932349, 807392, 961301], [3151435, 2312883, 171167, 200233], [3393653, 1932349, 807392, 961301], [4281785, 2312883, 171167, 200233], [4524002, 1932349, 807392, 961301]], [18, 0, 18, 0, 18, 0, 18, 0, 18]],
		['process2', 'Start here|And end over there', 700, 260, [[3256570, 403, 2376859, 1320477], [4197410, 1353892, 495179, 594214], [3256570, 1981119, 2376859, 1320477]], [34, 0, 34]],
		['cycle2', 'Start here|And end over there', 420, 380, [[784, 1347762, 2130474, 2130474], [1965267, 1046652, 1328278, 719035], [3202741, 1347762, 2130474, 2130474], [2040453, 3060312, 1328278, 719035]], [31, 0, 31, 0]],
		['orgChart1', 'Board|-Money|-People|-Law', 420, 380, [[2667000, 2249258, 1886922, 327482], [2621280, 2249258, 91440, 327482], [780077, 2249258, 1886922, 327482], [1887280, 1469538, 1559439, 779719], [358, 2576741, 1559439, 779719], [1887280, 2576741, 1559439, 779719], [3774202, 2576741, 1559439, 779719]], [0, 0, 0, 40, 40, 40, 40]],
		['hChevron3', 'Ideas|Drafts and first tests|Launch', 700, 260, [[3906, 967754, 3416225, 1366490], [2736887, 967754, 3416225, 1366490], [5469867, 967754, 3416225, 1366490]], [32, 32, 32]],
		['equation1', 'Ideas|Drafts and first tests|Launch', 700, 260, [[1494, 660207, 1981584, 1981584], [2143984, 1076340, 1149318, 1149318], [3454207, 660207, 1981584, 1981584], [5596696, 1076340, 1149318, 1149318], [6906920, 660207, 1981584, 1981584]], [29, 0, 29, 0, 29]],
		['pyramid1', 'Ideas|Drafts and first tests|Launch', 700, 260, [[2963333, 0, 2963333, 1100666], [1481666, 1100666, 5926666, 1100666], [0, 2201333, 8890000, 1100666]], [36, 36, 36]],
		['pyramid3', 'Ideas|Drafts and first tests|Launch', 700, 260, [[0, 0, 8890000, 1100666], [1481666, 1100666, 5926666, 1100666], [2963333, 2201333, 2963333, 1100666]], [36, 36, 36]],
		['hierarchy2', 'Water|-Salt|Wind|-Gusts from the west|-Calm', 440, 300, [[25796, 1860, 2306835, 1153417], [2332632, 551323, 922734, 54492], [3255367, 1860, 2306835, 1153417], [25796, 1991506, 2306835, 1153417], [2225824, 2209361, 1136350, 54492], [3255367, 1328291, 2306835, 1153417], [2225824, 2872576, 1136350, 54492], [3255367, 2654721, 2306835, 1153417]], [36, 0, 36, 36, 0, 36, 0, 36]],
		// Frames that are low or narrow for what is in them, or texts that fit at no width.
		['process2', 'Coast Reef and of|Tide Reef Reef|Harbour|-Ocean Coast Reef', 315.125, 218, [[1211560, 0, 1578967, 692149], [1871266, 709453, 259556, 311467], [1211560, 1038225, 1578967, 692149], [1871266, 1747678, 259556, 311467], [1211560, 2076450, 1578967, 692149]], [17, 0, 17, 0, 17]],
		['equation1', 'Lagoon|Ocean Tide|-Estuary with Fjord', 564.5, 152.5, [[930191, 469, 1935810, 1935810], [3023189, 406989, 1122770, 1122770], [4303147, 469, 1935810, 1935810]], [23, 0, 23]],
		['process2', 'Lake|-Tide|-of Delta|--Harbour Fjord|--with Lake Harbour and', 169.5, 121.5, [[0, 753, 2152650, 1541543]], [17]],
		['process2', 'Lake|Reef of|Tide', 80, 480, [[0, 0, 1016000, 1523999], [222250, 1562100, 571500, 685799], [0, 2286000, 1016000, 1523999], [222250, 3848100, 571499, 685799], [0, 4572000, 1016000, 1523999]], [28, 0, 28, 0, 28]],
		['process1', 'Lake|-Fjord|-Fjord|Reef of|-Fjord|-Fjord', 600, 60, [[1488, 0, 3173759, 762000], [3492624, 0, 672837, 762000], [4444751, 0, 3173759, 762000]], [14, 0, 14]],
		// Texts that fit at no width: the boxes are as wide as the longest paragraph needs.
		['process2', 'Estuary|-Reef the Coast Ocean|--Shore Shore|-Wave Tide Current|--Storm and Anchor|--Fjord Coast|and Fjord of Coast|Coast with|Lighthouse Wave Coast|-with|-Shore Ocean Wave|-Ocean Estuary|Island Estuary Current Tide|-in Tide Reef|-Estuary the Anchor|-the Reef Island Navigation|Reef', 308, 233, [[1553444, 2617, 804710, 347513], [1890641, 358819, 130317, 156381], [1553444, 523887, 804710, 347513], [1890641, 880089, 130317, 156381], [1553444, 1045158, 804710, 347513], [1890641, 1401359, 130317, 156381], [1553444, 1566428, 804710, 347513], [1890641, 1922629, 130317, 156381], [1553444, 2087698, 804710, 347513], [1890641, 2443899, 130317, 156381], [1553444, 2608968, 804710, 347513]], [5, 0, 5, 0, 5, 0, 5, 0, 5, 0, 5]],
		['process2', 'Tide|Navigation Ocean Fjord|Fjord and Storm Shore|-of Navigation|-and Storm in Fjord|--Shore with Ocean|--Current|-Storm|Delta Delta|Anchor Storm|-Lighthouse|--Wave the Anchor|--the the|--with Reef Wave|-Wave Ocean Delta Delta|--Anchor Fjord|--Lighthouse Anchor Island Wave|-Tide Shore|in Reef Delta Lake', 172, 438, [[504260, 4920, 1175878, 653265], [969712, 674518, 244974, 293969], [504260, 984819, 1175878, 653265], [969712, 1654416, 244974, 293969], [504260, 1964717, 1175878, 653265], [969712, 2634315, 244974, 293969], [504260, 2944616, 1175878, 653265], [969712, 3614213, 244974, 293969], [504260, 3924514, 1175878, 653265], [969712, 4594112, 244974, 293969], [504260, 4904413, 1175878, 653265]], [5, 0, 5, 0, 5, 0, 5, 0, 5, 0, 5]],
		// Branches keep clear of what would be behind a node without others below it.
		['hierarchy2', 'Coast Estuary Anchor Reef|Shore|Fjord Estuary the|Lake', 282, 74, [[1579612, 229, 422175, 211087], [1579612, 242980, 422175, 211087], [1579612, 485731, 422175, 211087], [1579612, 728482, 422175, 211087]], [5, 5, 5, 5]],
		['hierarchy2', 'the|Harbour Reef Island the|Storm Delta Fjord|-Ocean Current Wave|-of Lake Navigation|--Storm Island', 103, 388, [[963, 2130811, 343729, 171864], [963, 2328456, 343729, 171864], [963, 2526101, 343729, 171864], [328778, 2559483, 169321, 6278], [482185, 2427278, 343729, 171864], [328778, 2658305, 169321, 6278], [482185, 2624923, 343729, 171864], [825914, 2707716, 137491, 6278], [963406, 2624923, 343729, 171864]], [5, 5, 5, 0, 5, 0, 5, 0, 5]],
		// Layouts whose stand-ins came later, each in a frame of usual proportions and in a long one.
		['lProcess3', 'of Coast|-Delta of|--Navigation Storm|--Harbour Tide|--Coast Tide', 700, 260, [[2604, 605730, 5226347, 2090539], [4549526, 783426, 4337868, 1735147]], [65, 30]],
		['radial1', 'Reef Lighthouse|-in Harbour|--Anchor Ocean Lake|--Anchor Lighthouse and|--Navigation Lagoon Navigation of|-Delta Anchor Delta', 425, 263, [[2235561, 1206861, 926377, 926377], [2559648, 1052312, 278203, 30893], [2235561, 2280, 926377, 926377], [2559648, 2256893, 278203, 30893], [2235561, 2411441, 926377, 926377]], [10, 0, 7, 0, 7]],
		['hierarchy1', 'the|-in in with Anchor|-Ocean Ocean Navigation|--with Anchor', 94, 544, [[835348, 3589806, 91440, 148762], [568483, 3116239, 312585, 148762], [255897, 3116239, 312585, 148762], [312731, 2791434, 511503, 324804], [369565, 2845426, 511503, 324804], [145, 3265001, 511503, 324804], [56979, 3318993, 511503, 324804], [625316, 3265001, 511503, 324804], [682150, 3318993, 511503, 324804], [625316, 3738568, 511503, 324804], [682150, 3792560, 511503, 324804]], [0, 0, 0, 0, 6, 0, 6, 0, 6, 0, 6]],
		['matrix3', 'and Harbour Estuary|Anchor Delta Fjord|-Navigation Estuary|-Reef Harbour and in', 118, 545, [[0, 2711450, 1498600, 1498600], [142367, 2853817, 584454, 584454], [771779, 2853817, 584454, 584454], [142367, 3483229, 584454, 584454], [771779, 3483229, 584454, 584454]], [0, 5, 5, 0, 0]],
		['hProcess9', 'Navigation and Delta Coast|Island and|-Shore the the|--Coast Tide|--Delta Storm|--Wave Wave Wave|Navigation', 267, 461, [[254317, 0, 2882265, 5854700], [3642, 1756410, 1091445, 2341880], [1149727, 1756410, 1091445, 2341880], [2295811, 1756410, 1091445, 2341880]], [0, 14, 14, 14]],
		['chevron1', 'Estuary the Lighthouse Current|and|Lagoon Lagoon Anchor|-Navigation Current|-Delta Island|-Tide Harbour Anchor', 627, 397, [[4096, 935696, 2795568, 1118227], [2583665, 935696, 2795568, 1118227], [5163234, 935696, 2795568, 1118227], [5163234, 2193703, 2236455, 1912500]], [25, 25, 25, 25]],
		['chevron1', 'Storm Coast|Storm the Harbour Reef|Reef Anchor|Storm', 141, 466, [[830, 2862395, 483523, 193409], [436002, 2862395, 483523, 193409], [871173, 2862395, 483523, 193409], [1306345, 2862395, 483523, 193409]], [5, 5, 5, 5]],
		['hList1', 'Delta Navigation|Lake with Navigation|Lake Fjord|Navigation|Harbour Reef Fjord|Storm Harbour', 268, 72, [[955, 256935, 507714, 180928], [955, 437864, 507714, 219600], [579750, 256935, 507714, 180928], [579750, 437864, 507714, 219600], [1158545, 256935, 507714, 180928], [1158545, 437864, 507714, 219600], [1737340, 256935, 507714, 180928], [1737340, 437864, 507714, 219600], [2316134, 256935, 507714, 180928], [2316134, 437864, 507714, 219600], [2894929, 256935, 507714, 180928], [2894929, 437864, 507714, 219600]], [5, 0, 5, 0, 5, 0, 5, 0, 5, 0, 5, 0]],
		['hList1', 'Estuary in and the|with Fjord Harbour|Coast Lighthouse|Reef Current Storm|Shore Tide Current Ocean|Island in', 786, 90, [[2802, 8342, 1489043, 511434], [2802, 519777, 1489043, 614879], [1700312, 8342, 1489043, 511434], [1700312, 519777, 1489043, 614879], [3397822, 8342, 1489043, 511434], [3397822, 519777, 1489043, 614879], [5095333, 8342, 1489043, 511434], [5095333, 519777, 1489043, 614879], [6792843, 8342, 1489043, 511434], [6792843, 519777, 1489043, 614879], [8490353, 8342, 1489043, 511434], [8490353, 519777, 1489043, 614879]], [14, 0, 14, 0, 14, 0, 14, 0, 14, 0, 14, 0]],
		['hProcess9', 'Wave|Coast|Shore', 125, 500, [[119062, 0, 1349375, 6350000], [1705, 1905000, 510976, 2540000], [538261, 1905000, 510976, 2540000], [1074818, 1905000, 510976, 2540000]], [0, 11, 11, 11]],
		['matrix3', 'in and Fjord|in|-and Lighthouse|-Island Anchor', 476, 410, [[419099, 0, 5207000, 5207000], [913765, 494665, 2030730, 2030730], [3100705, 494665, 2030730, 2030730], [913765, 2681605, 2030730, 2030730], [3100705, 2681605, 2030730, 2030730]], [0, 24, 24, 0, 0]],
		['cycle1', 'Tide Delta Navigation|Ocean Storm|-Current Lake', 733, 64, [[4779869, 208672, 395454, 395454], [4247962, -187, 813174, 813174], [4133775, 208672, 395454, 395454], [4247962, -187, 813174, 813174]], [6, 0, 6, 0]],
		['cycle1', 'Lake and Current Shore|Fjord and Lighthouse Shore|Shore|-Ocean Lighthouse Navigation Coast|-Shore|Reef Estuary', 605, 236, [[4212652, 67840, 1059857, 1059857], [2343887, 737, 2995724, 2995724], [4212652, 1869502, 1059857, 1059857], [2343887, 737, 2995724, 2995724], [2410990, 1869502, 1059857, 1059857], [2343887, 737, 2995724, 2995724], [2410990, 67840, 1059857, 1059857], [2343887, 737, 2995724, 2995724]], [13, 0, 13, 0, 13, 0, 13, 0]],
		['hierarchy1', 'Navigation Tide Reef|Shore|Estuary with Reef Wave|-Estuary|Lake and of Tide', 368, 255, [[2834203, 1425490, 91440, 284325], [1369, 804700, 977622, 620790], [109993, 907894, 977622, 620790], [1196240, 804700, 977622, 620790], [1304865, 907894, 977622, 620790], [2391112, 804700, 977622, 620790], [2499737, 907894, 977622, 620790], [2391112, 1709815, 977622, 620790], [2499737, 1813009, 977622, 620790], [3585983, 804700, 977622, 620790], [3694608, 907894, 977622, 620790]], [0, 0, 12, 0, 12, 0, 12, 0, 12, 0, 12]],
		['orgChart1', 'Island|-in Coast|Ocean Anchor Lake Fjord|-Harbour Delta Coast', 94, 512, [[877831, 3194508, 91440, 113383], [224528, 3194508, 91440, 113383], [287, 2924548, 539920, 269960], [287, 3307891, 539920, 269960], [653591, 2924548, 539920, 269960], [653591, 3307891, 539920, 269960]], [0, 0, 6, 6, 6, 6]],
		['lProcess3', 'with Lagoon|Harbour|Fjord', 569, 76, [[3245748, 569, 734803, 293921], [3245748, 335639, 734803, 293921], [3245748, 670709, 734803, 293921]], [9, 9, 9]],
	] as const)('puts the shapes of %s where PowerPoint does', (layout, tree, width, height, places, sizes) => {
		const found = shapesIn(drawing(added(layout, tree, width, height)));
		expectPlaces(found, places, width);
		expect(found.map(({ text }) => text).filter(Boolean).join('|')).toBe(tree.replace(/(^|\|)-+/g, '$1'));
		// An arrow without a text has no size that can be seen.
		found.forEach(({ size, text }, i) => text && expect(Math.abs(size - sizes[i]!)).toBeLessThanOrEqual(1));
	});
	it('lists the nodes where the columns are too narrow for their texts', () => {
		const reasons: string[] = [];
		const document = deck((request) => { reasons.push(request.reason); return undefined; });
		const add = (layout: string, tree: string, width: number, height: number): string => drawing(document.slides[0]!.addSmartArt({ bounds: { x: 80, y: 80, width: width * 8, height: height * 8 }, layout: `${BASE}layout/${layout}`, nodes: nodesOf(tree) }));
		const heads = 'One|Two|Three|Four|Five';
		for (const layout of ['hList1', 'chevron1']) expect(shapesIn(add(layout, `${heads}|-Lighthouses and navigation`, 80, 400))).toHaveLength(1);
		expect(shapesIn(add('chevron1', Array.from({ length: 9 }, () => 'Lighthouses at the coast|-Storm|-Tide|-Reef|-Fjord|-Delta|-Ocean').join('|'), 560, 40))).toHaveLength(1);
		document.getBytes();
		const reason = 'SmartArt has to be laid out again: ';
		expect(reasons).toEqual([`${reason}Words in a list are too long for the columns of the graphic`, `${reason}Words in a list are too long for the columns of the graphic`, `${reason}Text is too long for the columns of the graphic`]);
	});
	it('names the colours of cards and lists as PowerPoint does', () => {
		// Fill and outline of a card and of the list below a head.
		const look = (layout: string, colors: string, at: number): string => {
			const shape = [...drawing(added(layout, layout === 'hList1' ? 'One|-Two' : 'One', 400, 300, { colors: `${BASE}colors/${colors}` })).matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/g)][at]![0];
			const color = (xml: string): string => [...xml.matchAll(/<a:schemeClr val="(\w+)"|<a:(alpha|tint|shade) val="(\d+)"/g)].filter(([, , , value]) => value !== '0' && value !== '100000').map(([, name, by, value]) => name ?? `${by}${Number(value) / 1000}`).join(' ');
			return [/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(shape)![1]!, /<a:ln[ >][\s\S]*?<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(shape)![1]!].map((xml) => color(xml).trim()).join(' / ');
		};
		expect(look('hList1', 'accent0_3', 1)).toBe('dk2 alpha90 tint40 / dk2 alpha90 tint40');
		expect(look('hList1', 'colorful2', 1)).toBe('accent2 tint40 alpha90 / accent2 tint40 alpha90');
		expect(look('hierarchy1', 'accent1_1', 1)).toBe('accent1 alpha90 tint40 / accent1');
		expect(look('hierarchy1', 'accent1_5', 1)).toBe('lt1 alpha90 / accent1 shade80');
		expect(look('hierarchy1', 'accent2_4', 1)).toBe('lt1 alpha90 / accent2 shade80');
	});
	it('stands assistants between a root and what is below it', () => {
		// Two columns that begin at the same edge, row by row; measured in PowerPoint.
		const people = [['Boss', 1], ['Ann', 2, true], ['Ann aide', 3, true], ['Bob', 2, true], ['Cid', 2, true], ['Dan', 2, true], ['Dora', 3], ['Dirk', 3], ['Team', 2]] as const;
		const found = shapesIn(drawing(added('orgChart1', '', 560, 400, { nodes: people.map(([text, level, assistant = false]) => ({ text, level, assistant })) }))).filter(({ text }) => text);
		const places: Readonly<Record<string, readonly number[]>> = {
			Boss: [2998619, 1119], Team: [2998619, 4545502], Ann: [2353231, 758516], 'Ann aide': [1707844, 1515913], Bob: [3644007, 758516], Cid: [1707844, 2273310], Dan: [3644007, 2273310], Dora: [4337399, 3030708], Dirk: [4337399, 3788105],
		};
		expect(found.map(({ text }) => text).sort()).toEqual(Object.keys(places).sort());
		expectPlaces(found, found.map(({ text }) => [...places[text]!, 1066756, 533378]), 560);
	});
	it('lays many assistants out in bounded time', () => {
		const start = performance.now();
		const people = [{ text: 'Head' }, ...Array.from({ length: 150 }, (_, i) => ({ text: `A${i}`, level: 2, assistant: true }))];
		const found = shapesIn(drawing(added('orgChart1', '', 500, 500, { nodes: people })));
		expect(found.length === 1 || found.filter(({ text }) => text).length === 151).toBe(true);
		expect(performance.now() - start).toBeLessThan(20_000);
	});
	it('breaks lines after hyphens and dashes only', () => {
		const size = (text: string): number => shapesIn(drawing(added('cycle2', `${text}|B`, 420, 380)))[0]!.size;
		const whole = size('Kickxoff');
		for (const text of ['Kick-off', 'Kick–off', 'Kick—off', 'Kick--off']) expect(size(text), text).toBeGreaterThan(whole * 1.2);
		for (const text of ['Kick/off', 'Kick_off', 'Kick.off']) expect(size(text), text).toBeLessThan(whole * 1.2);
		expect(size(`x${'-'.repeat(20000)}`)).toBeGreaterThan(0);
	});
	it('follows texts, colours, style and size', () => {
		const shape = added('process1', 'One|Two', 600, 300);
		const art = shape.smartArt!;
		art.setText(art.nodes[0]!.id, 'Eleven');
		expect(shapesIn(drawing(shape)).map(({ text }) => text)).toEqual(['Eleven', '', 'Two']);
		const plain = drawing(shape);
		art.setText(art.nodes[0]!.id, 'Eleven');
		expect(drawing(shape)).toBe(plain);
		art.setColors(`${BASE}colors/accent3_2`);
		expect(drawing(shape)).toContain('val="accent3"');
		expect(drawing(shape)).not.toContain('val="accent1"');
		art.addNode('Three', { after: art.nodes[1]!.id });
		expect(shapesIn(drawing(shape)).filter(({ text }) => text)).toHaveLength(3);
		const before = shapesIn(drawing(shape));
		shape.bounds = { ...shape.bounds, width: shape.bounds.width / 2 };
		const after = shapesIn(drawing(shape));
		// The boxes become narrower but their texts smaller, so that they are not stretched.
		expect(after[0]!.place[2]).toBeLessThan(before[0]!.place[2]! * 0.6);
		expect(after[0]!.size).toBeLessThan(before[0]!.size);
	});
	it('lists the nodes and says why where it cannot lay out', () => {
		const reasons: string[] = [];
		const document = deck((request) => { reasons.push(request.reason); return undefined; });
		const add = (more: Partial<PptSmartArtOptions>): PptShape => document.slides[0]!.addSmartArt({ bounds: { x: 80, y: 80, width: 4000, height: 3000 }, layout: `${BASE}layout/process1`, nodes: nodesOf('One|Two'), ...more });
		for (const more of [{ layout: `${BASE}layout/radial2` }, { layout: `${BASE}layout/hProcess3` }, { layout: `${BASE}layout/gear1` }, { style: `${BASE}quickstyle/3d1` }]) expect(shapesIn(drawing(add(more))).map(({ text }) => text)).toEqual(['One|Two']);
		// The stand-in for this one shows a single level.
		expect(shapesIn(drawing(add({ layout: `${BASE}layout/pyramid1`, nodes: nodesOf('One|-Two') })))).toHaveLength(1);
		document.getBytes();
		expect(reasons).toEqual([
			'SmartArt has to be laid out again: Layout is not laid out here as PowerPoint does',
			'SmartArt has to be laid out again: Layout is not laid out here as PowerPoint does',
			'SmartArt has to be laid out again: PowerPoint has not stored the layout of the SmartArt in the file yet',
			'SmartArt has to be laid out again: PowerPoint has not stored the style of the SmartArt in the file yet',
			'SmartArt has to be laid out again: PowerPoint has not stored the layout of the SmartArt in the file yet',
		]);
	});
});

describe('picture of SmartArt', () => {
	const shape = (properties: string, geometry = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'): string => `<dsp:sp xmlns:dsp="s" xmlns:a="a" xmlns:r="r"><dsp:spPr><a:xfrm><a:off x="254000" y="254000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>${geometry}${properties}</dsp:spPr></dsp:sp>`;
	const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
	/** Records of the metafile by their type, and whether nothing was left out. */
	const drawn = (xml: string): { exact: boolean; count: (type: number) => number; bounds: (type: number) => number[] } => {
		const { file, exact } = drawDiagram([parseXml(xml).root], THEME, { x: 0, y: 0, width: 300, height: 200 });
		const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
		const records: { type: number; at: number }[] = [];
		for (let at = 0; at < file.length; at += view.getUint32(at + 4, true)) records.push({ type: view.getUint32(at, true), at });
		return { exact, count: (type) => records.filter((item) => item.type === type).length, bounds: (type) => [8, 12, 16, 20].map((offset) => view.getInt32(records.find((item) => item.type === type)!.at + offset, true)) };
	};
	const BLEND = 114;
	it('has shadows, bevels and see-through colours', () => {
		expect(drawn(shape(RED))).toMatchObject({ exact: true });
		expect(drawn(shape(RED)).count(BLEND)).toBe(0);
		expect(drawn(shape('<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="40000"/></a:srgbClr></a:solidFill>')).count(BLEND)).toBe(1);
		for (const extra of ['<a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>', '<a:sp3d prstMaterial="plastic"><a:bevelT w="127000" h="25400"/></a:sp3d>']) {
			const found = drawn(shape(RED + extra));
			expect(found.exact).toBe(true);
			expect(found.count(BLEND)).toBeGreaterThan(0);
		}
	});
	it('paints a bevelled surface that can be seen through only once', () => {
		const half = '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>';
		expect(drawn(shape(`${half}<a:sp3d prstMaterial="plastic"><a:bevelT w="127000" h="25400"/></a:sp3d>`)).count(BLEND)).toBe(1);
	});
	it('says when something is left out', () => {
		expect(drawn(shape(`${RED}<a:effectLst><a:reflection blurRad="6350" stA="50000"/></a:effectLst>`)).exact).toBe(false);
		expect(drawn(shape(RED, '<a:prstGeom prst="unknownShape"><a:avLst/></a:prstGeom>')).exact).toBe(false);
	});
	it('scales outlines that a shape states itself', () => {
		const line = '<a:custGeom><a:pathLst><a:path><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="1270000" y="635000"/></a:lnTo></a:path></a:pathLst></a:custGeom>';
		const square = drawn(shape(RED + '<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>', line));
		const whole = drawn(shape('<a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'));
		const POLYLINE = 4, POLYGON = 3;
		const [a, b] = [square.bounds(square.count(POLYLINE) ? POLYLINE : POLYGON), whole.bounds(whole.count(POLYGON) ? POLYGON : POLYLINE)];
		a.forEach((value, i) => expect(Math.abs(value - b[i]!)).toBeLessThanOrEqual(3));
	});
});

describe('layouts of the caller', () => {
	const row = (rest = '', own = ''): string => box('row', alg('lin'), '', `${constraints('type="w" for="ch" forName="node" refType="w"', 'type="h" for="ch" forName="node" refType="h"')}${rest}${loop(box('node', alg('tx'), 'rect', `<dgm:presOf axis="desOrSelf" ptType="node"/>${own}`, 'node1'))}`);
	it('sets texts without any size at 36 points, as PowerPoint does', () => {
		const found = lay(row());
		expectPlaces(found, [[0, 0, 1270000, 2540000], [1270000, 0, 1270000, 2540000], [2540000, 0, 1270000, 2540000]], 300);
		expect(found.map(({ size }) => size)).toEqual([36, 36, 36]);
		expect(lay(row('', constraints('type="primFontSz" val="20"')))[0]!.size).toBe(20);
	});
	it('places parts of a composite and keeps relations of sizes', () => {
		const found = lay(box('whole', alg('composite'), '', `${constraints('type="l" for="ch" forName="a"', 'type="t" for="ch" forName="a"', 'type="w" for="ch" forName="a" refType="w" fact="0.5"', 'type="h" for="ch" forName="a" refType="h" fact="0.25"', 'type="l" for="ch" forName="b" refType="r" refFor="ch" refForName="a"', 'type="t" for="ch" forName="b" refType="b" refFor="ch" refForName="a"', 'type="w" for="ch" forName="b" refType="w" fact="0.5"', 'type="h" for="ch" forName="b" refType="h" fact="0.75"')}${box('a', alg('sp'), 'rect', '', 'node1')}${box('b', alg('sp'), 'ellipse', '', 'node1')}`));
		expectPlaces(found, [[0, 0, 1905000, 635000], [1905000, 635000, 1905000, 1905000]], 300);
	});
	it('marks them as not compared', () => {
		const reasons: string[] = [];
		const document = deck((request) => { reasons.push(request.reason); return undefined; });
		const layout = `<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:test:own">${row()}</dgm:layoutDef>`;
		const shape = document.slides[0]!.addSmartArt({ bounds: { x: 80, y: 80, width: 4000, height: 3000 }, layout, nodes: nodesOf('One|Two') });
		document.getBytes();
		expect(shapesIn(drawing(shape))).toHaveLength(2);
		expect(reasons).toEqual(['Layout of the SmartArt was not compared with PowerPoint']);
	});
	it('ends the work of definitions that repeat without end', () => {
		const refused = (root: string, count = 3): string => {
			try {
				lay(root, count);
			} catch (error) {
				if (error instanceof Unlaid) return error.message;
				throw error;
			}
			return '';
		};
		const start = performance.now();
		const endless = `<dgm:forEach name="again" axis="self">${box('one', alg('lin'), '', '<dgm:forEach ref="again"/>')}</dgm:forEach>`;
		expect(refused(box('top', alg('lin'), '', endless))).toMatch(/nested too deeply|too large/);
		// Each loop goes over all nodes: 40 to the power of 6.
		let wide = box('leaf', alg('sp'), 'rect', '', 'node1');
		for (let i = 0; i < 6; i++) wide = loop(wide, 'root des', 'all node');
		expect(refused(box('top', alg('lin'), '', wide), 40)).toMatch(/too large/);
		expect(refused(box('top', alg('lin'), '', loop(box('n', alg('tx'), 'rect', '<dgm:presOf axis="self"/>', 'node1'))), 5000)).toMatch(/too many nodes/);
		let deep = box('leaf', alg('sp'), 'rect', '');
		for (let i = 0; i < 90; i++) deep = box('d', alg('lin'), '', deep);
		expect(refused(deep)).toBe('');
		expect(performance.now() - start).toBeLessThan(20_000);
	});
	it('makes the other side smaller where a side has a least share of it', () => {
		const body = constraints('type="w" for="ch" forName="arrow" refType="w" fact="0.5"', 'type="h" for="ch" forName="arrow" refType="h" fact="0.3"', 'type="h" for="ch" forName="arrow" refType="w" refFor="ch" refForName="arrow" op="gte" fact="0.75"');
		const [arrow] = lay(box('top', alg('composite'), '', body + box('arrow', alg('sp'), 'upArrow', '', 'node1')), 1);
		// 60 points high in a frame of 300 by 200, so 80 wide and not 150.
		expect(arrow!.place.slice(2).map((size) => Math.round(size / 12700))).toEqual([80, 60]);
	});
	it('refuses formats of texts that no file can have', () => {
		const levels = (bold: string): string => `<dgm:extLst><a:ext xmlns:dgm1612="e" uri="u"><dgm1612:lstStyle><a:lvl1pPr><a:defRPr b="${bold}"/></a:lvl1pPr></dgm1612:lstStyle></a:ext></dgm:extLst>`;
		const read = (bold: string): unknown => readLayout(parseXml(`<dgm:layoutDef ${NS} uniqueId="urn:test:own">${box('n', alg('tx'), 'rect', '')}${levels(bold)}</dgm:layoutDef>`).root).levels.size;
		expect(read('1')).toBe(1);
		for (const bold of ['NaN', '1e9', '']) expect(() => read(bold)).toThrow(/unknown value/);
	});
	it('refuses formats of shapes that no file can have, and pictures of another part', () => {
		const read = (format: string): number => {
			const shape = `<dgm:shape type="rect"><dgm:extLst><a:ext xmlns:dgm1612="e" uri="u"><dgm1612:spPr>${format}</dgm1612:spPr></a:ext></dgm:extLst></dgm:shape>`;
			const node = readLayout(parseXml(`<dgm:layoutDef ${NS} uniqueId="urn:test:own"><dgm:layoutNode name="n">${shape}</dgm:layoutNode></dgm:layoutDef>`).root).root.body[0];
			return node?.kind === 'shape' ? node.shape.format.length : 0;
		};
		const fill = (color: string, scaled: string): string => `<a:gradFill rotWithShape="0"><a:gsLst><a:gs pos="0"><a:schemeClr val="${color}"><a:tint val="76000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="0" scaled="${scaled}"/></a:gradFill>`;
		expect(read(fill('accent1', '0'))).toBe(1);
		expect(() => read(fill('accent1', 'NaN'))).toThrow(/unknown value NaN/);
		expect(() => read(fill('0.0001', '0'))).toThrow(/unknown value/);
		expect(() => read('<a:blipFill><a:blip r:embed="rId1"/></a:blipFill>')).toThrow(/picture/);
	});
	it('knows a layout by the identifier that PowerPoint gives it in the older format', () => {
		const id = 'urn:microsoft.com/office/officeart/2024/layout/NumberedTitleList';
		expect([id, `${id}#1`].map((name) => isProven(layoutId(name)))).toEqual([true, true]);
		expect(['urn:microsoft.com/office/officeart/2005/8/layout/toString', 'default', '2005/8/layout/gear2'].map(isProven)).toEqual([false, false, false]);
	});
	it.each([['an unknown algorithm', alg('spiral'), /algorithm spiral/], ['a pyramid on its side', alg('pyra', { linDir: 'fromL' }), /pyramid of another kind/]])('refuses %s', (_, algorithm, message) => {
		expect(() => lay(box('top', algorithm, '', loop(box('n', alg('tx'), 'rect', '<dgm:presOf axis="self"/>', 'node1'))))).toThrow(message);
	});
});
