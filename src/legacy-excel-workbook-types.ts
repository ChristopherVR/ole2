/**
 * Public types of the full BIFF8 (`.xls`, Excel 97-2003) workbook reader
 * (`readXlsWorkbook` in `legacy-excel-workbook.ts`).
 *
 * Indices are zero-based throughout (rows, columns, sheets, XFs, fonts).
 * Colours are resolved against the workbook palette where BIFF8 stores a
 * palette index; system colours keep their index with `auto` set.
 *
 * Reference: [MS-XLS] Excel Binary File Format.
 * @module legacy-excel-workbook-types
 */

import type { XlsSheetProtection } from './legacy-excel-protection.js';
import type { XlsShapeGradient } from './legacy-excel-shape-read.js';
import type { PptPatternName } from './ppt/edit/fill-effects.js';
import type { PptLineDash } from './ppt/edit/shape-format.js';
import type { XlsAnchor } from './legacy-excel-anchor.js';
import type { XlsChart } from './legacy-excel-chart-read.js';
import type { XlsPicture } from './legacy-excel-object-read.js';
import type { XlsControl } from './legacy-excel-control-read.js';
import type { XlsList } from './legacy-excel-list-record.js';
import type { XlsPhonetic } from './legacy-excel-phonetic.js';
import type { XlsQueryTable } from './legacy-excel-query-codec.js';
import type { XlsSheetFilter } from './legacy-excel-sheet-filter-read.js';
import type { XlsOleObject } from './legacy-excel-ole-read.js';
import type { XlsShape } from './legacy-excel-shape-read.js';

/** Excel error literals a BIFF8 cell or formula result can hold. */
export type XlsErrorCode =
	| '#NULL!'
	| '#DIV/0!'
	| '#VALUE!'
	| '#REF!'
	| '#NAME?'
	| '#NUM!'
	| '#N/A'
	| '#GETTING_DATA';

/** An error cell value. */
export interface XlsError {
	error: XlsErrorCode;
}

/** A cell value: number (dates are serial numbers), text, boolean, error or empty. */
export type XlsCellValue = number | string | boolean | XlsError | null;

export type { XlsPhonetic, XlsPhoneticAlignment, XlsPhoneticRun, XlsPhoneticType } from './legacy-excel-phonetic.js';
export type { XlsQuerySource, XlsQueryTable, XlsTextDelimiters } from './legacy-excel-query-codec.js';

/** An inclusive cell range. */
export interface XlsRange {
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}

/** One cell record (value cells, formulas and formatted blanks). */
export interface XlsCell {
	row: number;
	col: number;
	/** Index into {@link XlsWorkbook.xfs}. */
	xf: number;
	/** The value, or the formula's cached result. `null` for a formatted blank. */
	value: XlsCellValue;
	/** Formula text in A1 notation without a leading `=`, when the tokens could be decoded. */
	formula?: string;
	/** True when the cell holds a formula whose tokens could not be decoded to text. */
	formulaUndecoded?: boolean;
	/** The array formula range, on the anchor cell of an array formula only. */
	arrayRange?: XlsRange;
	/** True when the formula came from a shared-formula (`SHRFMLA`) definition. */
	sharedFormula?: boolean;
	/** Formatting runs of a rich string: `font` applies from character `start` on. */
	richText?: XlsTextRun[];
	/** Guides over the characters of the text. */
	phonetic?: XlsPhonetic;
}

/** A formatting run; characters before the first run use the cell's font. */
export interface XlsTextRun {
	start: number;
	/** Index into {@link XlsWorkbook.fonts}. */
	font: number;
}

/**
 * A colour reference. `rgb` (`RRGGBB`) is set when the colour resolves to an
 * explicit value (palette entry or an `XFEXT` full colour); `theme`/`tint`
 * when an `XFEXT` names a theme slot; `auto` for system/automatic colours.
 */
export interface XlsColor {
	/** BIFF palette index (0-63 palette, 64 system foreground, 65 system background, 0x7FFF automatic). */
	index?: number;
	rgb?: string;
	theme?: number;
	tint?: number;
	auto?: boolean;
}

export type XlsUnderline = 'none' | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';

/** A `FONT` record. */
export interface XlsFont {
	name: string;
	/** Size in points. */
	size: number;
	bold: boolean;
	/** Raw font weight (400 normal, 700 bold). */
	weight: number;
	italic: boolean;
	underline: XlsUnderline;
	strike: boolean;
	outline: boolean;
	shadow: boolean;
	script: 'none' | 'superscript' | 'subscript';
	color: XlsColor;
	/** Font family class (0 any, 1 roman, 2 swiss, 3 modern, 4 script, 5 decorative). */
	family: number;
	charset: number;
}

export type XlsBorderStyle =
	| 'thin'
	| 'medium'
	| 'dashed'
	| 'dotted'
	| 'thick'
	| 'double'
	| 'hair'
	| 'mediumDashed'
	| 'dashDot'
	| 'mediumDashDot'
	| 'dashDotDot'
	| 'mediumDashDotDot'
	| 'slantDashDot';

export interface XlsBorderEdge {
	style: XlsBorderStyle;
	color: XlsColor;
}

export interface XlsBorders {
	left?: XlsBorderEdge;
	right?: XlsBorderEdge;
	top?: XlsBorderEdge;
	bottom?: XlsBorderEdge;
	diagonal?: XlsBorderEdge;
	diagonalUp: boolean;
	diagonalDown: boolean;
}

export type XlsFillPattern =
	| 'none'
	| 'solid'
	| 'mediumGray'
	| 'darkGray'
	| 'lightGray'
	| 'darkHorizontal'
	| 'darkVertical'
	| 'darkDown'
	| 'darkUp'
	| 'darkGrid'
	| 'darkTrellis'
	| 'lightHorizontal'
	| 'lightVertical'
	| 'lightDown'
	| 'lightUp'
	| 'lightGrid'
	| 'lightTrellis'
	| 'gray125'
	| 'gray0625';

export interface XlsFill {
	pattern: XlsFillPattern;
	/** Pattern foreground; for `solid` fills this is the cell colour. */
	fg: XlsColor;
	bg: XlsColor;
}

export type XlsHorizontalAlign =
	| 'general'
	| 'left'
	| 'center'
	| 'right'
	| 'fill'
	| 'justify'
	| 'centerContinuous'
	| 'distributed';
export type XlsVerticalAlign = 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

export interface XlsAlignment {
	horizontal: XlsHorizontalAlign;
	vertical: XlsVerticalAlign;
	wrap: boolean;
	shrinkToFit: boolean;
	indent: number;
	/** 0-90 counter-clockwise, 91-180 clockwise, 255 vertical stacked. */
	rotation: number;
	/** 0 context, 1 left-to-right, 2 right-to-left. */
	readingOrder: number;
}

/** A resolved extended format (`XF` record, with `XFEXT` colours applied). */
export interface XlsXf {
	/** Index into {@link XlsWorkbook.fonts} (the BIFF gap at font index 4 is already removed). */
	font: number;
	/** Number format id. */
	numFmtId: number;
	/** The resolved number format code (built-in en-US code or a `FORMAT` record). */
	numFmt: string;
	/** True for a cell style XF, false for a cell XF. */
	isStyle: boolean;
	/** Parent style XF index (cell XFs). */
	parent: number;
	locked: boolean;
	hidden: boolean;
	alignment: XlsAlignment;
	border: XlsBorders;
	fill: XlsFill;
	/** An `XFEXT` text colour that overrides the font colour for this format. */
	fontColor?: XlsColor;
}

/** A `NAME` record (defined name). */
export interface XlsName {
	name: string;
	/** Formula text without `=`, when decodable. */
	formula?: string;
	/** Zero-based sheet index for a sheet-scoped name. */
	localSheet?: number;
	hidden: boolean;
	builtin: boolean;
	/** True for macro/function names. */
	isFunction: boolean;
}

export interface XlsColumnInfo {
	firstCol: number;
	lastCol: number;
	/** Width in characters (the record's 1/256 units divided by 256). */
	width: number;
	xf: number;
	hidden: boolean;
	customWidth: boolean;
	bestFit: boolean;
	outlineLevel: number;
	collapsed: boolean;
}

export interface XlsRowInfo {
	row: number;
	/** Height in points. */
	height: number;
	customHeight: boolean;
	hidden: boolean;
	outlineLevel: number;
	collapsed: boolean;
	/** Row default format, when the row record carries one. */
	xf?: number;
}

export interface XlsSheetView {
	showGridLines: boolean;
	showHeaders: boolean;
	showZeros: boolean;
	showFormulas: boolean;
	rightToLeft: boolean;
	selected: boolean;
	/** Percent (from `SCL`/`WINDOW2`), absent for 100. */
	zoom?: number;
	/** Top-left visible cell. */
	topRow: number;
	leftCol: number;
	/** Frozen panes: rows above / columns left of the split. */
	freeze?: { rows: number; cols: number; topRow: number; leftCol: number };
	/** Unfrozen split position in twips (x) and twips (y), when the window is split. */
	split?: { x: number; y: number };
	activeCell?: { row: number; col: number };
	selection?: XlsRange[];
}

export interface XlsHyperlink {
	range: XlsRange;
	/** External URL or file path. */
	target?: string;
	/** In-workbook location (`Sheet2!A1`) or URL fragment. */
	location?: string;
	display?: string;
	tooltip?: string;
}

/** Border of a comment box. */
export interface XlsCommentLine {
	visible: boolean;
	color?: XlsColor;
	/** In points. */
	width: number;
	dash: PptLineDash;
	opacity: number;
}

export interface XlsComment {
	row: number;
	col: number;
	author: string;
	text: string;
	visible: boolean;
	/** Runs of the text, when more than one font is used or the text is not empty. */
	richText?: XlsTextRun[];
	/** Position of the box, when its shape is in the drawing. */
	anchor?: XlsAnchor;
	fill?: XlsColor;
	/** Transparency of the background: 0 (transparent) to 1. Missing when opaque. */
	opacity?: number;
	/** Preset pattern in the `fill` colour over `backColor`. */
	pattern?: PptPatternName;
	backColor?: XlsColor;
	/** Kind of the background, when it is not one colour. */
	fillType?: 'pattern' | 'texture' | 'picture' | 'gradient' | 'background';
	gradient?: XlsShapeGradient;
	/** Border, when it is not the usual thin black line. */
	line?: XlsCommentLine;
	/** Outline, when the box is not a plain text box. */
	shape?: string;
	horizontal?: 'left' | 'center' | 'right' | 'justify' | 'distributed';
	vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
	/** The box takes the size of its text when the text is edited in Excel. */
	autoSize?: boolean;
}

export type XlsComparison =
	| 'between'
	| 'notBetween'
	| 'equal'
	| 'notEqual'
	| 'greaterThan'
	| 'lessThan'
	| 'greaterThanOrEqual'
	| 'lessThanOrEqual';

/**
 * A data validation rule. Relative references in its formulas are written as
 * they read from the first cell of the first range.
 */
export interface XlsDataValidation {
	ranges: XlsRange[];
	type: 'any' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';
	/** For number, date, time and length rules. */
	operator?: XlsComparison;
	/** Formula text. A literal list is a string constant such as `"a,b,c"`. */
	formula1?: string;
	formula2?: string;
	allowBlank: boolean;
	/** List rules show a drop-down arrow in the cell. */
	showDropDown: boolean;
	errorStyle: 'stop' | 'warning' | 'information';
	/** The rule rejects or warns about invalid input. */
	showError: boolean;
	errorTitle?: string;
	error?: string;
	/** The input message is shown when a cell is selected. */
	showPrompt: boolean;
	promptTitle?: string;
	prompt?: string;
}

/** Formatting a conditional format applies on top of the cell's own. */
export interface XlsDifferentialStyle {
	font?: Partial<Pick<XlsFont, 'bold' | 'italic' | 'underline' | 'strike' | 'color'>>;
	/** For a `solid` fill, `fg` is the cell colour. */
	fill?: { pattern: XlsFillPattern; fg?: XlsColor; bg?: XlsColor };
	/** `null` marks an edge the rule removes. */
	border?: Partial<Record<'left' | 'right' | 'top' | 'bottom', XlsBorderEdge | null>>;
	numFmt?: string;
}

/** A value that a colour, bar length or icon starts at. */
export interface XlsConditionValue {
	/** `percent` counts from the smallest to the largest value of the range. */
	type: 'number' | 'min' | 'max' | 'percent' | 'percentile' | 'formula';
	/** Not for `min`, `max` and `formula`. */
	value?: number;
	/** Replaces `value`; its references must be absolute. */
	formula?: string;
}

export type XlsIconSet =
	| '3Arrows'
	| '3ArrowsGray'
	| '3Flags'
	| '3TrafficLights1'
	| '3TrafficLights2'
	| '3Signs'
	| '3Symbols'
	| '3Symbols2'
	| '4Arrows'
	| '4ArrowsGray'
	| '4RedToBlack'
	| '4Rating'
	| '4TrafficLights'
	| '5Arrows'
	| '5ArrowsGray'
	| '5Rating'
	| '5Quarters';

/** What Excel 2007 and later name a rule whose test is stored as a formula. */
export type XlsConditionPreset =
	| 'uniqueValues'
	| 'duplicateValues'
	| 'containsText'
	| 'containsBlanks'
	| 'notContainsBlanks'
	| 'containsErrors'
	| 'notContainsErrors'
	| 'today'
	| 'tomorrow'
	| 'yesterday'
	| 'last7Days'
	| 'lastMonth'
	| 'nextMonth'
	| 'thisWeek'
	| 'nextWeek'
	| 'lastWeek'
	| 'thisMonth'
	| 'aboveAverage'
	| 'belowAverage'
	| 'aboveOrEqualAverage'
	| 'belowOrEqualAverage';

export type XlsTextMatch = 'contains' | 'notContains' | 'beginsWith' | 'endsWith';

export interface XlsConditionalRule {
	type: 'cellIs' | 'expression' | 'colorScale' | 'dataBar' | 'top10' | 'iconSet';
	operator?: XlsComparison;
	formula1?: string;
	formula2?: string;
	style?: XlsDifferentialStyle;
	/** Two or three points of a colour scale, lowest first. */
	colorScale?: { at: XlsConditionValue; color: XlsColor }[];
	dataBar?: {
		color: XlsColor;
		/** Values with the shortest and the longest bar; the smallest and largest when absent. */
		min?: XlsConditionValue;
		max?: XlsConditionValue;
		showValue?: boolean;
		rightToLeft?: boolean;
		/** Bar lengths in percent of the cell (default 0 and 100). */
		minLength?: number;
		maxLength?: number;
	};
	iconSet?: {
		icons: XlsIconSet;
		showValue?: boolean;
		reverse?: boolean;
		/** Where the second and later icons start; even percentages when absent. */
		thresholds?: { at: XlsConditionValue; orEqual?: boolean }[];
	};
	/** The `rank` largest cells, or smallest ones with `bottom`; a share of them with `percent`. */
	top10?: { rank: number; percent?: boolean; bottom?: boolean };
	/** For `expression` rules that Excel shows under a name of their own. */
	preset?: XlsConditionPreset;
	/** For `aboveAverage` and `belowAverage`: how many standard deviations away, 1 to 3. */
	standardDeviations?: number;
	/** What `containsText` looks for, and where (`contains` when absent). */
	text?: string;
	textMatch?: XlsTextMatch;
	/** Evaluation order in the sheet, 1 first; absent in files of Excel 2003 and earlier. */
	priority?: number;
	stopIfTrue: boolean;
}

/** Rules that share the same ranges. Relative references read from the first cell of the first range. */
export interface XlsConditionalFormat {
	ranges: XlsRange[];
	rules: XlsConditionalRule[];
}

export type XlsSheetState = 'visible' | 'hidden' | 'veryHidden';
export type XlsSheetKind = 'worksheet' | 'chart' | 'macro' | 'vba' | 'unknown';

export interface XlsSheet {
	name: string;
	state: XlsSheetState;
	kind: XlsSheetKind;
	/** Cells in record order (row-major within row blocks). */
	cells: XlsCell[];
	merges: XlsRange[];
	columns: XlsColumnInfo[];
	rows: XlsRowInfo[];
	/** `DEFCOLWIDTH`, in characters. */
	defaultColWidth?: number;
	/** `STANDARDWIDTH`, in characters (1/256 precision). */
	standardWidth?: number;
	/** `DEFAULTROWHEIGHT`, in points. */
	defaultRowHeight?: number;
	/** `DIMENSIONS` (used range), when not empty. */
	dimensions?: XlsRange;
	view: XlsSheetView;
	hyperlinks: XlsHyperlink[];
	comments: XlsComment[];
	dataValidations: XlsDataValidation[];
	conditionalFormats: XlsConditionalFormat[];
	/** Pictures, in drawing order. Image data is read through `XlsPictureNode.data`. */
	pictures: XlsPicture[];
	/** Embedded charts in drawing order, or the one chart of a chart sheet. */
	charts: XlsChart[];
	/** Autoshapes, lines, connectors, text boxes, WordArt and groups, in drawing order. */
	shapes: XlsShape[];
	/** Form controls, in drawing order. */
	controls: XlsControl[];
	/** Embedded and linked objects and ActiveX controls, in drawing order. */
	oleObjects: XlsOleObject[];
	tabColor?: XlsColor;
	/** Protection of the sheet; absent when it is not protected. */
	protection?: XlsSheetProtection;
	/** Definitions of the sheet's pivot tables, when there are any. */
	pivotTables?: XlsPivotTable[];
	/** Lists of the sheet, when there are any. */
	lists?: XlsList[];
	/** Cells that show their phonetic guides. */
	phoneticRanges?: XlsRange[];
	/** The filter of the sheet itself; lists have their own. */
	autoFilter?: XlsSheetFilter;
	/** Names of the sheet's query tables, when there are any. */
	queryTables?: string[];
	/** The same query tables with their sources and cells. */
	queries?: XlsQueryTable[];
	/** Content this reader saw but does not model (charts, pictures, conditional formats, ...). */
	unsupported: string[];
}

/** A cell value of another workbook, as Excel last read it. */
export interface XlsExternalCell {
	row: number;
	col: number;
	value: XlsCellValue;
}

export type XlsPivotFunction =
	| 'sum'
	| 'count'
	| 'average'
	| 'max'
	| 'min'
	| 'product'
	| 'countNumbers'
	| 'stdDev'
	| 'stdDevP'
	| 'var'
	| 'varP';

/** Where a pivot table takes its data from. `other` includes ranges in other workbooks. */
export type XlsPivotSource =
	| { type: 'range'; sheet: string; range: XlsRange }
	| { type: 'name'; name: string; sheet?: string }
	/** `ranges` is absent when they cannot be read. */
	| { type: 'consolidation'; ranges?: XlsConsolidatedRange[] }
	/** `query` and `connection` are absent for a record set that a program supplied. */
	| { type: 'query'; query?: string; connection?: string }
	/** With `workbook`, the path of another workbook, a range or a name in it. */
	| { type: 'other'; workbook?: string; sheet?: string; range?: XlsRange; name?: string };

/** One of several ranges behind a pivot table; it can lie in another workbook. */
export interface XlsConsolidatedRange {
	/** Path of the other workbook. */
	workbook?: string;
	sheet?: string;
	range?: XlsRange;
	/** Defined name instead of a range. */
	name?: string;
	/** Text of the range in each page field. */
	items: (string | null)[];
}

export interface XlsPivotField {
	/** Header of the field in the source data. */
	name: string;
	/** Text shown instead of the name. */
	caption?: string;
	/** Whether the field is on an axis or summarized. */
	used: boolean;
	/**
	 * Automatic order of the items; absent when they were put in order by hand. `at` names the row or
	 * column whose results count, by an item of each of its fields; without it the totals count.
	 */
	sort?: { order: 'ascending' | 'descending'; by?: string; at?: Record<string, XlsCellValue> };
	/** Items that are left out. A date is a serial number of the 1900 system. */
	hidden?: XlsCellValue[];
	/** Filter that shows only the items with the highest or lowest result. */
	top?: { count: number; by: string; bottom?: boolean };
	/** Subtotals other than the automatic ones; `false` for none. */
	subtotals?: false | XlsPivotFunction[];
	/** How a grouped field takes its items from the values of `field`. */
	group?: XlsPivotGroup;
	/** Formula of a calculated field over the sums of other fields. */
	formula?: string;
	/** Formulas of items over the other items of the field. */
	calculatedItems?: Record<string, string>;
	/** `outline` lists the items inside an item on lines of their own below it. */
	layout?: 'outline';
	/** In outline layout: whether subtotals stand beside the item instead of below its group. */
	subtotalsAtTop?: boolean;
	/** An empty line after each item. */
	blankLines?: boolean;
}

export type XlsPivotPeriod = 'seconds' | 'minutes' | 'hours' | 'days' | 'months' | 'quarters' | 'years';

export interface XlsPivotGroup {
	field: string;
	/** Dates by period. */
	period?: XlsPivotPeriod;
	/** Interval of numbers, or number of days. */
	every?: number;
	/** Limits that do not follow the data. A date is a serial number of the 1900 system. */
	start?: number;
	end?: number;
	/** Items put together by hand, by the caption of the group. */
	groups?: Record<string, XlsCellValue[]>;
}

/**
 * New groups of a field. Periods and `groups` make fields of their own, named such as
 * `Months (Day)` or `Item2`; `every` groups the numbers of the field itself.
 */
export type XlsPivotGroupInput =
	| { periods: readonly XlsPivotPeriod[]; start?: number; end?: number; every?: number }
	| { every: number; start?: number; end?: number }
	| { groups: Readonly<Record<string, readonly XlsCellValue[]>>; name?: string };

export interface XlsPivotValue {
	/** Text shown for the summary, such as `Sum of Units`. */
	name: string;
	field: string;
	function: XlsPivotFunction;
	/** Number format code, when it is not General. */
	numFmt?: string;
	/** Calculation applied to the results. */
	showAs?: NonNullable<XlsPivotValueInput['showAs']>;
}

/** Definition of a pivot table. Its results are ordinary cells of the sheet. */
/** How a summary is shown: as it is, compared with another item, as a running total or as a share. */
export type XlsPivotShow =
	| 'difference'
	| 'percentOf'
	| 'percentDifference'
	| 'runningTotal'
	| 'percentOfRow'
	| 'percentOfColumn'
	| 'percentOfTotal'
	| 'index';

export interface XlsPivotValueInput {
	field: string;
	/** Default `sum`. */
	function?: XlsPivotFunction;
	/** Default such as `Sum of Units`. It must differ from the names of the source fields. */
	name?: string;
	/** Number format code of the results. */
	numFmt?: string;
	/** The comparisons need a `field` on an axis, and all but the running total an `item` of it. */
	showAs?: {
		type: XlsPivotShow;
		field?: string;
		item?: XlsCellValue | { relative: 'previous' | 'next' };
	} | null;
}

export interface XlsPivotFieldInput {
	/** Text shown instead of the name; `null` removes it. */
	caption?: string | null;
	/**
	 * Order of the items, by themselves or by the name of a summary. With `at`, only the results in
	 * one row or column count, given by an item of its fields: `{ Region: 'North' }`. This needs a
	 * table of Excel 2007 or later.
	 */
	sort?: 'ascending' | 'descending' | 'manual' | { order: 'ascending' | 'descending'; by?: string; at?: Readonly<Record<string, XlsCellValue>> };
	/** Items to list first, in this order. */
	order?: readonly XlsCellValue[];
	/** Items to leave out; all others are shown. */
	hidden?: readonly XlsCellValue[];
	/** Items shown without the fields inside them. */
	collapsed?: readonly XlsCellValue[];
	/** Show only the items with the highest or lowest result; `null` removes the filter. */
	top?: { count: number; by: string; bottom?: boolean } | null;
	/** Lines with subtotals: automatic, none, or these functions. */
	subtotals?: boolean | readonly XlsPivotFunction[];
	/** Also list items that have no data. */
	showAll?: boolean;
	/** Groups the values of a field of the source; `null` removes its groups. */
	group?: XlsPivotGroupInput | null;
	/** Formulas over the other items of the field, by the name of the new item; `null` removes one. */
	calculatedItems?: Readonly<Record<string, string | null>>;
	/** For fields in the rows: whether the items inside an item start beside it or below it. */
	layout?: 'tabular' | 'outline';
	subtotalsAtTop?: boolean;
	blankLines?: boolean;
}

/** A member of a level: its unique name, such as `[Place].[Region].&[North]`, and its caption. */
export interface XlsPivotMember {
	name: string;
	caption: string;
}

/** A property of the members of a level, by unique name and caption. */
export interface XlsPivotProperty extends XlsPivotMember {
	/** The table shows it in a column of its own, or in a row where its hierarchy is on the columns. Tips show it either way. */
	shown?: boolean;
}

/** A level of a hierarchy. */
export interface XlsPivotLevel extends XlsPivotMember {
	/** Properties of its members, such as the population of cities: unique names of the level and the property. */
	properties?: readonly XlsPivotProperty[];
	/** Members in their order. */
	members?: readonly XlsPivotMember[];
}

/** Hierarchy, measure, named set or key indicator of a cube, as `cube.hierarchies` lists them. */
export interface XlsPivotHierarchy {
	/** Unique name, such as `[Place].[Geo]`. */
	name: string;
	caption: string;
	kind: 'hierarchy' | 'attribute' | 'measure' | 'set' | 'kpi';
	axis?: 'rows' | 'columns' | 'pages' | 'values';
	/** The levels that the table shows, with the members it had at its last refresh. */
	levels?: (XlsPivotLevel & { members: XlsPivotMember[] })[];
	/** Caption of the member that filters the table, for one above it. */
	page?: string;
	/** Unique name of the member for all, such as `[Place].[Geo].[All]`; `null` for a hierarchy without one. */
	all?: string | null;
	/** Unique name of the member that counts where the table does not show the hierarchy, when it is not the one for all. */
	default?: string;
	/** Unique name of the dimension, such as `[Place]`. */
	dimension?: string;
	/** The attribute that tells the members of its dimension apart. */
	key?: boolean;
	/** Belongs to a dimension of time. */
	time?: boolean;
	/** Not offered to the user. */
	hidden?: boolean;
	/** Folder in the list of fields. */
	folder?: string;
	/** Name of the measure group of a measure or key indicator. */
	group?: string;
	/** Unique name of the hierarchy whose members a named set lists; absent when it lists combinations. */
	of?: string;
	/** Icons that show a result of a key indicator, by the number in MS-XLS 2.4.273.46. */
	icons?: number;
	/** Unique names of the measures of a key indicator. */
	indicator?: { value?: string; goal?: string; status?: string; trend?: string; weight?: string; time?: string };
}

/** A measure group with the unique names of the dimensions it uses. */
export interface XlsPivotMeasureGroup {
	name: string;
	caption: string;
	dimensions: readonly string[];
}

/** What the workbook knows of the cube behind a table. */
export interface XlsPivotCubeInfo {
	hierarchies: XlsPivotHierarchy[];
	/** OLE DB connection. */
	connection?: string;
	/** Dimensions besides the one of the measures. */
	dimensions?: XlsPivotMember[];
	measureGroups?: XlsPivotMeasureGroup[];
	/** Set when the table shows calculated members of its hierarchies. */
	calculatedMembers?: boolean;
}

export interface XlsPivotTable {
	name: string;
	/** Cells of the table without its page fields. */
	range: XlsRange;
	source: XlsPivotSource;
	/** Excel rebuilds the table when it opens the file. */
	refreshOnLoad: boolean;
	fields: XlsPivotField[];
	/** Names of the fields on each axis, from the outside in. */
	rows: string[];
	columns: string[];
	pages: string[];
	values: XlsPivotValue[];
	/** The item that page fields are filtered to, by field name; absent for those that show all. */
	pageItems?: Record<string, XlsCellValue>;
	/** Totals that are turned off. */
	grandTotals?: { rows: boolean; columns: boolean };
	/** Axis along which several values are listed. */
	valuesAxis?: 'rows' | 'columns';
	/** For a table on an OLAP cube: what the workbook knows of the cube. */
	cube?: XlsPivotCubeInfo;
}

/** Another workbook that formulas refer to. */
export interface XlsExternalBook {
	/** Absolute path or URL, or a path relative to this workbook. */
	path: string;
	/** `cells` is absent when the file keeps no values of the sheet. */
	sheets: { name: string; cells?: XlsExternalCell[] }[];
	/** Names of the workbook that formulas use. */
	names?: XlsExternalName[];
}

export interface XlsExternalName {
	name: string;
	/** Sheet of the other workbook that owns the name; absent for a name of the workbook. */
	sheet?: string;
	/** The range the name stood for when Excel last read it, when the file keeps one. */
	refersTo?: { sheet: string; range: XlsRange };
	/** The name does not stand for a range, so that the file keeps `#REF!` in place of its value. */
	lost?: true;
}

/** How a workbook is read. */
export interface XlsReadOptions {
	/**
	 * Shows the folder of other workbooks in formula text, as Excel does while they are closed:
	 * `'C:\\data\\[Prices.xls]List'!A1` and not `'[Prices.xls]List'!A1`. A string is the folder of this
	 * workbook, for links that the file stores relative to it.
	 */
	externalPaths?: boolean | string;
}

/** How formulas of the workbook are calculated. */
export interface XlsCalculationSettings {
	/** Circular references are calculated repeatedly instead of being an error. */
	iterate: boolean;
	maxIterations: number;
	/** Repetition stops when no number changes by this much. */
	maxChange: number;
	/** Results are rounded to what their cells show. */
	precisionAsDisplayed: boolean;
}

export interface XlsWorkbook {
	/** 8 for Excel 97-2003, 5 for Excel 5.0/95, and 4, 3 or 2 for the Excel of that number. */
	biffVersion: 8 | 5 | 4 | 3 | 2;
	/** Dates count from 1904-01-01 (`DATEMODE`). */
	date1904: boolean;
	sheets: XlsSheet[];
	fonts: XlsFont[];
	xfs: XlsXf[];
	/** `FORMAT` records by number format id (custom and locale built-ins). */
	numberFormats: Map<number, string>;
	/** The effective 64-entry palette (`RRGGBB`), `PALETTE` overrides applied. */
	palette: string[];
	names: XlsName[];
	/** Other workbooks that formulas refer to; absent when there are none. */
	externalBooks?: XlsExternalBook[];
	calculation: XlsCalculationSettings;
	/** Zero-based index of the active sheet (`WINDOW1`). */
	activeSheet: number;
	/** `CODEPAGE`, when present. */
	codepage?: number;
	/** Workbook structure protection (`PROTECT` in the globals). */
	structureLocked: boolean;
	/** Workbook-level content this reader saw but does not model (VBA, pivot caches, ...). */
	unsupported: string[];
}

export type XlsReadErrorCode = 'encrypted' | 'unsupported-version' | 'corrupt';

/** Thrown by `readXlsWorkbook` for encrypted, unknown or unreadable input. */
export class XlsReadError extends Error {
	readonly code: XlsReadErrorCode;
	constructor(code: XlsReadErrorCode, message: string) {
		super(message);
		this.name = 'XlsReadError';
		this.code = code;
	}
}
