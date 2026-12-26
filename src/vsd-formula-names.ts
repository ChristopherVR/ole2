/** Names that ShapeSheet formulas use, with the numbers that a binary Visio v11 file stores for
 * them. The numbers were read from drawings that Visio 16 saved after it was given each name. */

export interface VsdFunctionInfo {
	readonly name: string;
	readonly number: number;
	/** Fewest arguments that Visio takes. */
	readonly least: number;
	/** Stored with an argument count, because the number of arguments varies. */
	readonly variadic: boolean;
	/** Token that starts a call. */
	readonly token: number;
}

/** `name:number:arguments`, by the token that starts a call. */
const FUNCTIONS: Readonly<Record<number, string>> = {
	0x80:
		'ABS:f:1 ACOS:58:1 ANG360:5d:1 ASIN:59:1 ATAN:5a:1 ATAN2:12:2 BITAND:20:2 BITNOT:23:1 ' +
		'BITOR:21:2 BITXOR:22:2 BLEND:e2:3 BLOB:d5:1 CHAR:7d:1 COS:24:1 COSH:25:1 DATE:3a:3 ' +
		'DECIMALSEP:c6:0 DEFAULTEVENT:4b:0 DEG:15:1 DOCMD:82:1 DOOLEVERB:4f:1 EVALTEXT:37:1 ' +
		'FIELDPICTURE:c2:1 FORMAT:7c:2 FORMULAEXISTS:c8:1 GOTOPAGE:50:1 GUARD:41:1 HELP:52:1 ' +
		'HUEDIFF:e1:2 INT:3d:1 INTERSECTX:9d:6 INTERSECTY:9e:6 INTUP:5c:1 ISERR:54:1 ISERRNA:55:1 ISERROR:53:1 ' +
		'ISERRVALUE:56:1 LEN:cc:1 LISTSEP:bc:0 LN:2a:1 LOCALFORMULAEXISTS:c9:1 LOG10:2b:1 ' +
		'LOWER:99:1 LUMDIFF:df:2 MAGNITUDE:42:4 MID:cd:3 MODULUS:62:2 MSOSHADE:ed:2 ' +
		'MSOTINT:ec:2 NA:4a:0 NEARESTPOINTONPATH:f1:3 NOT:1f:1 OPENFILE:7b:1 ' +
		'OPENGROUPWIN:4d:0 OPENSHEETWIN:4e:0 OPENTEXTWIN:4c:0 PATHSEGMENT:10b:2 PI:13:0 ' +
		'PNT:b:2 PNTX:c:1 PNTY:d:1 POW:10:2 QUEUEMARKEREVENT:d2:1 RAD:14:1 RECTSECT:61:5 ' +
		'REF:31:0 REPLACE:ce:4 REPT:cf:2 REWIDEN:d7:3 ROUND:3f:2 RUNADDON:51:1 ' +
		'RUNADDONWARGS:79:2 SATDIFF:e0:2 SEGMENTCOUNT:10a:1 SETATREFEVAL:da:1 SETF:7e:2 ' +
		'SHADE:dd:2 SIN:26:1 SINH:27:1 SQRT:11:1 STRSAMEEX:c4:4 TAN:28:1 TANH:29:1 ' +
		'TEXTHEIGHT:2e:2 THEMEGUARD:e3:1 THEMERESTORE:e5:1 TIME:3b:3 TINT:dc:2 TONE:de:2 ' +
		'TRIM:d1:1 TRUNC:40:2 UNICHAR:d6:1 UPPER:98:1 USERUI:64:3 _MARKER:32:1',
	0x7a:
		'ANGLETOLOC:a4:3 ANGLETOPAR:a5:3 BLUE:87:1 CATEGORY:b4:0 COMPANY:b3:0 CREATOR:ab:0 ' +
		'DESCRIPTION:ac:0 DIRECTORY:ad:0 DOCCREATION:a6:0 DOCLASTEDIT:a8:0 DOCLASTPRINT:a7:0 ' +
		'DOCLASTSAVE:a9:0 FILENAME:ae:0 FONT:111:1 FONTTOID:e8:1 GREEN:86:1 HSL:84:3 HUE:88:1 ' +
		'HYPERLINKBASE:b5:0 ISTHEMED:110:0 KEYWORDS:af:0 LOC:e:1 LOCTOLOC:a2:3 LOCTOPAR:a3:3 ' +
		'LUM:8a:1 MANAGER:b2:0 NOW:3c:0 PAGECOUNT:aa:0 PAR:33:1 RAND:2c:0 RED:85:1 RGB:83:3 ' +
		'SAT:89:1 SUBJECT:b0:0 THEME:db:1 THEMECBV:114:2 THEMEPROP:112:1 TITLE:b1:0 ' +
		'_WALKGLUE:70:3 _XFTRIGGER:73:1',
	0x81:
		'ANGLEALONGPATH:f0:2 ARG:e7:1 BOUND:d3:5 CALLTHIS:9b:1 CEILING:5f:1 CY:97:1 DATETIME:8e:1 DATEVALUE:8c:1 ' +
		'DAY:94:1 DAYOFYEAR:96:1 DEPENDSON:7a:1 EVALCELL:e6:1 FIND:ca:2 FLOOR:5e:1 ' +
		'FORMATEX:9a:2 GRAVITY:60:1 HOUR:8f:1 HYPERLINK:9c:1 INDEX:80:2 LEFT:cb:1 LOOKUP:7f:2 ' +
		'MAX:9:1 MIN:a:1 MINUTE:90:1 MONTH:93:1 NURBS:a1:4 PATHLENGTH:ee:1 PLAYSOUND:81:1 ' +
		'POINTALONGPATH:ef:2 POLYLINE:9f:2 RIGHT:d0:1 RUNMACRO:c7:1 SECOND:91:1 SETATREF:d8:1 ' +
		'SETATREFEXPR:d9:0 SHAPETEXT:c5:1 SIGN:5b:1 STRSAME:c3:2 SUBSTITUTE:d4:3 SUM:8:1 ' +
		'TEXTWIDTH:2d:1 TIMEVALUE:8d:1 WEEKDAY:95:1 YEAR:92:1',
	0x7b:
		'BOUNDINGBOXDIST:eb:1 BOUNDINGBOXRECT:ea:1 CALLOUTCOUNT:f9:0 CONTAINERCOUNT:f6:0 ' +
		'CONTAINERMEMBERCOUNT:f7:0 DATA1:b9:0 DATA2:ba:0 DATA3:bb:0 HASCATEGORY:fb:1 ID:bd:0 ' +
		'IS1D:fd:0 LISTMEMBERCOUNT:f4:0 LISTORDER:f5:0 MASTERNAME:c1:0 NAME:c0:0 ' +
		'PAGENAME:b7:0 PAGENUMBER:b8:0 SHEETREF:e9:0 THEMEVAL:10f:0 TYPE:be:0 TYPEDESC:bf:0 ' +
		'USE:8b:1',
};

const byName = new Map<string, VsdFunctionInfo>();
const byNumber = new Map<number, VsdFunctionInfo>();
for (const [key, list] of Object.entries(FUNCTIONS)) {
	const token = Number(key);
	for (const entry of list.split(' ')) {
		const [name = '', number = '', least = ''] = entry.split(':');
		const info: VsdFunctionInfo = {
			name,
			number: Number.parseInt(number, 16),
			least: Number(least),
			variadic: token === 0x81 || token === 0x7b,
			token,
		};
		byName.set(name, info);
		byNumber.set(info.number, info);
	}
}

export const vsdFunctionByName = (name: string): VsdFunctionInfo | undefined =>
	byName.get(name.toUpperCase());
export const vsdFunctionByNumber = (number: number): VsdFunctionInfo | undefined =>
	byNumber.get(number);

export interface VsdObjectCell {
	readonly name: string;
	readonly row: number;
	readonly cell: number;
	/** Number of the cell in a reference; whole-shape cells are numbered through their rows. Cells of
	 * the document sheet have none. */
	readonly code?: number;
}

/** `name:cell:code` for the cells that a sheet has once, by ShapeSheet row. */
const OBJECT_CELLS: Readonly<Record<number, string>> = {
	1:
		'PinX:0:0 PinY:1:1 Width:2:2 Height:3:3 LocPinX:4:4 LocPinY:5:5 Angle:6:6 FlipX:7:7 ' +
		'FlipY:8:8 ResizeMode:9:9',
	2:
		'LineWeight:0:e LineColor:1:f LinePattern:2:10 Rounding:3:30 EndArrowSize:4:2f ' +
		'BeginArrow:5:2d EndArrow:6:2e LineCap:7:62 BeginArrowSize:8:99 LineColorTrans:9:cd ' +
		'CompoundType:10:104',
	3:
		'FillForegnd:0:11 FillBkgnd:1:12 FillPattern:2:13 ShdwForegnd:3:14 ShdwBkgnd:4:15 ' +
		'ShdwPattern:5:16 FillForegndTrans:6:ce FillBkgndTrans:7:cf ShdwForegndTrans:8:d0 ' +
		'ShdwBkgndTrans:9:d1 ShapeShdwType:10:dd ShapeShdwOffsetX:11:de ' +
		'ShapeShdwOffsetY:12:df ShapeShdwObliqueAngle:13:e0 ShapeShdwScaleFactor:14:e1 ' +
		'ShapeShdwBlur:15:13b ShapeShdwShow:16:144',
	4:
		'BeginX:0:a BeginY:1:b EndX:2:c EndY:3:d',
	5:
		'TheData:0:4b TheText:1:4c EventDblClick:2:4d EventXFMod:3:4e EventDrop:4:4f ' +
		'_EventPatMas:5:50 EventTextOverflow:6:96 EventMultiDrop:22:ff',
	6:
		'LayerMember:0:76',
	8:
		'EnableLineProps:0:ca EnableFillProps:1:cb EnableTextProps:2:cc HideForApply:3:bf',
	10:
		'PageWidth:0:53 PageHeight:1:54 ShdwOffsetX:2:55 ShdwOffsetY:3:56 PageScale:4:52 ' +
		'DrawingScale:5:51 DrawingSizeType:6:5d DrawingScaleType:7:5e _Unused5F:8:5f ' +
		'_Unused60:9:60 _UpdateNotes:12:61 InhibitSnap:26:84 PageLockReplace:27:140 ' +
		'PageLockDuplicate:28:14b UIVisibility:34:e2 ShdwType:35:f6 ShdwObliqueAngle:36:f7 ' +
		'ShdwScaleFactor:37:f8 DrawingResizeType:38:103',
	11:
		'LeftMargin:0:34 RightMargin:1:35 TopMargin:2:32 BottomMargin:3:33 VerticalAlign:4:31 ' +
		'TextBkgnd:5:36 DefaultTabStop:6:9a TextMaxDepth:7:9b TextGeometry:8:9c ' +
		'TextContainer:9:9d TextDirection:10:9e TextBkgndTrans:11:d2 _UnusedE5:12:e5 ' +
		'_UnusedE6:13:e6 _UnusedE7:14:e7',
	12:
		'TxtPinX:0:1d TxtPinY:1:1e TxtWidth:2:1f TxtHeight:3:20 TxtLocPinX:4:21 ' +
		'TxtLocPinY:5:22 TxtAngle:6:23',
	14:
		'AlignLeft:0:17 AlignCenter:1:18 AlignRight:2:19 AlignTop:3:1a AlignMiddle:4:1b ' +
		'AlignBottom:5:1c',
	15:
		'LockWidth:0:37 LockHeight:1:38 LockMoveX:2:39 LockMoveY:3:3a LockAspect:4:3b ' +
		'LockDelete:5:3c LockBegin:6:3d LockEnd:7:3e LockRotate:8:3f LockCrop:9:40 ' +
		'LockVtxEdit:10:41 LockTextEdit:11:42 LockFormat:12:43 LockGroup:13:44 ' +
		'LockCalcWH:14:45 LockSelect:15:46 LockCustProp:16:47 LockFromGroupFormat:17:48 ' +
		'LockThemeColors:18:49 LockThemeEffects:19:4a LockThemeConnectors:20:13c ' +
		'LockThemeFonts:21:13d LockThemeIndex:22:148 LockReplace:23:13e LockVariation:24:150',
	16:
		'HelpTopic:0:74 Copyright:1:75',
	17:
		'NoObjHandles:0:57 NonPrinting:1:58 NoCtlHandles:2:59 NoAlignBox:3:5a ' +
		'UpdateAlignBox:4:5b HideText:5:5c _Unused83:6:83 ShapeTabStop:7:97 DynFeedback:8:63 ' +
		'GlueType:9:64 WalkPreference:10:65 BegTrigger:11:66 EndTrigger:12:67 ObjType:13:77 ' +
		'_Unused78:14:78 _Unused79:15:79 Comment:16:98 IsDropSource:17:c0 ' +
		'NoLiveDynamics:18:85 LocalizeMerge:19:fe NoProofing:20:151 Calendar:25:d7 ' +
		'LangID:26:d8 ShapeKeywords:27:d9 DropOnPageScale:28:f5',
	18:
		'XRulerDensity:0:68 YRulerDensity:1:69 XRulerSpacing:2:6a YRulerSpacing:3:6b ' +
		'XRulerOrigin:4:6c YRulerOrigin:5:6d XGridDensity:6:6e YGridDensity:7:6f ' +
		'XGridSpacing:8:70 YGridSpacing:9:71 XGridOrigin:10:72 YGridOrigin:11:73',
	20:
		'OutputFormat:0 LockPreview:1 Metric:2 AddMarkup:3 ViewMarkup:4 DocLockReplace:5 ' +
		'NoCoauth:6 DocLockDuplicatePage:7 PreviewQuality:9 PreviewScope:10 DocLangID:19',
	21:
		'Gamma:0:88 Contrast:1:89 Brightness:2:8a Sharpen:3:8b Blur:4:8c Denoise:5:8d ' +
		'Transparency:6:8e _Unused8F:7:8f _Unused90:8:90',
	22:
		'SelectMode:0:91 DisplayMode:1:92 IsDropTarget:2:93 IsSnapTarget:3:94 ' +
		'IsTextEditTarget:4:95 DontMoveChildren:5:c7',
	23:
		'ShapePermeableX:0:9f ShapePermeableY:1:a0 ShapePermeablePlace:2:a1 ' +
		'Relationships:3:101 ShapeFixedCode:8:a2 ShapePlowCode:9:a3 ShapeRouteStyle:10:a4 ' +
		'ShapePlaceStyle:11:a5 ConFixedCode:12:a6 ConLineJumpCode:13:a7 ' +
		'ConLineJumpStyle:14:a8 ShapePlaceDepth:15:a9 ConLineJumpDirX:16:c4 ' +
		'ConLineJumpDirY:17:c5 ShapePlaceFlip:18:d5 ConLineRouteExt:19:d6 ShapeSplit:20:db ' +
		'ShapeSplittable:21:dc DisplayLevel:22:100',
	24:
		'ResizePage:0:aa EnableGrid:1:ab DynamicsOff:2:ac CtrlAsInput:3:ad ' +
		'AvoidPageBreaks:4:102 PlaceStyle:8:ae RouteStyle:9:af PlaceDepth:10:b0 ' +
		'PlowCode:11:b1 LineJumpCode:12:b2 LineJumpStyle:13:b3 PageLineJumpDirX:14:c2 ' +
		'PageLineJumpDirY:15:c3 LineToNodeX:16:b4 LineToNodeY:17:b5 BlockSizeX:18:b6 ' +
		'BlockSizeY:19:b7 AvenueSizeX:20:b8 AvenueSizeY:21:b9 LineToLineX:22:ba ' +
		'LineToLineY:23:bb LineJumpFactorX:24:bc LineJumpFactorY:25:bd LineAdjustFrom:26:c8 ' +
		'LineAdjustTo:27:c9 PlaceFlip:28:d3 LineRouteExt:29:d4 PageShapeSplit:30:da',
	25:
		'PageLeftMargin:0:e9 PageRightMargin:1:ea PageTopMargin:2:eb PageBottomMargin:3:ec ' +
		'ScaleX:4:ed ScaleY:5:ee PagesX:6:ef PagesY:7:f0 CenterX:8:f1 CenterY:9:f2 ' +
		'OnPage:10:f3 PrintGrid:11:f4 PrintPageOrientation:16:f9 PaperKind:17:fa ' +
		'PaperSource:18:fb',
};

const cellByName = new Map<string, VsdObjectCell>();
const cellByCode = new Map<number, VsdObjectCell>();
const cellByPlace = new Map<string, VsdObjectCell>();
for (const [key, list] of Object.entries(OBJECT_CELLS)) {
	for (const entry of list.split(' ')) {
		const [name = '', cell = '', code] = entry.split(':');
		const info: VsdObjectCell = {
			name,
			row: Number(key),
			cell: Number(cell),
			...(code === undefined ? {} : { code: Number.parseInt(code, 16) }),
		};
		cellByName.set(name.toLowerCase(), info);
		if (info.code !== undefined) cellByCode.set(info.code, info);
		cellByPlace.set(`${info.row}.${info.cell}`, info);
	}
}

export const vsdObjectCellByName = (name: string): VsdObjectCell | undefined =>
	cellByName.get(name.toLowerCase());
export const vsdObjectCellByCode = (code: number): VsdObjectCell | undefined => cellByCode.get(code);
export const vsdObjectCell = (row: number, cell: number): VsdObjectCell | undefined =>
	cellByPlace.get(`${row}.${cell}`);

/** Rows that a sheet can have several of, by section. `first` is the cell that a bare row name
 * stands for, and `named` rows are addressed by the number of their name. */
export interface VsdRowSection {
	readonly name: string;
	readonly section: number;
	readonly named: boolean;
	readonly cells: readonly string[];
	readonly first?: number;
}

const section = (
	name: string,
	number: number,
	cells: string,
	options: Partial<VsdRowSection> = {},
): VsdRowSection => ({ name, section: number, named: false, cells: cells.split(' '), ...options });

/** Cells by number; `-` is one that Visio has no public name for. */
export const VSD_ROW_SECTIONS: readonly VsdRowSection[] = [
	section(
		'Char',
		3,
		'Font Color Style Case Pos FontScale - Size DblUnderline Overline Strikethru - - ' +
			'DoubleStrikethrough - - Letterspace ColorTrans - - - - - - - - - - - - - - - - - - - - - - - ' +
			'- - - - - - - - - - AsianFont ComplexScriptFont - ComplexScriptSize - - LangID',
	),
	section(
		'Para',
		4,
		'IndFirst IndLeft IndRight SpLine SpBefore SpAfter HorzAlign Bullet BulletStr BulletFont - ' +
			'BulletFontSize TextPosAfterBullet Flags',
	),
	section('Scratch', 6, 'X Y A B C D'),
	section('Connections', 7, 'X Y DirX DirY Type AutoGen Prompt', { named: true }),
	section('Fields', 8, 'Value EditMode Format Type UICat UICod UIFmt Calendar ObjectKind'),
	section('Controls', 9, 'X Y XDyn YDyn XCon YCon CanGlue Type Prompt', { named: true, first: 0 }),
	section(
		'Actions',
		0xf0,
		'Menu - - Action Checked Disabled ReadOnly Invisible BeginGroup FlyoutChild - - - - TagName ' +
			'ButtonFace SortKey',
		{ named: true, first: 0 },
	),
	section(
		'Layers',
		0xf1,
		'Name - Color Status Visible Print Active Locked Snap Glue NameUniv ColorTrans',
	),
	section('User', 0xf2, 'Value Prompt', { named: true, first: 0 }),
	section(
		'Prop',
		0xf3,
		'Value Prompt Label Format SortKey Type Invisible Verify DataLinked - - - - - LangID Calendar',
		{ named: true, first: 0 },
	),
	section(
		'Hyperlink',
		0xf4,
		'Description Address SubAddress ExtraInfo Frame NewWindow - Default Invisible - - - - - - SortKey',
		{ named: true, first: 0 },
	),
];

export interface VsdUnit {
	readonly name: string;
	/** Internal value, in inches, radians or days, of one of this unit. */
	readonly size: number;
	/** What the unit measures: arithmetic on mixed kinds keeps the first one's unit. */
	readonly kind: 'number' | 'percent' | 'length' | 'angle' | 'duration' | 'date';
}

/** Pi as ShapeSheet formulas know it. */
export const VSD_PI = 3.1415926535898;
const MM = 1 / 25.4;
const DEGREE = VSD_PI / 180;
const unit = (name: string, size: number, kind: VsdUnit['kind'] = 'length'): VsdUnit => ({
	name,
	size,
	kind,
});

/** Units that measure an area by themselves, acre and hectare, in square inches as Visio stores them. */
export const VSD_AREA_UNITS: ReadonlyMap<number, number> = new Map([
	[0x24, 6272639.999999968],
	[0x25, 15500031.000062002],
]);

/** Two units that are shown together, as in `5 ft 3 in` or `1 p 6`, by the byte of the pair. */
export const VSD_UNIT_PAIRS: ReadonlyMap<number, { readonly whole: number; readonly part: number }> = new Map([
	[0x31, { whole: 0x33, part: 0x32 }],
	[0x34, { whole: 0x36, part: 0x35 }],
	[0x43, { whole: 0x42, part: 0x41 }],
]);

/** Units by the byte that is stored in front of a number. */
export const VSD_UNITS: ReadonlyMap<number, VsdUnit> = new Map([
	[0x20, unit('', 1, 'number')],
	[0x21, unit('%', 0.01, 'percent')],
	// Units of area, given as the side of a square; they only occur with the power 2.
	[0x24, unit('acre', Math.sqrt(43560) * 12)],
	[0x25, unit('ha', 100_000 * MM)],
	[0x28, unit('date', 1, 'date')],
	[0x2b, unit('ew', 7, 'duration')],
	[0x2c, unit('ed', 1, 'duration')],
	[0x2d, unit('eh', 1 / 24, 'duration')],
	[0x2e, unit('em', 1 / 1440, 'duration')],
	[0x2f, unit('es', 1 / 86400, 'duration')],
	[0x30, unit('pt', 1 / 72)],
	[0x31, unit('p', 1 / 6)],
	[0x32, unit('pt', 1 / 72)],
	[0x33, unit('p', 1 / 6)],
	[0x34, unit('c', 4.5 * MM)],
	[0x35, unit('d', 0.375 * MM)],
	[0x36, unit('c', 4.5 * MM)],
	// The units of the page and of the drawing, which are shown in the page's own unit.
	[0x3f, unit('in', 1)],
	[0x40, unit('in', 1)],
	[0x41, unit('in', 1)],
	[0x42, unit('ft', 12)],
	[0x43, unit('ft', 12)],
	[0x44, unit('mi', 63360)],
	[0x45, unit('cm', 10 * MM)],
	[0x46, unit('mm', MM)],
	[0x47, unit('m', 1000 * MM)],
	[0x48, unit('km', 1000000 * MM)],
	[0x49, unit('in', 1)],
	[0x4b, unit('yd', 36)],
	[0x4c, unit('nm', 1852000 * MM)],
	// The drawing's angle unit, which is shown in degrees.
	[0x50, unit('deg', DEGREE, 'angle')],
	[0x51, unit('deg', DEGREE, 'angle')],
	[0x52, unit('deg', DEGREE, 'angle')],
	[0x53, unit('rad', 1, 'angle')],
]);

/** Splits a value of a pair of units into its whole units and the rest in the smaller unit. */
export function splitVsdPair(value: number, code: number): { sign: string; whole: number; part: number } {
	const pair = VSD_UNIT_PAIRS.get(code)!;
	const ratio = Math.abs(value) / VSD_UNITS.get(pair.whole)!.size;
	const whole = Math.trunc(ratio + 1e-12);
	// Every pair has twelve of the smaller unit.
	const rest = (ratio - whole) * 12;
	return { sign: value < 0 ? '-' : '', whole, part: rest < 1e-10 ? 0 : rest };
}

/** Splits an angle into degrees, minutes and seconds, with the seconds as exact as Visio writes them. */
export function splitVsdAngle(value: number): { sign: string; degrees: number; minutes: number; seconds: number } {
	const total = Number(((Math.abs(value) * 180 * 3600) / VSD_PI).toPrecision(14));
	const whole = Math.trunc(total / 60);
	return {
		sign: value < 0 ? '-' : '',
		degrees: Math.trunc(whole / 60),
		minutes: whole % 60,
		seconds: Number((total - whole * 60).toFixed(9)),
	};
}
