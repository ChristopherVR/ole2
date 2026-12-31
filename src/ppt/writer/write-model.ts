/**
 * Intermediate model consumed by the legacy binary `.ppt` writer.
 *
 * Callers provide this format-neutral write model directly. It carries the
 * information needed for binary serialization, including gradient fills.
 *
 * All coordinates are EMU; all colours are '#'-less hex RGB strings.
 *
 * @module ppt/writer/write-model
 */

import type { PptChartInput } from '../edit/charts.js';
import type { PptSmartArtContent } from '../ooxml/smart-art-create.js';

export type { PptChartInput } from '../edit/charts.js';
export type { PptSmartArtContent } from '../ooxml/smart-art-create.js';

/** Rectangle in EMU. */
export interface WRect {
	x: number;
	y: number;
	w: number;
	h: number;
}

/**
 * A hyperlink / click-action target, the write-side equivalent of
 * `ElementActionType` (see `hyperlink-model.ts`, which derives one of these
 * from a `PptxAction`). `slideIndex` and `firstSlideIndex` are 0-based
 * indices into `WDeck['slides']`.
 */
export type WHyperlinkKind =
	| { kind: 'url'; url: string }
	| { kind: 'slide'; slideIndex: number }
	| { kind: 'firstSlide' }
	| { kind: 'lastSlide' }
	| { kind: 'prevSlide' }
	| { kind: 'nextSlide' }
	| { kind: 'endShow' }
	| { kind: 'lastViewed' }
	| { kind: 'customShow'; name: string; firstSlideIndex: number; returnAfter?: boolean }
	| { kind: 'openFile'; path: string }
	| { kind: 'openPresentation'; path: string };

/** A resolved mouse-click hyperlink/action, attachable to a shape or a text run. */
export interface WHyperlink {
	target: WHyperlinkKind;
	tooltip?: string;
}

/** A resolved text run. */
export interface WRun {
	text: string;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	sizePt?: number;
	colorRgb?: string;
	fontName?: string;
	/** Run-level (`a:rPr/a:hlinkClick`) mouse-click hyperlink. */
	hyperlink?: WHyperlink;
}

/** A resolved paragraph (one or more runs, terminated implicitly). */
export interface WParagraph {
	indentLevel: number;
	align?: 'l' | 'ctr' | 'r' | 'just';
	hasBullet?: boolean;
	bulletChar?: string;
	bulletColorRgb?: string;
	marginLeftEmu?: number;
	indentEmu?: number;
	runs: WRun[];
}

/** A text body: PowerPoint text type plus paragraphs. */
export interface WTextBody {
	/** TextTypeEnum: 0 = title, 1 = body, 4 = other (plain text box). */
	textType: number;
	paragraphs: WParagraph[];
}

/** A single gradient stop. */
export interface WGradientStop {
	rgb: string;
	position: number;
}

/** Shape fill. */
export type WFill =
	| { kind: 'solid'; rgb: string }
	| { kind: 'gradient'; angleDeg: number; stops: WGradientStop[] }
	| { kind: 'none' };

/** Shape outline. */
export type WLine =
	| { kind: 'line'; rgb: string; widthEmu: number; dash?: string }
	| { kind: 'none' };

/** Fields shared by every drawable node. */
export interface WShapeBase {
	name?: string;
	/** Frame of the shape before it is rotated. */
	anchor: WRect;
	/** Clockwise angle as it is seen, also for a flipped shape. */
	rotationDeg?: number;
	flipH?: boolean;
	flipV?: boolean;
	/** Shape-level (`p:cNvPr/a:hlinkClick`) mouse-click hyperlink/action. */
	hyperlink?: WHyperlink;
	/**
	 * The shape's OOXML round-trip package ([MS-ODRAW] `metroBlob`, built by
	 * `metro-blob-package.ts`). When set, PowerPoint 2007+ re-opens the shape
	 * as the native object the package describes (ink, SmartArt, chart, 3D
	 * model), while a 97-2003 reader still shows this shape's own picture or
	 * placeholder.
	 */
	metroBlob?: Uint8Array;
}

/** A geometric shape, text box, or connector. */
export interface WShape extends WShapeBase {
	kind: 'shape';
	/** MSOSPT shape type (already mapped from the ECMA-376 preset name). */
	spt: number;
	isConnector: boolean;
	fill?: WFill;
	line?: WLine;
	text?: WTextBody;
	placeholderType?: 'title' | 'body' | 'ctrTitle' | 'subTitle';
}

/**
 * An embedded OLE object's payload, wrapped as a classic "OLE Package"
 * object (see `ole-writer.ts`): `data` is the raw embedded file bytes
 * (`data`), with `label` carrying its display name.
 */
export interface WOleEmbed {
	data: Uint8Array;
	label: string;
}

/** A picture shape referencing an entry in the deck's picture list. */
export interface WPicture extends WShapeBase {
	kind: 'picture';
	pictureIndex: number;
	/** Set when this picture is really an OLE object's icon/preview. */
	ole?: WOleEmbed;
}

/** A group of shapes. */
export interface WGroup extends WShapeBase {
	kind: 'group';
	children: WAnyShape[];
	/**
	 * The coordinate space the children's anchors are in (the group's FSPGR);
	 * the group's own anchor when omitted (children in slide space).
	 */
	childRect?: WRect;
}

/**
 * An embedded audio shape. `wavBytes` is the complete WAV file (RIFF header
 * included) written verbatim as the `SoundDataBlob` record (see
 * `media-writer.ts`'s doc comment): real PowerPoint's own 97-2003 SaveAs
 * never populates this record (COM-verified: `Shape.MediaFormat.Length`
 * reads back 0 even from a freshly-launched `PowerPoint.Application`), so
 * this writer exceeds PowerPoint's own exporter rather than matching its
 * (broken) output.
 */
export interface WMedia extends WShapeBase {
	kind: 'media';
	wavBytes: Uint8Array;
	/** Display name (`SoundNameAtom`); PowerPoint shows this in the sound picker. */
	soundName: string;
	/** Picture that shows the sound, by its place in the deck's picture list. Without it the sound cannot be seen on the slide. */
	pictureIndex?: number;
}

/**
 * A movie or sound that the presentation only links to, which is all the
 * format offers for movies and for sounds other than WAV. Needs `preparePptDeck`.
 */
export interface WLinkedMedia extends WShapeBase {
	kind: 'linkedMedia';
	media: 'movie' | 'sound';
	/** Path of the file as PowerPoint opens it: absolute, relative to the presentation, or a web address. */
	path: string;
	/** Poster picture, by its place in the deck's picture list. A plain one is drawn when missing. */
	pictureIndex?: number;
}

/**
 * A chart that PowerPoint edits: an embedded Excel chart with its own
 * workbook. With `metroBlob` newer versions show the OOXML chart in it instead.
 * Needs `preparePptDeck`.
 */
export interface WChart extends WShapeBase {
	kind: 'chart';
	/** The chart and its data, or a binary Excel workbook (`.xls`) whose active sheet shows a chart. */
	chart: PptChartInput | Uint8Array;
	/** Picture on the slide, by its place in the deck's picture list. It is drawn from the chart when missing. */
	pictureIndex?: number;
}

/**
 * SmartArt. Like PowerPoint, the writer stores it as a picture with the OOXML
 * copy that newer versions show instead. Needs `preparePptDeck`.
 */
export interface WSmartArt extends WShapeBase {
	kind: 'smartArt';
	metroBlob: Uint8Array;
	/** Picture on the slide, by its place in the deck's picture list. It is drawn from the drawing part of the copy when missing. */
	pictureIndex?: number;
}

/**
 * SmartArt from nothing but its layout and nodes. The package of the copy is
 * written by `preparePptDeck`; PowerPoint adds its own definitions when it saves.
 */
export interface WNewSmartArt extends WShapeBase, PptSmartArtContent {
	kind: 'smartArt';
	metroBlob?: undefined;
	/** Picture on the slide, by its place in the deck's picture list. It is drawn when missing. */
	pictureIndex?: number;
}

export type WAnyShape = WShape | WPicture | WGroup | WMedia | WLinkedMedia | WChart | WSmartArt | WNewSmartArt;

/** A picture stored in the deck's Pictures stream / BStore. */
export interface WPictureData {
	/** BLIP kind, or `gif` and `tif`, which `preparePptDeck` turns into PNG the way PowerPoint does, or `svg`, which it turns into EMF. */
	extension: 'png' | 'jpg' | 'emf' | 'wmf' | 'dib' | 'gif' | 'tif' | 'svg';
	/** File data (a WMF without its placeable header, a BMP without its file header). */
	bytes: Uint8Array;
	/** `OfficeArtMetafileHeader` geometry, present for `emf`/`wmf` only. */
	metafile?: WMetafileGeometry;
}

/** A metafile BLIP's `rcBounds` (left, top, right, bottom) and `ptSize` in EMU. */
export interface WMetafileGeometry {
	bounds: [number, number, number, number];
	widthEmu: number;
	heightEmu: number;
}

/** A parsed slide ready for binary serialisation. */
export interface WSlide {
	backgroundRgb?: string;
	shapes: WAnyShape[];
	notesParagraphs?: WParagraph[];
	/**
	 * Index into `WDeck.masters` of the main master this slide follows.
	 * Absent, negative or out of range falls back to the first master.
	 */
	masterIndex?: number;
}

/** One indent level of a master text style: paragraph + character defaults. */
export interface WMasterLevel {
	paragraph: Omit<WParagraph, 'runs' | 'indentLevel'>;
	run: Omit<WRun, 'text' | 'hyperlink'>;
}

/**
 * The deck's own master text styles (`p:titleStyle`/`p:bodyStyle`/
 * `p:otherStyle`), levels 0-4, written as the main master's
 * `TextMasterStyleAtom` instances 0/1/4. An absent category keeps
 * PowerPoint's built-in defaults.
 */
export interface WMasterTextStyles {
	title?: WMasterLevel[];
	body?: WMasterLevel[];
	other?: WMasterLevel[];
}

/** One of the main master's placeholders (see `master-placeholders-writer.ts`). */
export type WMasterPlaceholderKind = 'title' | 'body' | 'date' | 'footer' | 'slideNumber';

/** A main-master placeholder: its frame, plus the field text size for date/footer/number. */
export interface WMasterPlaceholder {
	kind: WMasterPlaceholderKind;
	rect: WRect;
	sizePt?: number;
}

/**
 * What the main master carries beyond its text styles, from the deck's own
 * source master (see `master-roundtrip-source.ts`): placeholder frames, the
 * theme-derived colour scheme, and the three round-trip atoms PowerPoint
 * 2007+ writes (already serialised, see `master-roundtrip-writer.ts`).
 */
export interface WMasterRoundTrip {
	placeholders: WMasterPlaceholder[];
	/** ColorSchemeAtom colours (8 '#'-less RGB values). */
	schemeColors?: string[];
	/** RoundTripOArtTextStyles12Atom payload (zipped `p:txStyles`). */
	oartTextStyles?: Uint8Array;
	/** RoundTripTheme12Atom payload (zipped theme package). */
	theme?: Uint8Array;
	/** RoundTripColorMapping12Atom payload (`a:clrMap` XML). */
	colorMapping?: Uint8Array;
	/** The theme's major / minor Latin faces (resolve `+mj-lt` / `+mn-lt` master fonts). */
	themeFonts?: { major?: string; minor?: string };
}

/** The complete deck the writer serialises. */
export interface WDeck {
	widthEmu: number;
	heightEmu: number;
	slides: WSlide[];
	pictures: WPictureData[];
	masterStyles?: WMasterTextStyles;
	/** Main-master placeholders and round-trip records; defaults when absent. */
	master?: WMasterRoundTrip;
	/**
	 * Every main master the deck writes, in order, each slide picking one by
	 * `WSlide.masterIndex`. When absent or empty the deck writes a single
	 * master from `masterStyles` and `master`.
	 */
	masters?: WMaster[];
}

/** One main master: its text styles plus placeholders and round-trip records. */
export interface WMaster {
	styles?: WMasterTextStyles;
	roundTrip?: WMasterRoundTrip;
}
