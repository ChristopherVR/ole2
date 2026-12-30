/**
 * What the form of a macro project shows and holds, as plain data. Places and
 * sizes are in points.
 *
 * @module vba-form-types
 */

import type { PptControl, PptControlType } from './ppt/edit/form-controls.js';
import type { PptControlFont } from './ppt/edit/control-font.js';
import type { VbaLibraryClass, VbaLibrarySettings, VbaLibrarySettingsChange } from './vba-form-library.js';
import type {
	BORDERS, CYCLES, DROP_STYLES, DROP_WHEN, EFFECTS, LIST_STYLES, MATCH_ENTRIES, MOUSE_POINTERS, MULTI_SELECT, ORIENTATIONS, PICTURE_ALIGNS,
	PICTURE_SIZE_MODES, SCROLL_BARS, TAB_ORIENTATIONS, TAB_STYLES, TRANSITIONS, VbaSystemColor,
} from './vba-form-values.js';

/** RRGGBB, or a colour that follows the settings of Windows. */
export type VbaFormColor = string | VbaSystemColor;
export type VbaFormFont = PptControlFont;
export type VbaFormControlType = PptControlType | 'tabStrip' | 'frame' | 'multiPage' | 'page' | 'other';

/** The area of a form, frame or page. */
export interface VbaFormSurface {
	readonly fillColor?: VbaFormColor;
	readonly textColor?: VbaFormColor;
	readonly borderColor?: VbaFormColor;
	readonly borderStyle?: keyof typeof BORDERS;
	readonly effect?: keyof typeof EFFECTS;
	/** Font that new controls take; undefined for that of the form or frame around it. */
	readonly font?: VbaFormFont;
	readonly picture?: Uint8Array;
	readonly pictureAlign?: keyof typeof PICTURE_ALIGNS;
	readonly pictureSizeMode?: keyof typeof PICTURE_SIZE_MODES;
	readonly pictureTiling?: boolean;
	readonly mousePointer?: keyof typeof MOUSE_POINTERS;
	readonly mouseIcon?: Uint8Array;
	/** Percent. */
	readonly zoom?: number;
	readonly scrollBars?: keyof typeof SCROLL_BARS;
	/** Bars that show even when there is nothing to scroll to. */
	readonly keepScrollBars?: keyof typeof SCROLL_BARS;
	/** Size of the area to scroll in, and where it stands; 0 for the size that shows. */
	readonly scrollWidth?: number;
	readonly scrollHeight?: number;
	readonly scrollLeft?: number;
	readonly scrollTop?: number;
	/** Where the Tab key goes after the last control. */
	readonly cycle?: keyof typeof CYCLES;
}

/** One tab of a tab strip. */
export interface VbaFormTab {
	readonly caption: string;
	readonly name: string;
	readonly tip: string;
	readonly tag: string;
	readonly accelerator: string;
	readonly visible: boolean;
	readonly enabled: boolean;
}

/** Settings that any control on a form has. */
interface Placed {
	readonly name: string;
	readonly left: number;
	readonly top: number;
	readonly width: number;
	readonly height: number;
	readonly visible: boolean;
	readonly tabStop: boolean;
	/** Place among the controls of the same form, frame or page that the Tab key visits. */
	readonly tabIndex: number;
	readonly tag: string;
	readonly tip: string;
	readonly helpContextId: number;
	/** Cell that the value comes from, and cells that a list comes from. */
	readonly controlSource: string;
	readonly rowSource: string;
	/** The button that the Enter key, or the Esc key, stands for. */
	readonly default: boolean;
	readonly cancel: boolean;
}

/** Settings that only some kinds of controls have; `read` leaves out those that do not apply. */
interface Special {
	readonly borderColor?: VbaFormColor;
	readonly borderStyle?: keyof typeof BORDERS;
	readonly effect?: keyof typeof EFFECTS;
	readonly mousePointer?: keyof typeof MOUSE_POINTERS;
	readonly accelerator?: string;
	/** Whether the area behind the text is filled. */
	readonly opaque?: boolean;
	readonly wordWrap?: boolean;
	readonly autoSize?: boolean;
	readonly takeFocusOnClick?: boolean;
	readonly captionLeft?: boolean;
	readonly passwordChar?: string;
	readonly scrollBars?: keyof typeof SCROLL_BARS;
	readonly integralHeight?: boolean;
	readonly hideSelection?: boolean;
	readonly enterKeyBehavior?: boolean;
	readonly tabKeyBehavior?: boolean;
	/** Whether the text stays selected as it was when the control gets the focus. */
	readonly keepSelection?: boolean;
	readonly autoTab?: boolean;
	readonly dragBehavior?: boolean;
	readonly selectionMargin?: boolean;
	readonly columnCount?: number;
	/** Points; a column without a width of its own has undefined. */
	readonly columnWidths?: readonly (number | undefined)[];
	readonly columnHeads?: boolean;
	readonly boundColumn?: number;
	readonly textColumn?: number;
	readonly listRows?: number;
	/** Points; 0 for the width of the control. */
	readonly listWidth?: number;
	readonly listStyle?: keyof typeof LIST_STYLES;
	readonly matchEntry?: keyof typeof MATCH_ENTRIES;
	readonly matchRequired?: boolean;
	readonly multiSelect?: keyof typeof MULTI_SELECT;
	/** Whether clicks also lead to a third state, neither checked nor cleared. */
	readonly tripleState?: boolean;
	/** A combo box that only takes what is in its list. */
	readonly dropDownList?: boolean;
	readonly showDropButton?: keyof typeof DROP_WHEN;
	readonly dropButton?: keyof typeof DROP_STYLES;
	readonly smallChange?: number;
	readonly largeChange?: number;
	/** Milliseconds between two steps while a button is held. */
	readonly delay?: number;
	readonly orientation?: keyof typeof ORIENTATIONS;
	readonly proportionalThumb?: boolean;
	/** Tabs of a tab strip, and how those of a MultiPage look. */
	readonly tabs?: readonly VbaFormTab[];
	/** The tab or page that shows. */
	readonly selected?: number;
	readonly tabOrientation?: keyof typeof TAB_ORIENTATIONS;
	readonly tabStyle?: keyof typeof TAB_STYLES;
	readonly multiRow?: boolean;
	readonly tabWidth?: number;
	readonly tabHeight?: number;
	/** How a page appears, and in how many milliseconds. */
	readonly transition?: keyof typeof TRANSITIONS;
	readonly transitionPeriod?: number;
}
type Shared = Omit<PptControl, 'type' | 'textColor' | 'fillColor' | 'picture' | 'mouseIcon' | 'font' | 'pictureSizeMode' | 'pictureAlign' | 'pictureTiling' | 'enabled'>;

/** A control on a form, frame or page. */
export interface VbaFormControl extends Placed, Special, Shared, Omit<VbaFormSurface, keyof Special> {
	readonly type: VbaFormControlType;
	readonly enabled?: boolean;
	/** Controls in a frame or on a page, and the pages of a MultiPage. */
	readonly controls?: readonly VbaFormControl[];
	/** Class of a control that is not one of Microsoft Forms. */
	readonly classId?: string;
	/** Name of that class, for those whose state is known here: RefEdit, which has the settings of a text box,
	 * and the common controls of Windows, whose own settings are in `settings`. */
	readonly className?: VbaLibraryClass;
	readonly settings?: VbaLibrarySettings;
}

type Changes = Omit<VbaFormControl, 'type' | 'controls' | 'classId' | 'className' | 'font' | 'picture' | 'mouseIcon' | 'tabs' | 'settings'>;
/** `null` removes a picture, and gives back the usual font. */
export interface VbaFormControlChange extends Partial<Changes> {
	readonly font?: Partial<VbaFormFont> | null;
	readonly picture?: Uint8Array | null;
	readonly mouseIcon?: Uint8Array | null;
	readonly tabs?: readonly Partial<VbaFormTab>[];
	readonly settings?: VbaLibrarySettingsChange;
}
/** A control to add, with those in it. Without a name it gets one such as `Label1`. */
export interface VbaNewFormControl extends VbaFormControlChange {
	/** A `refEdit` control reads as `other` with the class name `RefEdit`. */
	readonly type: Exclude<VbaFormControlType, 'other'> | 'refEdit';
	readonly controls?: readonly VbaNewFormControl[];
}

/** A form of a macro project. Its size is that of the area inside the window. */
export interface VbaForm extends VbaFormSurface {
	readonly name: string;
	readonly caption: string;
	readonly width: number;
	readonly height: number;
	/** Place of the window when `startUpPosition` is `manual`. */
	readonly left?: number;
	readonly top?: number;
	readonly startUpPosition: 'manual' | 'centerOwner' | 'centerScreen' | 'windowsDefault';
	readonly enabled: boolean;
	readonly showModal: boolean;
	readonly rightToLeft: boolean;
	readonly tag: string;
	readonly helpContextId: number;
	readonly whatsThisButton: boolean;
	readonly whatsThisHelp: boolean;
	readonly controls: readonly VbaFormControl[];
}
/** `null` removes a picture, and gives back the usual font. */
export interface VbaFormChange extends Partial<Omit<VbaForm, 'name' | 'controls' | 'font' | 'picture' | 'mouseIcon'>> {
	readonly font?: Partial<VbaFormFont> | null;
	readonly picture?: Uint8Array | null;
	readonly mouseIcon?: Uint8Array | null;
}
/** A form to add, with its controls and its code. */
export interface VbaNewForm extends VbaFormChange {
	readonly name: string;
	readonly controls?: readonly VbaNewFormControl[];
	readonly code?: string;
}
