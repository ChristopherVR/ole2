/** A built-in control persisted on an Office UserForm. Coordinates are
 * relative to its client area, in points. No live object or source code. */
export interface VbaUserFormControlDesign {
	readonly name: string;
	readonly kind:
		| 'Label'
		| 'CommandButton'
		| 'TextBox'
		| 'CheckBox'
		| 'OptionButton'
		| 'ToggleButton'
		| 'ListBox'
		| 'ComboBox'
		| 'SpinButton'
		| 'ScrollBar';
	readonly caption?: string;
	/** Null is the indeterminate state of a three-state control. */
	readonly value?: string | boolean | number | null;
	readonly tag?: string;
	readonly controlTipText?: string;
	readonly tripleState?: boolean;
	readonly enterKeyBehavior?: boolean;
	readonly tabKeyBehavior?: boolean;
	readonly wordWrap?: boolean;
	readonly groupName?: string;
	readonly multiLine?: boolean;
	readonly maxLength?: number;
	/** 0 allows text entry. 2 restricts input to the drop-down list. */
	readonly style?: 0 | 2;
	readonly listRows?: number;
	readonly matchRequired?: boolean;
	readonly matchEntry?: 0 | 1 | 2;
	readonly listStyle?: 0 | 1;
	readonly multiSelect?: 0 | 1 | 2;
	readonly min?: number;
	readonly max?: number;
	readonly smallChange?: number;
	readonly largeChange?: number;
	readonly orientation?: -1 | 0 | 1;
	readonly delay?: number;
	readonly default?: boolean;
	readonly cancel?: boolean;
	/** Omitted for the file format default of true. */
	readonly tabStop?: boolean;
	readonly visible: boolean;
	readonly enabled: boolean;
	readonly tabIndex?: number;
	readonly left: number;
	readonly top: number;
	readonly width: number;
	readonly height: number;
}

/** Read-only design data. Controls follow persisted site order. */
export interface VbaUserFormDesign {
	readonly name: string;
	readonly caption: string;
	readonly showModal: boolean;
	/** Client area dimensions in points. */
	readonly width: number;
	readonly height: number;
	readonly controls: readonly VbaUserFormControlDesign[];
}
