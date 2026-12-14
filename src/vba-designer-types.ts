/** A built-in control persisted on an Office UserForm. Coordinates are
 * relative to its client area, in points. No live object or source code. */
export interface VbaUserFormControlDesign {
	readonly name: string;
	readonly kind: 'Label' | 'CommandButton' | 'TextBox' | 'CheckBox';
	readonly caption?: string;
	readonly value?: string | boolean;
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
