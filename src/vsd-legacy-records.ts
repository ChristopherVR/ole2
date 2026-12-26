/** Records that grew between Visio 2000 and version 11.
 *
 * The positions were found by looking for the only place of the cell mask at which the formulas of
 * every record in three drawings can be read to the end. What was added stands in front of the
 * mask; the values for it are those that Visio itself writes where nothing was set. */

interface Growth {
	/** Where version 6 has the flag in front of the cell mask. */
	readonly flag: number;
	readonly mask: number;
	/** Bytes that follow the old ones. */
	readonly added: string;
	/** Bytes of the mask in version 11. */
	readonly nextMask: number;
	/** Old bytes that are kept, if not all of them. */
	readonly kept?: number;
}

const ZERO = (count: number): string => '00'.repeat(count);
/** A number with its unit that is zero inches, and an unset colour. */
const NO_LENGTH = `3f${ZERO(8)}`;
const UNSET = 'e9ff';

const GROWTH: Readonly<Record<number, Growth>> = {
	// Fill: offset, scale and type of the shadow.
	0x86: { flag: 22, mask: 2, nextMask: 2, added: `00${NO_LENGTH}${NO_LENGTH}50${ZERO(8)}${ZERO(6)}f03f` },
	// Text block: transparency of the background.
	0x87: { flag: 66, mask: 4, nextMask: 4, added: `${ZERO(6)}${UNSET}${ZERO(13)}` },
	// Characters: size of Asian and complex scripts, and the language.
	0x94: {
		flag: 30,
		mask: 4,
		nextMask: 8,
		added: `${ZERO(12)}21${ZERO(6)}f0bf30${ZERO(8)}${UNSET}${ZERO(7)}0904${ZERO(8)}`,
	},
	// Paragraph: size of the bullet and where its text starts.
	0x95: {
		flag: 68,
		mask: 4,
		nextMask: 4,
		kept: 67,
		added: `21${ZERO(6)}f0bf${NO_LENGTH}${ZERO(4)}${UNSET}${ZERO(27)}`,
	},
	// Field: calendar and the kind of its value.
	0xa1: { flag: 33, mask: 2, nextMask: 2, added: ZERO(18) },
	// Text of a shape: language and a second name.
	0xa4: { flag: 18, mask: 4, nextMask: 4, added: `0904feffffff${ZERO(6)}f03f${ZERO(8)}` },
	// Action: button face, tag and sort key.
	0xa9: { flag: 25, mask: 2, nextMask: 4, kept: 24, added: `${'feffffff'.repeat(3)}${ZERO(16)}` },
};
/** A hyperlink got a sort key, a number of a text; zero stood there. */
const HYPERLINK = 0xc4;
const SORT_KEY = 34;
const HYPERLINK_FLAG = 42;
const EMPTY_TEXT = 0xfffffffd;
/** On a page this record got one more byte in front of its last switches. */
const PAGE_CELLS = 0x92;
const PAGE_SWITCHES = 124;

function fromHex(text: string): Uint8Array {
	return Uint8Array.from(text.match(/../g) ?? [], (pair) => Number.parseInt(pair, 16));
}

/** A record of version 6 with the layout of version 11. */
export function growVsdRecord(type: number, data: Uint8Array): Uint8Array {
	if (type === PAGE_CELLS) {
		if (data.length <= PAGE_SWITCHES) return data;
		const result = new Uint8Array(data.length + 1);
		result.set(data.subarray(0, PAGE_SWITCHES));
		result.set(data.subarray(PAGE_SWITCHES), PAGE_SWITCHES + 1);
		return result;
	}
	if (type === HYPERLINK && data.length > HYPERLINK_FLAG && !new DataView(data.buffer, data.byteOffset).getUint32(SORT_KEY, true)) {
		const result = new Uint8Array(data);
		new DataView(result.buffer).setUint32(SORT_KEY, EMPTY_TEXT, true);
		return result;
	}
	const growth = GROWTH[type];
	if (!growth || data.length < growth.flag) return data;
	const { flag, mask, nextMask, kept = flag } = growth;
	const added = fromHex(growth.added);
	const head = kept + added.length;
	// A record may end in front of the mask, or hold a flag without one.
	const tail = data.subarray(flag);
	const full = tail.length >= 1 + mask;
	const result = new Uint8Array(head + tail.length + (full ? nextMask - mask : 0));
	result.set(data.subarray(0, kept));
	result.set(added, kept);
	result.set(full ? tail.subarray(0, 1 + mask) : tail, head);
	if (full) result.set(tail.subarray(1 + mask), head + 1 + nextMask);
	return result;
}
