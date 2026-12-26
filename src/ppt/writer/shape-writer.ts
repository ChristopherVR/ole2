/**
 * OfficeArtSpContainer writer for a single (non-group) shape or picture,
 * the inverse of `escher/sp-container.ts`'s `parseShape`.
 *
 * @module ppt/writer/shape-writer
 */

import { OA, RT } from '../record-types.js';
import { buildChildAnchor, buildClientAnchor } from './anchor-writer.js';
import { ByteWriter, record } from './byte-writer.js';
import { buildFopt, buildMetroBlobTertiaryFopt } from './fopt-writer.js';
import { buildInteractiveInfo } from './hyperlink-writer.js';
import type { HyperlinkCollector } from './hyperlink-writer.js';
import type { MediaCollector } from './media-writer.js';
import { buildExObjRefAtom } from './ole-writer.js';
import type { OleCollector } from './ole-writer.js';
import type { ShapeIdAllocator } from './shape-id-allocator.js';
import { buildShapeFoptProps, storedPlacement } from './shape-props-writer.js';
import { buildTextAtoms } from './text-atom-writer.js';
import type { PreparedChart, PreparedMedia } from './prepared-content.js';
import type { WHyperlink, WMedia, WPicture, WRect, WShape, WShapeBase } from './write-model.js';

export const FSP_FLAG_FLIPH = 0x0040;
export const FSP_FLAG_FLIPV = 0x0080;
/**
 * [MS-ODRAW] `OfficeArtFSP.grfPersistent` bit `fOleShape`: marks a shape as
 * carrying an attached OLE object (i.e. its `OfficeArtClientData` has an
 * `ExObjRefAtom`). Confirmed required, not just informational: a from-scratch
 * OLE embed with a fully spec-correct `ExOleEmbedContainer` and `ExObjRefAtom`
 * but this flag left unset failed real PowerPoint's Office File Validation
 * outright ("Office has detected a problem with this file"), reverse-bisected
 * against a COM-authored ground-truth fixture whose own OLE shape's FSP flags
 * were `0xa10` (`fHaveSpt | fHaveAnchor | fOleShape`).
 */
const FSP_FLAG_OLE_SHAPE = 0x0010;
/**
 * [MS-ODRAW] `fChild`: the shape is a member of a group. PowerPoint writes a
 * group member with this bit set and an `OfficeArtChildAnchor` in the
 * group's child space instead of a `ClientAnchor` (COM-measured on its own
 * 97-2003 SaveAs: child FSP flags `0x0a02`). Written as a top-level shape
 * inside a group, PowerPoint rejected the whole file as corrupt.
 */
export const FSP_FLAG_CHILD = 0x0002;

/**
 * The anchor of a shape: a `ClientAnchor` (master units) at the top level, an
 * `OfficeArtChildAnchor` inside a group. Group children carry absolute EMU
 * coordinates here and every group's FSPGR child space is its own EMU
 * anchor, so the child rect needs no remapping.
 */
export function buildShapeAnchor(rect: WRect, inGroup: boolean): Uint8Array {
	return inGroup ? buildChildAnchor(rect) : buildClientAnchor(rect);
}

const PLACEHOLDER_ID: Record<NonNullable<WShape['placeholderType']>, number> = {
	title: 13,
	body: 14,
	ctrTitle: 15,
	subTitle: 16,
};

/**
 * Build an `OfficeArtFSP` atom: `spid` (this shape's unique id, see
 * `shape-id-allocator.ts`) followed by `grfPersistent` flags. Every shape in
 * a document needs a distinct, non-zero `spid` inside its drawing's shape-id
 * budget; writing `spid = 0` (this writer's earlier behaviour) failed real
 * PowerPoint's Office File Validation outright.
 */
function buildFsp(spid: number, spt: number, flags: number): Uint8Array {
	const data = new ByteWriter().u32(spid).u32(flags).toBytes();
	return record(OA.FSP, data, spt, false, 2);
}

/**
 * Build an `OfficeArtClientData` record for a shape carrying a placeholder
 * id and/or a click-action hyperlink. `MouseClickInteractiveInfoContainer`
 * is a documented direct child of `OfficeArtClientData` (see
 * `hyperlink-writer.ts`'s doc comment for the ground truth this is built
 * against), alongside the pre-existing `OEPlaceholderAtom`.
 */
export function buildClientData(
	placeholderId: number | undefined,
	hyperlink: WHyperlink | undefined,
	hyperlinks: HyperlinkCollector,
	exObjId?: number,
	position = -1,
	/** Play the sound or movie of the shape when it is clicked. */
	plays = false,
): Uint8Array {
	const w = new ByteWriter();
	if (placeholderId !== undefined) {
		// [MS-PPT] PlaceholderAtom (OEPlaceholderAtom): position (i32), placementId (u8),
		// size (u8), unused (u16). A slide's own placeholders write position -1
		// (COM-measured on PowerPoint's 97-2003 SaveAs: `ffffffff 0d 00 0000` for
		// a title). This writer used to emit a 4-byte atom with the id in its
		// second byte, which PowerPoint rejected outright ("Office has detected a
		// problem with this file") for any deck with a title/body placeholder.
		const placeholderData = new ByteWriter()
			.i32(position) // -1: none (a slide placeholder)
			.u8(placeholderId) // placementId (PlaceholderEnum)
			.u8(0) // size: full
			.u16(0) // unused
			.toBytes();
		w.bytes(record(RT.OEPlaceholderAtom, placeholderData, 0, false, 0));
	}
	if (hyperlink) {
		w.bytes(buildInteractiveInfo(hyperlink, hyperlinks));
	}
	if (exObjId !== undefined) {
		w.bytes(buildExObjRefAtom(exObjId));
	}
	if (plays && !hyperlink) {
		// InteractiveInfoAtom: no link, action 6 (media), as PowerPoint 16 writes it.
		const action = Uint8Array.of(0, 0, 0, 0, 0, 0, 0, 0, 6, 0, 0, 0, 0xff, 0, 0, 0);
		w.bytes(record(RT.InteractiveInfo, record(RT.InteractiveInfoAtom, action, 0, false, 0), 0, true));
	}
	return record(OA.ClientData, w.toBytes(), 0, true);
}

function buildClientTextbox(textAtoms: Uint8Array): Uint8Array {
	return record(OA.ClientTextbox, textAtoms, 0, true);
}

/** Build a framed OfficeArtSpContainer for a plain shape (autoshape / text box / connector). */
export function buildShapeContainer(
	shape: WShape,
	fonts: string[],
	allocator: ShapeIdAllocator,
	hyperlinks: HyperlinkCollector,
	inGroup = false,
	/** Placeholder of a notes page, which the write model has no name for. */
	placeholder?: { id: number; position: number },
): Uint8Array {
	let flags = inGroup ? FSP_FLAG_CHILD : 0;
	if (shape.flipH) {
		flags |= FSP_FLAG_FLIPH;
	}
	if (shape.flipV) {
		flags |= FSP_FLAG_FLIPV;
	}

	const props = buildShapeFoptProps({
		fill: shape.fill,
		line: shape.line,
		name: shape.name,
		rotationDeg: storedPlacement(shape).rotationDeg,
	});

	const parts: Uint8Array[] = [
		buildFsp(allocator.next(), shape.spt, flags),
		buildFopt(props.simple, props.complex),
	];
	if (shape.metroBlob) {
		parts.push(buildMetroBlobTertiaryFopt(shape.metroBlob));
	}
	parts.push(buildShapeAnchor(storedPlacement(shape).anchor, inGroup));

	if (placeholder || shape.placeholderType || shape.hyperlink) {
		const placeholderId =
			placeholder?.id ?? (shape.placeholderType ? PLACEHOLDER_ID[shape.placeholderType] : undefined);
		parts.push(
			buildClientData(placeholderId, shape.hyperlink, hyperlinks, undefined, placeholder?.position),
		);
	}
	if (shape.text && shape.text.paragraphs.some((p) => p.runs.some((r) => r.text.length > 0))) {
		parts.push(buildClientTextbox(buildTextAtoms(shape.text, fonts, hyperlinks)));
	}

	const data = new ByteWriter();
	for (const part of parts) {
		data.bytes(part);
	}
	return record(OA.SpContainer, data.toBytes(), 0, true);
}

/** Build a framed OfficeArtSpContainer for a picture shape. */
export function buildPictureContainer(
	picture: WPicture,
	allocator: ShapeIdAllocator,
	hyperlinks: HyperlinkCollector,
	oleEmbeds: OleCollector,
	inGroup = false,
): Uint8Array {
	return pictureFrame(picture, picture.pictureIndex, {
		allocator,
		inGroup,
		ole: picture.ole !== undefined,
		clientData: () => {
			const exObjId = picture.ole ? oleEmbeds.register(picture.ole) : undefined;
			return picture.hyperlink || exObjId !== undefined
				? buildClientData(undefined, picture.hyperlink, hyperlinks, exObjId)
				: undefined;
		},
	});
}

/** Build a chart: the picture of an embedded Excel chart, with its OOXML copy when the deck has one. */
export function buildChartContainer(
	chart: PreparedChart,
	allocator: ShapeIdAllocator,
	hyperlinks: HyperlinkCollector,
	oleEmbeds: OleCollector,
	inGroup = false,
): Uint8Array {
	return pictureFrame(chart, chart.pictureIndex, {
		allocator,
		inGroup,
		ole: true,
		clientData: () => buildClientData(undefined, chart.hyperlink, hyperlinks, oleEmbeds.registerChart(chart.object)),
	});
}

/** Build a movie or sound that stays outside the file, behind its poster picture. */
export function buildLinkedMediaContainer(
	media: PreparedMedia,
	allocator: ShapeIdAllocator,
	hyperlinks: HyperlinkCollector,
	mediaEmbeds: MediaCollector,
	inGroup = false,
): Uint8Array {
	return pictureFrame(media, media.pictureIndex, {
		allocator,
		inGroup,
		ole: false,
		clientData: () =>
			buildClientData(undefined, media.hyperlink, hyperlinks, mediaEmbeds.registerLink(media.path, media.media === 'movie'), undefined, true),
	});
}

function pictureFrame(
	shape: WShapeBase,
	pictureIndex: number,
	options: { allocator: ShapeIdAllocator; inGroup: boolean; ole: boolean; clientData: () => Uint8Array | undefined },
): Uint8Array {
	const { allocator, inGroup, ole } = options;
	const flags =
		(inGroup ? FSP_FLAG_CHILD : 0) | (shape.flipH ? FSP_FLAG_FLIPH : 0) | (shape.flipV ? FSP_FLAG_FLIPV : 0) | (ole ? FSP_FLAG_OLE_SHAPE : 0);
	// Pictures use MSOSPT "Picture Frame" (75) so PowerPoint treats FOPT's
	// pib as a picture reference rather than an autoshape fill blip.
	const props = buildShapeFoptProps({
		name: shape.name,
		rotationDeg: storedPlacement(shape).rotationDeg,
		pib: pictureIndex + 1,
	});
	const w = new ByteWriter()
		.bytes(buildFsp(allocator.next(), 75, flags))
		.bytes(buildFopt(props.simple, props.complex));
	if (shape.metroBlob) {
		// PowerPoint's own record order: FSP, FOPT, TertiaryFOPT, ClientAnchor.
		w.bytes(buildMetroBlobTertiaryFopt(shape.metroBlob));
	}
	w.bytes(buildShapeAnchor(storedPlacement(shape).anchor, inGroup));
	const clientData = options.clientData();
	if (clientData) {
		w.bytes(clientData);
	}
	return record(OA.SpContainer, w.toBytes(), 0, true);
}

/**
 * Build a framed OfficeArtSpContainer for an embedded-audio shape. MSOSPT
 * 75 ("Picture Frame") is the same shape type real PowerPoint gives an
 * inserted audio object's shape (confirmed against the ground-truth
 * fixture), even with no `pib` picture property: a shape without `pictureIndex`
 * carries no blip, only the `ExObjRefAtom` linking it to its `ExMediaAtom`
 * (see `media-writer.ts`).
 */
export function buildMediaShapeContainer(
	media: WMedia,
	allocator: ShapeIdAllocator,
	hyperlinks: HyperlinkCollector,
	mediaEmbeds: MediaCollector,
	inGroup = false,
): Uint8Array {
	let flags = inGroup ? FSP_FLAG_CHILD : 0;
	if (media.flipH) {
		flags |= FSP_FLAG_FLIPH;
	}
	if (media.flipV) {
		flags |= FSP_FLAG_FLIPV;
	}
	const props = buildShapeFoptProps({
		name: media.name,
		rotationDeg: storedPlacement(media).rotationDeg,
		pib: media.pictureIndex === undefined ? undefined : media.pictureIndex + 1,
	});
	const exObjId = mediaEmbeds.registerAudio(media.wavBytes, media.soundName);
	const w = new ByteWriter()
		.bytes(buildFsp(allocator.next(), 75, flags))
		.bytes(buildFopt(props.simple, props.complex))
		.bytes(buildShapeAnchor(storedPlacement(media).anchor, inGroup))
		.bytes(buildClientData(undefined, media.hyperlink, hyperlinks, exObjId));
	return record(OA.SpContainer, w.toBytes(), 0, true);
}
