/**
 * The drawing group of a workbook without drawings (`OfficeArtDggContainer`, MS-ODRAW 2.2.12).
 *
 * @module legacy-excel-empty-group
 */
import { ByteWriter } from './legacy-excel-stream-model.js';

const DGG_CONTAINER = 0xf000;
const FDGG = 0xf006;
const CLUSTER = 1024;

const art = (out: ByteWriter, version: number, type: number, length: number): ByteWriter =>
	out.u16(version).u16(type).u32(length);

/** A drawing group without drawings, with Excel's default shape properties. */
export function emptyGroup(): Uint8Array {
	const out = art(new ByteWriter(), 0x0f, DGG_CONTAINER, 74);
	art(out, 0, FDGG, 16).u32(CLUSTER).u32(1).u32(0).u32(0);
	art(out, 0x33, 0xf00b, 18)
		.u16(0x00bf)
		.u32(0x00080008)
		.u16(0x0181)
		.u32(0x08000041)
		.u16(0x01c0)
		.u32(0x08000040);
	return art(out, 0x40, 0xf11e, 16)
		.u32(0x0800000d)
		.u32(0x0800000c)
		.u32(0x08000017)
		.u32(0x100000f7)
		.done();
}
