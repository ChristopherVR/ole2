/**
 * The name of the root entry of a container. Some programs that write DOC
 * files put a path there, with no zero at its end. Word opens these files, but
 * the container reader takes such an entry for damage, and keeps doing so:
 * only the DOC code asks for the file with the name every container has
 * ([MS-CFB] 2.6.2).
 *
 * @module doc-root-name
 */
const ROOT = 'Root Entry';
const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENTRY_SIZE = 128;

/** The file as it is, or a copy with a valid name in the root entry when only the name is wrong. */
export function withRootName(bytes: Uint8Array): Uint8Array {
	if (bytes.length < 1024 || SIGNATURE.some((v, i) => bytes[i] !== v)) return bytes;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const size = view.getUint16(0x1a, true) === 4 ? 4096 : 512;
	const at = (view.getUint32(0x30, true) + 1) * size;
	if (at + ENTRY_SIZE > bytes.length || bytes[at + 66] !== 5) return bytes;
	const length = view.getUint16(at + 64, true);
	if (length >= 2 && length <= 64 && length % 2 === 0 && view.getUint16(at + length - 2, true) === 0) return bytes;
	const out = new Uint8Array(bytes);
	out.fill(0, at, at + 64);
	for (let i = 0; i < ROOT.length; i++) out[at + i * 2] = ROOT.charCodeAt(i);
	out.set([(ROOT.length + 1) * 2, 0], at + 64);
	return out;
}
