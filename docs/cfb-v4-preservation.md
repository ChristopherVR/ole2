# CFB preservation scope

`resizeCompoundFileStream` resizes any stream of a canonical container, v3
(512-byte sectors) or v4 (4096-byte sectors). It edits in place: growing,
shrinking, emptying, and moving a stream between the mini stream and regular
sectors all follow the same contract. Nested storage paths, duplicate leaf names
in different storages and directory entries in later sectors are supported.

Replacement sectors are appended and the old allocation is released. Old
physical payload bytes are retained. Existing header padding, directory tree
pointers, CLSIDs, state bits, timestamps, unknown streams and slack remain byte
identical except the target and root start/length, affected FAT/MiniFAT links
and header allocation fields. A mini-stream resize appends a new copy of the
root mini stream and MiniFAT; existing mini-sector numbers do not change. The
file never shrinks: use `CfbDocument.compact()` or
`buildCompoundFile(listCompoundFile(bytes).nodes, ...)` to compact it, which drops padding and slack.
With the option `clearReleased` the released sectors are overwritten with zeros;
see [In-place edits](./cfb-compatibility.md#in-place-edits-and-released-bytes).

With the option `reuseReleased` the stream is written over its old content and
into free sectors, and the file grows only for what does not fit there. Repeated
edits then do not add a copy of the stream each time. What free sectors held is
lost. `VsdDocument`, `XlsDocument` and `DocDocument` save their edits like this.

When the FAT outgrows the sectors listed for it, new FAT sectors are appended.
The first 109 are listed in the header and later ones in external DIFAT sectors,
using free slots of the last existing DIFAT sector before adding another.

Same-length edits use the existing allocation-alias and encryption validator.
No input buffer is mutated; failure returns the original reference and reason.
Allocations that overlap another stream or metadata, directory ownership cycles,
unlisted or unmarked DIFAT sectors and inconsistent v4 directory counts fail.
This is container support: format callers must update their internal offsets
and lengths, and it does not establish native Office document fidelity.

## Large files and 64-bit sizes

- V4 stream sizes are read and written as 64-bit values. A size larger than the
  file is refused, never truncated. A stream must still fit in one `Uint8Array`,
  because the package works on whole files in memory.
- V3 sizes use the low 32 bits. [MS-CFB] recommends ignoring the high 32 bits,
  which old writers left uninitialized. Those bits no longer block edits; an
  edited stream gets a zero high part and other entries keep their bytes.
- A resize that would take a v3 file to 2 GiB returns `allocation-limit`. A v4
  file may pass 2 GiB; the range lock sector is then reserved as the
  specification requires. `buildCompoundFile` refuses v3 output above 2 GiB, and
  `buildCompoundFileParts` writes larger v4 files in parts.

`test/fixtures/v4-cfb.ts` generates neutral repository-owned fixtures from code,
with valid red-black storage trees and no Office application payloads. Tests
cover sector and mini-sector boundaries, later directory sectors, FAT growth at
the 1024-entry capacity, v3 growth into one and two DIFAT sectors, edits in a v4
container that already has a DIFAT sector, and malformed or refused layouts.
`test/helpers/cfb-audit.ts` checks every sector's owner and mark independently
of the reader. V4 growth into a first DIFAT sector (460 MiB), growth past the
range lock (2.1 GiB) and reading a stream above 4 GiB were checked with a manual
run, because they are too large for the test suite. Native Office validation is
not claimed for these synthetic container tests.

Reference: [MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/53989ce4-7b05-4f8d-829b-d08d6148375b),
sections 2.2 (header), 2.3 (FAT), 2.5 (DIFAT) and 2.6 (directory).

## Structural class operations

`CfbDocument` and `CfbStorage` now support create, recursive delete, rename and
move on canonical v4 inputs by rebuilding v4 allocation. This is a different
preservation contract from the in-place resizing described above: reachable
stream bytes, hierarchy and supported directory metadata are retained, while
physical sectors, padding and slack are rebuilt. The output keeps 4096-byte
sectors, correct directory-sector counts and zero header padding. Mini streams
and empty storages/streams participate in structural edits. Replacing
`stream.bytes` on an existing stream uses the in-place contract above.

`test/cfb-storage-v4.test.ts` covers independently generated v4 inputs,
directory growth/shrink across 32-entry boundaries, multiple FAT/mini-FAT
sectors, live handles, exact timestamps and metadata, and atomic malformed-count
refusals. Existing DOC/PPT/XLS fixtures are also rewrapped into v4 containers
and compared before/after structural edits for parsed content and original
stream bytes. These rewrapped files are codec compatibility tests, not files
generated or validated by native Office. DOC/PPT/XLS semantic editing remains
the primary format-parity priority.
