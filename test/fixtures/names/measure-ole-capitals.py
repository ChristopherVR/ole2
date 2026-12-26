"""Letters that OLE in Windows takes for the same in names of a compound file.

Makes a stream for each UTF-16 code unit that JavaScript or Windows gives a capital, and
asks OLE for that stream by the capital. Then a second stream with a name between the two
shows by which of them OLE sorts, which is the small letter for a few. The result has
pairs of a letter and the one it is sorted as. Needs Windows, Node.js and pywin32.
Usage: python measure-ole-capitals.py ole-capitals.json
"""
import ctypes
import json
import os
import struct
import subprocess
import sys
import tempfile

import pythoncom
from win32com import storagecon as sc

SCRIPT = """const rows = [];
for (let c = 1; c < 0x10000; c++) {
  if (c >= 0xd800 && c < 0xe000) continue;
  const s = String.fromCharCode(c), u = s.toUpperCase();
  if (u !== s) rows.push([c, [...Array(u.length)].map((_, i) => u.charCodeAt(i))]);
}
console.log(JSON.stringify(rows));"""

upcase = ctypes.windll.ntdll.RtlUpcaseUnicodeChar
upcase.argtypes, upcase.restype = [ctypes.c_wchar], ctypes.c_wchar
candidates = {}
for unit, capital in json.loads(subprocess.check_output(["node", "-e", SCRIPT])):
    # Greek letters with iota have a capital of one letter 8 or 9 places on.
    candidates[unit] = set(capital) if len(capital) == 1 else {unit + 8, unit + 9}
for unit in range(1, 0x10000):
    if not 0xD800 <= unit < 0xE000 and ord(upcase(chr(unit))) != unit:
        candidates.setdefault(unit, set()).add(ord(upcase(chr(unit))))

OPEN = sc.STGM_READWRITE | sc.STGM_SHARE_EXCLUSIVE
CREATE = OPEN | sc.STGM_CREATE
path = os.path.join(tempfile.mkdtemp(), "names.ole")
root = pythoncom.StgCreateDocfile(path, CREATE | sc.STGM_DELETEONRELEASE, 0)
found = []
for unit, capitals in sorted(candidates.items()):
    storage = root.CreateStorage("n%d" % unit, CREATE, 0, 0)
    stream = storage.CreateStream(chr(unit), CREATE, 0, 0)
    stream = None
    for capital in capitals:
        try:
            stream = storage.OpenStream(chr(capital), None, OPEN, 0)
        except pythoncom.com_error:
            continue
        stream = None
        found.append([unit, capital])

# The storage with the pair and a letter between them: the tree in the file has the order.
paired = {unit for pair in found for unit in pair} | set(candidates)
between = []
for unit, capital in found:
    low, high = sorted((unit, capital))
    middle = next((c for c in range(low + 1, high) if c not in paired and not 0xD800 <= c < 0xE000 and chr(c) not in "\\/:!"), None)
    between.append(middle)
root = None
path = os.path.join(tempfile.mkdtemp(), "order.ole")
root = pythoncom.StgCreateDocfile(path, CREATE, 0)
for (unit, _), middle in zip(found, between):
    if middle is not None:
        storage = root.CreateStorage("n%d" % unit, CREATE, 0, 0)
        for name in (unit, middle):
            stream = storage.CreateStream(chr(name), CREATE, 0, 0)
            stream = None
        storage = None
root.Commit(0)
root = None

data = open(path, "rb").read()
u16, u32 = (lambda at: struct.unpack_from("<H", data, at)[0]), (lambda at: struct.unpack_from("<I", data, at)[0])
size = 1 << u16(30)
fat = [u32((u32(76 + i * 4) + 1) * size + k * 4) for i in range(109) if u32(76 + i * 4) < 0xFFFFFFFA for k in range(size // 4)]
entries, sector = [], u32(48)
while sector < 0xFFFFFFFA:
    entries += [(sector + 1) * size + k for k in range(0, size, 128)]
    sector = fat[sector]
NONE = 0xFFFFFFFF


def order(entry):
    if entry == NONE:
        return []
    at = entries[entry]
    return order(u32(at + 68)) + [data[at : at + u16(at + 64) - 2].decode("utf-16-le")] + order(u32(at + 72))


children = {}
for at in entries:
    if data[at + 66] == 1:
        children[data[at : at + u16(at + 64) - 2].decode("utf-16-le")] = order(u32(at + 76))
result = []
for (unit, capital), middle in zip(found, between):
    after = middle is not None and children["n%d" % unit][0] == chr(middle)
    by_small = middle is not None and after != (capital > unit)
    result.append([capital, unit] if by_small else [unit, capital])
os.remove(path)
with open(sys.argv[1], "w", newline="\n") as out:
    json.dump(sorted(result), out, separators=(",", ":"))
print(len(result), "letters,", sum(unit not in candidates or [unit, capital] not in found for unit, capital in result), "sorted as the small one")
