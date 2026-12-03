import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-parser-read.js';
import { Ole2ParseError } from '../src/ole2-parser-types.js';

/** A v3 compound file whose `n` storages nest in one chain below the root. */
function deepCfb(n: number): Uint8Array {
  // v3 CFB: header + FAT sectors + directory sectors. n entries after the root, nested chain.
  const total = n + 1; const dirSectors = Math.ceil(total / 4);
  let fatSectors = 1; while (fatSectors * 128 < dirSectors + fatSectors) fatSectors++;
  const sectors = fatSectors + dirSectors;
  const b = new Uint8Array(512 * (1 + sectors)); const v = new DataView(b.buffer);
  b.set([0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1]);
  v.setUint16(0x18,0x3e,true); v.setUint16(0x1a,3,true); v.setUint16(0x1c,0xfffe,true); v.setUint16(0x1e,9,true); v.setUint16(0x20,6,true);
  v.setUint32(0x2c,fatSectors,true); v.setUint32(0x30,fatSectors,true); v.setUint32(0x38,4096,true);
  v.setUint32(0x3c,0xfffffffe,true); v.setUint32(0x44,0xfffffffe,true);
  for (let i=0;i<109;i++) v.setUint32(0x4c+i*4, i<fatSectors?i:0xffffffff,true);
  const fat = (s:number)=>512*(1+s);
  for (let s=0;s<sectors;s++){ const fi=Math.floor(s/128); v.setUint32(fat(fi)+(s%128)*4, s<fatSectors?0xfffffffd: (s===sectors-1?0xfffffffe:s+1),true); }
  // unused FAT slots free
  for (let fi=0;fi<fatSectors;fi++) for (let k=0;k<128;k++){ const s=fi*128+k; if (s>=sectors) v.setUint32(fat(fi)+k*4,0xffffffff,true); }
  const dir = fat(fatSectors);
  const name=(i:number,s:string)=>{ for(let k=0;k<s.length;k++) v.setUint16(dir+i*128+k*2,s.charCodeAt(k),true); v.setUint16(dir+i*128+64,(s.length+1)*2,true); };
  for (let i=0;i<dirSectors*4;i++){ const o=dir+i*128; v.setUint32(o+68,0xffffffff,true); v.setUint32(o+72,0xffffffff,true); v.setUint32(o+76,0xffffffff,true); }
  name(0,'Root Entry'); b[dir+66]=5; b[dir+67]=1; v.setUint32(dir+76, n>0?1:0xffffffff,true); v.setUint32(dir+116,0xfffffffe,true);
  for (let i=1;i<=n;i++){ const o=dir+i*128; name(i,'s'+i); b[o+66]=1; b[o+67]=1; v.setUint32(o+76, i<n?i+1:0xffffffff,true); }
  return b;
}

describe('CFB directory depth (quadratic path memory)', () => {
	it('rejects a 16,000-level storage chain from a 2 MB file', () => {
		// Unfixed, every entry copies its parent path: ~650 MB and growing as n squared.
		expect(() => parseOle2(deepCfb(16_000))).toThrow(Ole2ParseError);
	});

	it('still reads a deeply but plausibly nested tree', () => {
		const file = parseOle2(deepCfb(100));
		expect(file.entries).toHaveLength(101);
		expect(file.entries.at(-1)?.path).toHaveLength(100);
	});
});
