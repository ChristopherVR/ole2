# Writes word-sort.json: random East Asian and mixed strings in the order of Windows (LCMapStringEx, invariant locale,
# NORM_IGNORECASE), each with its place; equal strings share one. Only asks Windows, changes nothing.
import ctypes, json, os, random
k=ctypes.windll.kernel32
def key(s,flags=0x400|1,loc=''):
    n=k.LCMapStringEx(loc,flags,s,len(s.encode('utf-16-le'))//2,None,0,None,None,0)
    b=ctypes.create_string_buffer(n); k.LCMapStringEx(loc,flags,s,len(s.encode('utf-16-le'))//2,b,n,None,None,0); return b.raw[:n]
random.seed(11)
n = 700
H=[chr(c) for c in range(0x3041,0x3097)]; K=[chr(c) for c in range(0x30a1,0x30f7)]; HK=[chr(c) for c in range(0xff66,0xff70)]+[chr(c) for c in range(0xff71,0xff9e)]
P=list('　、。〈〉《》「」『』【】〔〕〖〗・〒☆★×÷'); F=[chr(c) for c in range(0xff01,0xff5f) if chr(c) not in '＇－￣＾｀']; L=list('abcdefgxyzÅéüñ0123 .,-\'(αбß')
han=lambda: chr(random.randrange(0x4e00,0x9fa6)); hg=lambda: chr(random.randrange(0xac00,0xd7a4)); xa=lambda: chr(random.randrange(0x3400,0x4db6))
def s():
    m=random.random(); out=[]
    small=random.random()<.5
    for _ in range(random.randint(1,5)):
        r=random.random()
        if m<.45: # japanese
            pool=(H[:12],K[:12],HK[:14]) if small else (H,K,HK)
            c=random.choice(random.choice(pool)) if r<.75 else ('ー' if out and (out[-1] in H+K or out[-1]=='ー') and not (len(out)==1 and out[-1]=='ー') else han()) if r<.88 else random.choice(P+F)
        elif m<.65: c=han() if r<.7 else xa() if r<.75 else random.choice(L)
        elif m<.85: c=hg() if r<.8 else random.choice(L+P)
        else: c=random.choice(L+F+P)
        out.append(c)
    return ''.join(out)
words = sorted({s() for _ in range(n)}, key=key)
places = [0]
for a, b in zip(words, words[1:]):
	places.append(places[-1] + (key(a) != key(b)))
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'word-sort.json'), 'w', encoding='utf8', newline='\n') as f:
	json.dump([list(x) for x in zip(words, places)], f, ensure_ascii=False)
