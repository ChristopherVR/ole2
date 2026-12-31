# Writes word-sort-scripts.json: random strings of alphabets and scripts of India in the order of Windows (LCMapStringEx,
# invariant locale, NORM_IGNORECASE), each with its place; equal strings share one. Only asks Windows, changes nothing.
import ctypes, json, os, random, unicodedata
k = ctypes.windll.kernel32
def key(s, flags=0x400 | 1, loc=''):
	size = len(s.encode('utf-16-le')) // 2
	n = k.LCMapStringEx(loc, flags, s, size, None, 0, None, None, 0)
	b = ctypes.create_string_buffer(n); k.LCMapStringEx(loc, flags, s, size, b, n, None, None, 0); return b.raw[:n]
random.seed(12)
block = lambda first, last: [chr(c) for c in range(first, last) if unicodedata.category(chr(c)) in ('Lo', 'Mc', 'Mn') and 0x32 <= key(chr(c))[0] <= 0x39 and key(chr(c))[2:] == b'\1\1\1\1\0']
pools = [
	'абвгґҕдђеәєжҗзѕиіјкқлљмнңҥһњоөпрстћуүұфхҳцчџшщъыьэюяғҙҫйёїўѓќ-', 'աբգդեևզէըթժիլխծկհձղճմյնշոչպջռսվտրցւփքօֆ-', 'აბგდევზჱთიკლმნჲოპჟრსტუჳფქღყშჩცძწჭხჴჯჰჵ',
	"אבגדהוזחטיכךלםמןנסעףפץצקרשת'", 'ءاأإآبةتثجحخدذرزسشصضطظعغفقكلمنهوؤىيئ-', 'aâấầăắặẵeêếệoơớợôốuưứựửĩịỳỹdəøłđħ', '~¡¦‚„′‹›¥₩₪₹∂∆∏∑√∫≈≤≥→←¬®µ♠♣♥♦✓†‡№™an5',
	[chr(c) for c in range(0xe01, 0xe3a)] + [chr(c) for c in range(0xe40, 0xe45)], *(block(a, a + 0x80) for a in (0x900, 0x980, 0xa00, 0xa80, 0xb80, 0xc00, 0xc80)),
]
def word():
	pool = random.choice(pools)
	out = ''.join(random.choice(pool if random.random() < .9 else random.choice(pools)) for _ in range(random.randint(1, 5)))
	# Tone marks of Thai stand after a letter.
	return ''.join(c + (random.choice('่้๊๋็์') if 'ก' <= c <= 'ฮ' and random.random() < .3 else '') for c in out)
words = sorted({word() for _ in range(700)}, key=key)
places = [0]
for a, b in zip(words, words[1:]):
	places.append(places[-1] + (key(a) != key(b)))
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'word-sort-scripts.json'), 'w', encoding='utf8', newline='\n') as f:
	json.dump([list(x) for x in zip(words, places)], f, ensure_ascii=False)
