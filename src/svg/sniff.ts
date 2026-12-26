/**
 * Recognises SVG files and reads their text.
 *
 * @module svg/sniff
 */

export function svgText(bytes: Uint8Array): string {
	const name = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : /^<\?xml[^>]*encoding\s*=\s*["']([\w.:-]+)["']/.exec(String.fromCharCode(...bytes.subarray(0, 200)))?.[1] ?? 'utf-8';
	try {
		return new TextDecoder(name).decode(bytes);
	} catch {
		return new TextDecoder().decode(bytes);
	}
}

/** Whether a file is an SVG document, from how it starts. */
export function isSvg(bytes: Uint8Array): boolean {
	const lead = bytes[0] === 0xef ? 3 : 0;
	// UTF-16 has its mark; everything else starts with '<', after spaces at most.
	if (!(bytes[0] === 0xff && bytes[1] === 0xfe) && !(bytes[0] === 0xfe && bytes[1] === 0xff) && !/^\s*</.test(String.fromCharCode(...bytes.subarray(lead, lead + 100)))) return false;
	let text = svgText(bytes.subarray(0, 65536)).replace(/^\ufeff/, '').trimStart();
	for (;;) {
		const end = text.startsWith('<?') ? text.indexOf('?>') + 2 : text.startsWith('<!--') ? text.indexOf('-->') + 3 : /^<!DOCTYPE/i.test(text) ? (/^<!DOCTYPE(?:[^>["']|"[^"]*"|'[^']*'|\[(?:[^\]"']|"[^"]*"|'[^']*')*\])*>/i.exec(text)?.[0].length ?? 0) : 0;
		if (end < 5) return /^<(?:[\w.-]+:)?svg[\s/>]/.test(text);
		text = text.slice(end).trimStart();
	}
}
