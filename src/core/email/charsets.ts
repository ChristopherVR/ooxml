// Text decoding for mail: MIME charset labels (RFC 2045 / 2047) and Windows code pages
// (`PidTagInternetCodepage` and friends in .msg), through the platform's TextDecoder.

const CODE_PAGES: Readonly<Record<number, string>> = {
	437: 'ibm437',
	850: 'ibm850',
	866: 'ibm866',
	874: 'windows-874',
	932: 'shift_jis',
	936: 'gbk',
	949: 'euc-kr',
	950: 'big5',
	1200: 'utf-16le',
	1201: 'utf-16be',
	10000: 'macintosh',
	20127: 'us-ascii',
	20866: 'koi8-r',
	21866: 'koi8-u',
	50220: 'iso-2022-jp',
	50221: 'iso-2022-jp',
	50222: 'iso-2022-jp',
	51932: 'euc-jp',
	51949: 'euc-kr',
	52936: 'gbk',
	54936: 'gb18030',
	65001: 'utf-8',
};

/** The TextDecoder label of a Windows code page, or undefined for one it cannot name. */
export function codePageLabel(page: number): string | undefined {
	if (!Number.isInteger(page) || page <= 0) return undefined;
	if (Object.hasOwn(CODE_PAGES, page)) return CODE_PAGES[page];
	if (page >= 1250 && page <= 1258) return `windows-${page}`;
	if (page >= 28591 && page <= 28606) return `iso-8859-${page - 28590}`;
	return undefined;
}

const decoders = new Map<string, TextDecoder | null>();

function decoderFor(label: string): TextDecoder | undefined {
	const key = label.trim().toLowerCase();
	let decoder = decoders.get(key);
	if (decoder === undefined) {
		try {
			decoder = new TextDecoder(key === 'utf8' ? 'utf-8' : key);
		} catch {
			decoder = null;
		}
		if (decoders.size < 64) decoders.set(key, decoder);
	}
	return decoder ?? undefined;
}

/**
 * Decode `bytes` in `charset` (a MIME label). An unknown or missing label falls back to UTF-8 when
 * the bytes are valid UTF-8 and to Windows-1252 otherwise, and `warn` is told about the unknown one.
 */
export function decodeText(
	bytes: Uint8Array,
	charset: string | undefined,
	warn?: (message: string) => void,
): string {
	const label = charset?.trim();
	if (label) {
		const decoder = decoderFor(label);
		if (decoder) return decoder.decode(bytes);
		warn?.(`Unknown character set "${label.slice(0, 40)}"; the text may be garbled.`);
	}
	try {
		return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
	} catch {
		return new TextDecoder('windows-1252').decode(bytes);
	}
}

/** Bytes of a string whose characters are all below 256 (a binary string). */
export function binaryBytes(text: string): Uint8Array {
	const bytes = new Uint8Array(text.length);
	for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i) & 0xff;
	return bytes;
}

/** A binary string of `bytes`: each byte one character, for byte-oriented parsing. */
export function latin1(bytes: Uint8Array): string {
	const chunks: string[] = [];
	for (let i = 0; i < bytes.length; i += 8192)
		chunks.push(String.fromCharCode(...bytes.subarray(i, i + 8192)));
	return chunks.join('');
}
