// The markup of a part that is going to be searched: in another encoding it would say something else to
// the program that opens it than to the search.
import { decodeXmlBytesStrict } from '../../xml/decode-strict';
import { xmlEncodingOf } from '../../xml/decode';

/** Characters of an XML declaration; one that is longer is not read. */
const MAX_DECLARATION = 1024;
const ENCODING = /\bencoding\s*=\s*["']([^"']*)/giu;

/** Whether `text` says that it is in another encoding than UTF-8, or could say so. */
function declaresOther(text: string): boolean {
	if (!/^\uFEFF?<\?xml/u.test(text)) return false;
	const end = text.indexOf('?>');
	if (end < 0 || end > MAX_DECLARATION) return true;
	return [...text.slice(0, end).matchAll(ENCODING)].some(([, name]) => !/^utf-?8$/iu.test(name!));
}

/** The text of `bytes` when they are markup in UTF-8; `undefined` for another encoding. */
export function utf8Markup(bytes: Uint8Array): string | undefined {
	if (xmlEncodingOf(bytes) !== 'utf-8') return undefined;
	try {
		const text = decodeXmlBytesStrict(bytes);
		// UTF-16 that starts with a space looks like UTF-8.
		return declaresOther(text) || text.includes('\0') ? undefined : text;
	} catch {
		return undefined;
	}
}

/** Whether `bytes`, whatever the name of their part, can be markup. */
export const isMarkup = (bytes: Uint8Array): boolean =>
	xmlEncodingOf(bytes) !== 'utf-8' ||
	// Past spaces and the byte order mark it starts with `<`.
	bytes.find((byte) => byte > 32 && byte !== 0xef && byte !== 0xbb && byte !== 0xbf) === 60;
