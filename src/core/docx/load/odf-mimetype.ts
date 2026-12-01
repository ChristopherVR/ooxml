import { decodeXmlBytes } from '../../xml/decode';

export const ODF_OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
const ODF_TEXT = 'application/vnd.oasis.opendocument.text';
export const isOdfTextMime = (mime: string): boolean =>
	mime === ODF_TEXT || mime === `${ODF_TEXT}-template`;

/** ODF puts the uncompressed mimetype first, with no local extra field (ODF 1.3 Part 2 §3.3). */
export function sniffOdfText(bytes: Uint8Array): boolean {
	if (bytes.length < 38) return false;
	const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const length = header.getUint32(18, true);
	const extra = header.getUint16(28, true);
	const start = 38 + extra;
	if (
		header.getUint16(8, true) !== 0 ||
		header.getUint16(26, true) !== 8 ||
		length > 64 ||
		start + length > bytes.length ||
		String.fromCharCode(...bytes.subarray(30, 38)) !== 'mimetype'
	)
		return false;
	return isOdfTextMime(String.fromCharCode(...bytes.subarray(start, start + length)));
}

/** A flat ODF root is available without parsing the body or any inline binary data. */
export function sniffFlatOdfText(bytes: Uint8Array): boolean {
	const head = decodeXmlBytes(bytes.subarray(0, 64 * 1024), { fatal: false });
	let at = 0;
	for (;;) {
		while (/\s/u.test(head[at] ?? '')) at++;
		const closing = head.startsWith('<?', at) ? '?>' : head.startsWith('<!--', at) ? '-->' : '';
		if (!closing) break;
		const end = head.indexOf(closing, at + (closing === '?>' ? 2 : 4));
		if (end < 0) return false;
		at = end + closing.length;
	}
	const root = /<((?:[\w.-]+:)?document)(?=\s)((?:"[^"]*"|'[^']*'|[^"'<>])*)>/uy;
	root.lastIndex = at;
	const match = root.exec(head);
	if (!match) return false;
	const prefix = match[1]!.slice(0, -'document'.length);
	const attrs = new Map(
		Array.from(
			match[2]!.matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/gu),
			([, key, double, single]) => [key!, double ?? single!],
		),
	);
	if (attrs.get(prefix ? `xmlns:${prefix.slice(0, -1)}` : 'xmlns') !== ODF_OFFICE) return false;
	for (const [name, ns] of attrs) {
		if (!name.startsWith('xmlns:') || ns !== ODF_OFFICE) continue;
		const mime = attrs.get(`${name.slice(6)}:mimetype`);
		if (mime !== undefined) return isOdfTextMime(mime);
	}
	// Some flat documents omit the MIME attribute. The importer then checks for office:text.
	return true;
}
