import { odfMime } from '../../opc/odf-mime';
import { decodeXmlBytes } from '../../xml/decode';
import { xmlTagAttributes, xmlTags } from '../../xml/tags';

import { ODF } from '../../xml/odf';
export const ODF_OFFICE = ODF.office;
const ODF_TEXT = 'application/vnd.oasis.opendocument.text';
export const isOdfTextMime = (mime: string): boolean =>
	mime === ODF_TEXT || mime === `${ODF_TEXT}-template`;

export function sniffOdfText(bytes: Uint8Array): boolean {
	return isOdfTextMime(odfMime(bytes) ?? '');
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
	const root = head.slice(at);
	if (!root.startsWith('<')) return false;
	const tag = xmlTags(root).next().value;
	if (!tag || tag.local !== 'document' || !root.startsWith(`<${tag.name}`)) return false;
	const attrs = xmlTagAttributes(tag.attributes);
	const colon = tag.name.indexOf(':');
	const xmlns = colon < 0 ? 'xmlns' : `xmlns:${tag.name.slice(0, colon)}`;
	if (attrs?.get(xmlns) !== ODF_OFFICE) return false;
	for (const [name, ns] of attrs) {
		if (!name.startsWith('xmlns:') || ns !== ODF_OFFICE) continue;
		const mime = attrs.get(`${name.slice(6)}:mimetype`);
		if (mime !== undefined) return isOdfTextMime(mime);
	}
	// Some flat documents omit the MIME attribute. The importer then checks for office:text.
	return true;
}
