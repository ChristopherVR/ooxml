import type JSZip from 'jszip';
import { normalizeNamespaceUri, toStrictNamespaceUri } from '../xml/strict-namespace-map';

// Rewrite markup attributes, never text, comments, CDATA, processing instructions, or link targets.
const XML_MARKUP =
	/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<[^!?/\s<>"'](?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const ATTRIBUTE = /(\s)([^\s=/'"<>]+)(\s*=\s*)(["'])([\s\S]*?)\4/g;

function mapMarkup(xml: string, map: (uri: string) => string): string {
	return xml.replace(XML_MARKUP, (tag) => {
		if (tag.startsWith('<!') || tag.startsWith('<?')) return tag;
		const name = tag
			.slice(1)
			.split(/[\s/>]/, 1)[0]
			?.split(':')
			.at(-1);
		return tag.replace(
			ATTRIBUTE,
			(attribute, before: string, key: string, equals: string, quote: string, uri: string) => {
				if (
					key === 'xmlns' ||
					key.startsWith('xmlns:') ||
					(key === 'Type' && name === 'Relationship') ||
					(key === 'uri' && name === 'graphicData')
				)
					return `${before}${key}${equals}${quote}${map(uri)}${quote}`;
				return attribute;
			},
		);
	});
}

/** Use one set of XML namespaces in the Word model and restore the package's on edited saves. */
export async function mapStrictDocxParts(
	zip: JSZip,
	mainPart: string,
	direction: 'read' | 'write',
): Promise<void> {
	const from =
		direction === 'read' ? 'http://purl.oclc.org/ooxml/' : 'http://schemas.openxmlformats.org/';
	const map = direction === 'read' ? normalizeNamespaceUri : toStrictNamespaceUri;
	for (const file of Object.values(zip.files)) {
		if (
			file.dir ||
			file.name.startsWith('_xmlsignatures/') ||
			(file.name !== mainPart &&
				(!/\.(?:xml|rels)$/i.test(file.name) || /^customXml\/.*\.xml$/i.test(file.name)))
		)
			continue;
		const source = await file.async('string');
		if (!source.includes(from)) continue;
		const changed = mapMarkup(source, map);
		if (changed !== source) zip.file(file.name, changed);
	}
}
