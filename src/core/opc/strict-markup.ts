import type JSZip from 'jszip';
import { normalizeNamespaceUri, toStrictNamespaceUri } from '../xml/strict-namespace-map';
import { RELATIONSHIP_TYPES } from './relationship-types';

// Rewrite markup attributes, never text, comments, CDATA, processing instructions, or link targets.
const XML_MARKUP =
	/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<[^!?/\s<>"'](?:[^<>"']|"[^"]*"|'[^']*')*>/g;
const ATTRIBUTE = /(\s)([^\s=/'"<>]+)(\s*=\s*)(["'])([\s\S]*?)\4/g;

export function normalizeStrictMarkup(xml: string): string {
	// A cheap skip on the Strict namespaces' path; normalizeNamespaceUri maps exact URIs only.
	return xml.includes('/ooxml/') ? mapMarkup(xml, normalizeNamespaceUri) : xml;
}

const strictPackageUri = (uri: string): string =>
	// Excel keeps the Transitional relationship for legacy VML in Strict packages.
	uri === RELATIONSHIP_TYPES.vmlDrawing ? uri : toStrictNamespaceUri(uri);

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

/** Map Office markup while leaving custom payloads and signed bytes alone. */
export async function mapStrictPackageParts(
	zip: JSZip,
	mainPart: string,
	direction: 'read' | 'write',
): Promise<void> {
	const map = direction === 'read' ? normalizeNamespaceUri : strictPackageUri;
	for (const file of Object.values(zip.files)) {
		if (
			file.dir ||
			file.name.startsWith('_xmlsignatures/') ||
			(file.name !== mainPart &&
				(!/\.(?:xml|rels)$/i.test(file.name) || /^customXml\/.*\.xml$/i.test(file.name)))
		)
			continue;
		const source = await file.async('string');
		const changed = mapMarkup(source, map);
		if (changed !== source) zip.file(file.name, changed);
	}
}
