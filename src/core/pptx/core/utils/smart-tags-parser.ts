/**
 * Parser for the legacy Office "Smart Tags" recognizer reference,
 * `p:smartTags` (CT_SmartTags, ECMA-376 Part 1, S19.2.1.42): a bare
 * `@r:id` child of `p:presentation`, unrelated to the user-authored `p:tags`
 * construct this library fully authors (see `presentation-collections.ts`).
 *
 * This module only PARSES the reference for round-trip inspection. There is
 * no data model for recognizer part content, so nothing here creates, edits,
 * or removes one; preservation of the element, its relationship, and the
 * target part is handled passively by the rest of the save pipeline, which
 * mutates the loaded `presentation.xml` object (and `presentation.xml.rels`)
 * in place instead of rebuilding either from scratch.
 *
 * @module smart-tags-parser
 */
import type JSZip from 'jszip';

import type { PptxSmartTagsReference, PptxSmartTagType, XmlObject } from '../types';
import { safeResolveZipPath } from './safe-path';

export const SMART_TAGS_REL_TYPE =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/smartTags';
export const SMART_TAGS_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.tags+xml';

function ensureArray(val: unknown): XmlObject[] {
	if (val === undefined || val === null) {
		return [];
	}
	return Array.isArray(val) ? val : [val as XmlObject];
}

function escapeXmlAttr(value: string): string {
	return value
		.replace(/&/g, '&amp;')
		.replace(/"/g, '&quot;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;');
}

/** Build a schema-valid `p:smartTagLst` XML part from typed recognizer entries. */
export function buildSmartTagListXml(types: readonly PptxSmartTagType[]): string {
	const items = types
		.map((entry) => {
			const urlAttr = entry.url ? ` url="${escapeXmlAttr(entry.url)}"` : '';
			return `<p:smartTagType namespaceuri="${escapeXmlAttr(entry.namespaceUri)}" name="${escapeXmlAttr(entry.name)}"${urlAttr}/>`;
		})
		.join('');
	return (
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
		'<p:smartTagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
		items +
		'</p:smartTagLst>'
	);
}

/**
 * Parse `p:presentation/p:smartTags`, resolve its relationship target against
 * `ppt/_rels/presentation.xml.rels`, and parse any `p:smartTagType` entries
 * from that recognizer part.
 *
 * Returns `undefined` when the presentation carries no `p:smartTags`
 * element at all.
 */
export async function parsePresentationSmartTags(
	zip: JSZip,
	parseXml: (xml: string) => XmlObject,
	presentationData: XmlObject | null | undefined,
): Promise<PptxSmartTagsReference | undefined> {
	try {
		const presentation = presentationData?.['p:presentation'] as XmlObject | undefined;
		const smartTagsNode = presentation?.['p:smartTags'] as XmlObject | undefined;
		if (!smartTagsNode) {
			return undefined;
		}

		const relId = String(smartTagsNode['@_r:id'] ?? '').trim();
		const result: PptxSmartTagsReference = { relId, rawXml: smartTagsNode };
		if (!relId) {
			return result;
		}

		const relsFile = zip.file('ppt/_rels/presentation.xml.rels');
		if (!relsFile) {
			return result;
		}

		const relsXml = await relsFile.async('string');
		const relsData = parseXml(relsXml);
		const relRoot = (relsData['Relationships'] || {}) as XmlObject;
		const relationships = ensureArray(relRoot['Relationship']);

		for (const rel of relationships) {
			if (String(rel['@_Id'] ?? '').trim() !== relId) {
				continue;
			}
			const target = String(rel['@_Target'] ?? '').trim();
			if (target.length > 0) {
				const resolved = safeResolveZipPath('ppt', target);
				if (resolved) {
					result.targetPath = resolved;
					const partFile = zip.file(resolved);
					if (partFile) {
						const partData = parseXml(await partFile.async('string'));
						const list = (partData['p:smartTagLst'] ?? {}) as XmlObject;
						const parsedTypes = ensureArray(list['p:smartTagType'])
							.map((node): PptxSmartTagType | undefined => {
								const namespaceUri = String(node['@_namespaceuri'] ?? '').trim();
								const name = String(node['@_name'] ?? '').trim();
								if (!namespaceUri || !name) return undefined;
								const url = String(node['@_url'] ?? '').trim() || undefined;
								return { namespaceUri, name, ...(url ? { url } : {}) };
							})
							.filter((entry): entry is PptxSmartTagType => entry !== undefined);
						result.types = parsedTypes;
					}
				}
			}
			break;
		}

		return result;
	} catch (e) {
		console.warn('Failed to parse presentation smart tags:', e);
		return undefined;
	}
}
