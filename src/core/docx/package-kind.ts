import type JSZip from 'jszip';
import { contentTypeForPart, parseContentTypes } from '../opc/content-types';
import { MEDIA_TYPES_ITEM, partNameKey } from '../opc/part-names';
import { officeMainType, officeMainTypeForExtension } from '../opc/vba-content-types';
import { buildXml, elements, parseXml } from '../xml/index';

/** Change only the main part's kind, after the VBA writer has chosen the macro state. */
export async function setWordPackageKind(
	zip: JSZip,
	mainPart: string,
	kind: 'document' | 'template',
): Promise<void> {
	const xml = await zip.file(MEDIA_TYPES_ITEM)?.async('string');
	const source = officeMainType(contentTypeForPart(parseContentTypes(xml), mainPart));
	if (!xml || source?.product !== 'word') throw new Error('Unknown Word package type.');
	if (source.kind === kind) return;
	const target = officeMainTypeForExtension(kind === 'template' ? 'dotx' : 'docx');
	const type = source.macroEnabled ? target?.macroType : target?.macroFreeType;
	if (!type) throw new Error('Unsupported Word package type.');
	const doc = parseXml(xml);
	const root = doc.documentElement;
	const matches = elements(root).filter(
		(node) =>
			node.localName === 'Override' &&
			partNameKey(node.getAttribute('PartName') ?? '') === partNameKey(mainPart),
	);
	if (matches.length > 1) throw new Error('Ambiguous Word main part declaration.');
	let override = matches[0];
	if (!override) {
		override = doc.createElementNS(root.namespaceURI, 'Override');
		override.setAttribute('PartName', `/${mainPart}`);
		root.appendChild(override);
	}
	override.setAttribute('ContentType', type);
	zip.file(MEDIA_TYPES_ITEM, buildXml(doc));
}
