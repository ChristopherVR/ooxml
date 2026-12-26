import type { DocumentModel, Paragraph } from '../model';
import { parsePropertiesSnapshot, propertiesSignature } from '../revision-properties';
import { buildXml, children, parseXml, WORD_NS } from '../xml';

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function paragraphProperties(paragraph: Paragraph) {
	const source = paragraph.sourceParagraphPropertiesXml;
	const properties = source
		? parsePropertiesSnapshot(source, 'pPr')
		: parseXml(`<w:pPr xmlns:w="${WORD_NS}"/>`).documentElement;
	for (const name of ['rPr', 'sectPr', 'pPrChange'])
		for (const element of children(properties, name)) properties.removeChild(element);
	return properties;
}

function matchingNumbering(id: number, original: DocumentModel, revised: DocumentModel): boolean {
	if (id === 0) return true;
	const a = original.numberingCatalog;
	const b = revised.numberingCatalog;
	const originalNum = a?.nums[id];
	const revisedNum = b?.nums[id];
	if (!originalNum || !revisedNum) return false;
	// Style-linked and picture-bullet lists depend on other package data.
	const oldList = a?.abstractNums[originalNum.abstractNumId];
	const newList = b?.abstractNums[revisedNum.abstractNumId];
	return Boolean(
		oldList &&
		newList &&
		!oldList.numStyleLink &&
		!oldList.linkedNumId &&
		!a?.pictureBullets &&
		!b?.pictureBullets &&
		JSON.stringify(originalNum) === JSON.stringify(revisedNum) &&
		// A list's name (`w:name`) does not change how a paragraph in it looks.
		JSON.stringify({ ...oldList, name: undefined }) ===
			JSON.stringify({ ...newList, name: undefined }),
	);
}

function matchingStyle(id: string, original: DocumentModel, revised: DocumentModel): boolean {
	const checked = new Set<string>();
	let styleId: string | undefined = id;
	while (styleId && !checked.has(styleId)) {
		checked.add(styleId);
		const before: { basedOn?: string } | undefined = original.paragraphStyles?.styles[styleId];
		const after = revised.paragraphStyles?.styles[styleId];
		if (JSON.stringify(before) !== JSON.stringify(after)) return false;
		styleId = before?.basedOn;
	}
	return !styleId;
}
/** Undefined means unchanged; null means the prior formatting cannot safely be restored. */
export function priorParagraphProperties(
	before: Paragraph,
	after: Paragraph,
	original: DocumentModel,
	revised: DocumentModel,
): string | null | undefined {
	const previous = paragraphProperties(before);
	const current = paragraphProperties(after);
	if (propertiesSignature(previous) === propertiesSignature(current)) return undefined;
	if (before.style && !matchingStyle(before.style, original, revised)) return null;
	if (before.numbering && !matchingNumbering(before.numbering.numId, original, revised))
		return null;
	if (
		[previous, ...Array.from(previous.getElementsByTagName('*'))].some((element) =>
			Array.from(element.attributes).some((attribute) => attribute.namespaceURI === REL_NS),
		)
	)
		return null;
	return buildXml(previous);
}
