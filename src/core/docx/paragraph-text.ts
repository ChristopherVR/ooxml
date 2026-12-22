import { runContentText } from './special-characters';
import { isElement, named, type XmlElement } from './xml';

/** A plain text edit may alter text leaves while keeping the surrounding
 * runs and paragraph properties. Fields and objects require a richer editor. With `links`, text
 * in links is such text too. */
export function plainParagraphEditable(paragraph: XmlElement, links = false): boolean {
	if (!named(paragraph, 'p')) return false;
	const runs = Array.from(paragraph.childNodes).filter(isElement);
	for (const run of links
		? runs.flatMap((child) =>
				named(child, 'hyperlink') ? Array.from(child.childNodes).filter(isElement) : [child],
			)
		: runs) {
		if (named(run, 'pPr') || named(run, 'proofErr')) continue;
		if (!named(run, 'r')) return false;
		for (const node of Array.from(run.childNodes).filter(isElement)) {
			if (named(node, 'rPr') || named(node, 'annotationRef')) continue;
			if (named(node, 'delText') || runContentText(node) === undefined) return false;
		}
	}
	return true;
}

/** Visible text leaves in a paragraph, retaining the source nodes for text-only patches. */
export function paragraphTextNodes(paragraph: XmlElement): XmlElement[] {
	const nodes: XmlElement[] = [];
	const visit = (parent: XmlElement) => {
		for (const child of Array.from(parent.childNodes).filter(isElement)) {
			if (
				['pPr', 'rPr', 'p', 'drawing', 'pict', 'del', 'moveFrom', 'delText'].some((name) =>
					named(child, name),
				)
			)
				continue;
			if (runContentText(child) !== undefined) nodes.push(child);
			else visit(child);
		}
	};
	visit(paragraph);
	return nodes;
}

export const paragraphText = (paragraph: XmlElement): string =>
	paragraphTextNodes(paragraph)
		.map((node) => runContentText(node)!)
		.join('');
