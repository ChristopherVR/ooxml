// What a text box drawing holds, for the parser; `write-text-box.ts` writes and edits the same form.
import { isElement, type XmlElement } from './xml';
import { isWordArtParagraph, readWordArtStyle } from './word-art';

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const descendants = (root: XmlElement, ns: string, local: string) =>
	Array.from(root.getElementsByTagNameNS(ns, local));

/**
 * Whether a text box is the simple form `write-text-box.ts` writes: not floating, with paragraphs that hold
 * only plain runs of text. Such a box can have its text, size and outline edited without losing XML.
 */
export function isSimpleTextBox(graphicData: XmlElement | undefined, anchored: boolean): boolean {
	if (!graphicData || anchored) return false;
	const content = descendants(graphicData, W_NS, 'txbxContent')[0];
	if (!content) return false;
	const wordArt = readWordArtStyle(graphicData);
	const plain = (node: XmlElement, allowed: string[]) =>
		Array.from(node.childNodes)
			.filter(isElement)
			.every((child) => child.namespaceURI === W_NS && allowed.includes(child.localName));
	return (
		plain(content, ['p']) &&
		descendants(content, W_NS, 'p').every(
			(paragraph) =>
				plain(paragraph, wordArt ? ['pPr', 'r'] : ['r']) &&
				Array.from(paragraph.childNodes)
					.filter(isElement)
					.every((child) => child.localName !== 'pPr' || isWordArtParagraph(child)) &&
				(!wordArt || descendants(paragraph, W_NS, 'r').length <= 1) &&
				descendants(paragraph, W_NS, 'r').every((run) =>
					plain(run, wordArt ? ['t', 'rPr'] : ['t']),
				),
		)
	);
}

/** Whether the shape draws an outline (`a:ln` that is not `a:noFill`). */
export function textBoxHasBorder(graphicData: XmlElement | undefined): boolean {
	const spPr = graphicData && descendants(graphicData, WPS_NS, 'spPr')[0];
	const ln = spPr && Array.from(spPr.getElementsByTagNameNS(A_NS, 'ln'))[0];
	return Boolean(ln && !ln.getElementsByTagNameNS(A_NS, 'noFill').length);
}
