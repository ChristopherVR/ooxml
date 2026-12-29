import { attribute, cellText } from './sheet';

/** A start tag of a `Cell` with text behind it. */
const WITH_TEXT = /<(?:[\w.-]+:)?Cell(?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*>[^<]/;
/** Whether a part may hold a cell with text in it, which few do. */
export const mayHoldCellText = (xml: string): boolean => WITH_TEXT.test(xml);

/**
 * Edits read and write the attribute `V`, so the text in a cell (`cellText`) is moved there, which
 * Visio reads the same way. A text left behind would come back in Visio once `V` is emptied.
 */
export function moveCellText(root: Element): void {
	for (const cell of Array.from(root.getElementsByTagNameNS(root.namespaceURI, 'Cell'))) {
		const text = cellText(cell);
		if (!text) continue;
		if (!attribute(cell, 'V')) cell.setAttribute('V', text);
		for (const node of Array.from(cell.childNodes)) if (node.nodeType !== 1) cell.removeChild(node);
	}
}
