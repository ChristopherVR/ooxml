import { attribute, cellText, isVisioElement } from './sheet';

/**
 * Edits read and write the attribute `V`, so the text in a cell (`cellText`) is moved there, which
 * Visio reads the same way. A text left behind would come back in Visio once `V` is emptied.
 */
export function moveCellText(root: Element, xml: string): void {
	// Most parts have only self-closing cells. Text may start with CDATA or follow a Ref.
	if (!isVisioElement(root) || !/<\/(?:[^\s:<>]+:)?Cell\s*>/.test(xml)) return;
	for (const cell of Array.from(root.getElementsByTagNameNS('*', 'Cell'))) {
		if (!isVisioElement(cell) || !cell.firstChild) continue;
		const text = cellText(cell);
		if (!text) continue;
		if (!attribute(cell, 'V')) cell.setAttribute('V', text);
		for (const node of Array.from(cell.childNodes))
			if (node.nodeType === 3 || node.nodeType === 4) cell.removeChild(node);
	}
}
