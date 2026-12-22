import type { DOMOutputSpec } from 'prosemirror-model';

/**
 * Draws the text-only preview of a nested table from its `rowsJson`. A co-author's editor can put
 * anything there, and ProseMirror draws an array or an object in place of the text as an element
 * with attributes, so only strings pass. What is not a list of rows is an empty table.
 */
export function nestedPreviewDom(rowsJson: string): DOMOutputSpec {
	let rows: ({ text?: unknown } | null)[][] = [];
	try {
		const parsed: unknown = JSON.parse(rowsJson);
		if (Array.isArray(parsed)) rows = parsed.filter(Array.isArray);
	} catch {
		// Not JSON: an empty table.
	}
	const body: DOMOutputSpec = [
		'tbody',
		...rows.map((row): DOMOutputSpec => [
			'tr',
			...row.map((cell): DOMOutputSpec => ['td', typeof cell?.text === 'string' ? cell.text : '']),
		]),
	];
	return ['table', { class: 'dve-nested-preview', contenteditable: 'false' }, body];
}
