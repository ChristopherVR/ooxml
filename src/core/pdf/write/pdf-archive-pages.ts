/**
 * What keeps a painted page out of a PDF/A-2 file. `buildVectorPdf` writes the archive parts for
 * any page; only the exporter can repair one that breaks these rules, or say that the file does
 * not conform. DOM-free.
 */
import type { PdfVectorPage } from './pdf-vector';

/** ISO 19005-2, 6.1.13: the sides of a page in points, and how deep `q` operators may nest. */
const MIN_PAGE_SIDE = 3;
const MAX_PAGE_SIDE = 14_400;
const MAX_SAVED_STATES = 28;

export type PdfAPageIssue =
	/** Text in a standard font, which is not embedded (6.2.11.4). */
	| 'fonts'
	/** More saved graphics states inside each other than allowed. */
	| 'nesting'
	/** A side shorter than 3 or longer than 14,400 points (200 inches). */
	| 'size';

function deepestSave(content: string): number {
	let depth = 0;
	let deepest = 0;
	for (const operator of content.split('\n')) {
		if (operator === 'q') deepest = Math.max(deepest, ++depth);
		else if (operator === 'Q') depth--;
	}
	return deepest;
}

export function pdfAPageIssues(page: PdfVectorPage): PdfAPageIssue[] {
	const issues: PdfAPageIssue[] = [];
	if (page.fonts.size) issues.push('fonts');
	// A masked group is drawn from inside the page, so its states add to those open around it.
	const groups = [...page.groups.values()].map((group) => deepestSave(group.content));
	if (deepestSave(page.content) + Math.max(0, ...groups) > MAX_SAVED_STATES) issues.push('nesting');
	const sides = [page.width, page.height];
	if (sides.some((side) => side < MIN_PAGE_SIDE || side > MAX_PAGE_SIDE)) issues.push('size');
	return issues;
}
