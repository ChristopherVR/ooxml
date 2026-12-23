import { expect, it } from 'vitest';
import { pdfAPageIssues } from './pdf-archive-pages';
import { PdfVectorPage } from './pdf-vector';

it('finds text in a font the file does not embed', () => {
	const page = new PdfVectorPage(612, 792);
	page.save();
	page.rect(0, 0, 10, 10);
	page.restore();
	expect(pdfAPageIssues(page)).toEqual([]);
	page.text('Helvetica', 12, 0, 0, 'Plan');
	expect(pdfAPageIssues(page)).toEqual(['fonts']);
});

it('allows 28 saved states inside each other', () => {
	const nested = (depth: number) => {
		const page = new PdfVectorPage(612, 792);
		for (let level = 0; level < depth; level++) page.save();
		for (let level = 0; level < depth; level++) page.restore();
		// States opened one after the other do not add up.
		page.save();
		page.restore();
		return pdfAPageIssues(page);
	};
	expect(nested(28)).toEqual([]);
	expect(nested(29)).toEqual(['nesting']);
});

it('allows sides from 3 points to 200 inches', () => {
	expect(pdfAPageIssues(new PdfVectorPage(14_400, 3))).toEqual([]);
	expect(pdfAPageIssues(new PdfVectorPage(14_401, 100))).toEqual(['size']);
	expect(pdfAPageIssues(new PdfVectorPage(100, 2))).toEqual(['size']);
});
