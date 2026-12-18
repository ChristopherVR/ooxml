import { expect, it, vi } from 'vitest';
import { drawSvgSubtree, parseSvgMarkup, PdfVectorPage } from './index';

const svg = async (body: string) =>
	(await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!;

it('draws a marker whose shape names the marker itself once', async () => {
	const root = await svg(
		'<defs><marker id="m"><path d="M0 0L1 1" stroke="#000" marker-end="url(#m)"/></marker></defs><path d="M0 0L9 9" stroke="#000" marker-end="url(#m)"/>',
	);
	expect(drawSvgSubtree(new PdfVectorPage(10, 10), root, new Map())).toEqual([]);
});

it('looks for ids once in a drawing that has none', async () => {
	const root = await svg('<path d="M0 0L1 1" fill="url(#none)"/>'.repeat(50));
	const asked = vi.spyOn(Object.getPrototypeOf(root.firstChild!), 'hasAttribute');
	try {
		drawSvgSubtree(new PdfVectorPage(10, 10), root, new Map());
		expect(asked.mock.calls.filter(([name]) => name === 'id')).toHaveLength(50);
	} finally {
		asked.mockRestore();
	}
});
