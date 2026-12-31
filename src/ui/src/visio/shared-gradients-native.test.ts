import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { renderPage } from './render-svg';
import { exportPageSvg } from './export-svg';
import native from '../../../core/visio/__fixtures__/shared-gradients-native.json';

const fixture = resolve(process.cwd(), '../core/visio/__fixtures__/shared-gradients-native.vsdx');
const XLINK = 'http://www.w3.org/1999/xlink';

it.each([false, true])(
	'writes equal gradients once, as Visio does (static: %s)',
	async (portable) => {
		const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
		const result = renderPage(model, model.pages[0]!, { static: portable });
		try {
			const gradients = [...result.svg.querySelectorAll('linearGradient, radialGradient')];
			const lists = gradients.filter((gradient) => gradient.querySelector('stop'));
			expect(gradients.length - lists.length).toBe(native.gradients);
			expect(
				lists
					.map(({ children }) => [children[0]!, children[children.length - 1]!])
					.map((ends) => ends.map((stop) => stop.getAttribute('stop-color')!.toLowerCase()))
					.sort(),
			).toEqual(native.colorLists.map((list) => list.map((color) => color.toLowerCase())).sort());
			// Of the 256 sampled colors those between two of their own color are left out.
			for (const { children } of lists) {
				const colors = [...children].map((stop) => stop.getAttribute('stop-color'));
				expect(colors.length).toBeGreaterThan(128);
				expect(colors.length).toBeLessThanOrEqual(256);
				for (const [index, color] of colors.entries())
					expect(color === colors[index - 1] && color === colors[index + 1]).toBe(false);
			}
			const named = new Set(lists.map((list) => `#${list.id}`));
			for (const gradient of gradients.filter((item) => !lists.includes(item))) {
				const reference = portable
					? gradient.getAttributeNS(XLINK, 'href')
					: gradient.getAttribute('href');
				expect(named).toContain(reference);
			}
			const filled = result.svg.querySelectorAll('[data-shape-id] path[fill^="url(#visio-fill-"]');
			if (!portable) expect(filled).toHaveLength(native.shapes);
		} finally {
			result.dispose();
		}
	},
);

it('exports a page whose gradients together would exceed the limit', async () => {
	const model = await parseVsdx(new Uint8Array(readFileSync(fixture)));
	expect(exportPageSvg(model, 0).svg.match(/<stop /g)!.length).toBeLessThanOrEqual(2 * 256);
});
