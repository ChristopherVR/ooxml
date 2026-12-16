import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseVsdx } from 'ooxml-core/visio';
import { renderPage } from './render-svg';

// The gallery samples route their connectors with several straight rows; each arrowhead now sets
// its line back instead of reporting that it cannot.
describe.each(['order-to-delivery-flowchart', 'platform-architecture'])(
	'arrowhead setbacks in the %s sample',
	(name) => {
		it('sets every routed connector back without an arrowhead notice', async () => {
			// The UI suite runs from src/ui; the samples sit at the repository root.
			const bytes = await readFile(resolve(process.cwd(), '../../samples/visio', `${name}.vsdx`));
			const model = await parseVsdx(new Uint8Array(bytes));
			let trimmed = 0;
			for (const page of model.pages) {
				const result = renderPage(model, page);
				expect(result.warnings.filter((w) => /arrowhead/i.test(w))).toEqual([]);
				for (const path of result.svg.querySelectorAll('path[marker-end]')) {
					const marker = result.svg.querySelector(
						`marker#${path.getAttribute('marker-end')!.slice(5, -1)}`,
					)!;
					if (Number(marker.getAttribute('refX')) < 0) trimmed++;
				}
				result.dispose();
			}
			expect(trimmed).toBeGreaterThan(0);
		});
	},
);
