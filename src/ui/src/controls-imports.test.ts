import { readdirSync, readFileSync } from 'node:fs';
import { join, relative, resolve } from 'node:path';
import { expect, it } from 'vitest';

const SRC = import.meta.dirname;
const files = ['docx', 'visio', 'xlsx'].flatMap((product) =>
	readdirSync(join(SRC, product), { recursive: true, encoding: 'utf8' })
		.filter((file) => file.endsWith('.ts') && !file.endsWith('.test.ts'))
		.map((file) => join(SRC, product, file)),
);

// `controls.ts` also exports the chart Format pane and the Edit Data sheet. A product that imports
// a value from it downloads both (about 47 KB) before any chart is edited; types cost nothing.
it('has the products import shared controls from controls-chrome.ts, not from the whole entry', () => {
	const values = /^(?:import|export) (?!type\b)[^;]*? from '((?:\.\.\/)+controls)';/gm;
	const found = files.filter((file) =>
		[...readFileSync(file, 'utf8').matchAll(values)].some(
			([, from]) => resolve(file, '..', from!) === resolve(SRC, 'controls'),
		),
	);
	expect(files.length).toBeGreaterThan(100);
	expect(found.map((file) => relative(SRC, file))).toEqual([]);
});
