import { readFileSync } from 'node:fs';
import { expect, it, vi } from 'vitest';
import { parseVsdx } from './parser';

vi.mock('./font-measures', () => {
	throw new Error('Failed to fetch dynamically imported module');
});

it('says so when the numbers of the fonts cannot be loaded, and still opens the drawing', async () => {
	const url = new URL('./__fixtures__/text-fonts-native.vsdx', import.meta.url);
	const { pages, diagnostics } = await parseVsdx(new Uint8Array(readFileSync(url)));
	expect(diagnostics.map(({ code }) => code)).toContain('font-measures-unavailable');
	expect(pages[0]!.shapes[0]!.text.runs.some((run) => run.ascent !== undefined)).toBe(false);
});
