import { describe, expect, it } from 'vitest';
import css from './styles/print.css?raw';

describe('Print Layout zoom', () => {
	it('zooms the controller and its nested pages container only once', () => {
		// The controller element and the layout's own container both carry `dve-print-pages`;
		// zooming both scaled the page by the square of the zoom (150% drew 225%).
		const zoomed = css.match(/\.dve-print-pages\s*\{[^}]*zoom:\s*var\(--dve-zoom/g);
		expect(zoomed).toHaveLength(1);
		expect(css).toMatch(/\.dve-print-pages\s*>\s*\.dve-print-pages\s*\{\s*zoom:\s*1;/);
	});
});

describe('print stylesheet', () => {
	it('hides the title bar with the rest of the editor chrome', () => {
		// The 40px title bar printed above the pages, moving every page down by its height (a
		// six-page document printed on seven sheets).
		const uncommented = css.replace(/\/\*[\s\S]*?\*\//g, '');
		const rules = [...uncommented.matchAll(/@media print\s*\{([\s\S]*?)\n\}/g)].map(
			(match) => match[1]!,
		);
		const chrome = rules
			.flatMap((body) => [...body.matchAll(/([^{}]+)\{([^{}]*)\}/g)])
			.find(([, selectors]) => selectors!.split(',').some((s) => s.trim() === '.dve-ribbon'));
		expect(chrome?.[2]).toMatch(/display:\s*none\s*!important/);
		const selectors = chrome![1]!.split(',').map((s) => s.trim());
		expect(selectors).toContain('.dve-titlebar');
	});
});
