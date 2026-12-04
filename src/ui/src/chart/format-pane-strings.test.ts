import { afterEach, describe, expect, it, vi } from 'vitest';

// The Korean captions arrive when the test opens this gate, as a download would.
let open!: () => void;
const gate = new Promise<void>((resolve) => (open = resolve));
vi.mock('./format-pane-locales/ko', async (original) => {
	await gate;
	return original();
});

afterEach(() => document.body.replaceChildren());

describe('chart Format pane captions on demand', () => {
	it('shows English until the language loads, then draws the pane again in it', async () => {
		// The locale setup has loaded every language; start from modules that have loaded none.
		vi.resetModules();
		const strings = await import('./format-pane-strings');
		const { chartFormatTranslator } = await import('./format-pane-translate');
		const { defineChartFormatPane } = await import('./format-pane');
		const { columnSpace } = await import('./format-pane-fixture.test-util');
		const { chartFormatEn } = await import('./format-pane-locales/en');
		const ko = (
			await vi.importActual<typeof import('./format-pane-locales/ko')>('./format-pane-locales/ko')
		).chartFormatKo;
		defineChartFormatPane();

		const translate = chartFormatTranslator('ko-KR');
		expect(strings.chartFormatStrings('ko')).toBe(chartFormatEn);
		expect(translate('chartFormat.close')).toBe(chartFormatEn['chartFormat.close']);

		const pane = document.createElement('office-ui-chart-format-pane');
		pane.chartSpace = columnSpace();
		pane.locale = 'ko';
		document.body.append(pane);
		const title = () => pane.shadowRoot!.querySelector('h3')?.textContent;
		expect(title()).toBe(chartFormatEn['chartFormat.title.chartArea']);

		open();
		await strings.loadChartFormatStrings();
		await Promise.resolve();
		expect(translate('chartFormat.close')).toBe(ko['chartFormat.close']);
		expect(title()).toBe(ko['chartFormat.title.chartArea']);
		// English never loads anything, and a loaded language is not requested again.
		const ready = vi.fn();
		strings.requestChartFormatStrings('en', ready);
		strings.requestChartFormatStrings('ko', ready);
		await Promise.resolve();
		expect(ready).not.toHaveBeenCalled();
	});

	it('has a static stand-in for the package build with the same exports and captions', async () => {
		const lazy = await import('./format-pane-strings');
		const built = await import('./format-pane-strings-static');
		const { CHART_FORMAT_LOCALES, CHART_FORMAT_STRINGS } =
			await import('./format-pane-locales/index');
		expect(Object.keys(built).sort()).toEqual(Object.keys(lazy).sort());
		for (const locale of CHART_FORMAT_LOCALES)
			expect(built.chartFormatStrings(locale)).toBe(CHART_FORMAT_STRINGS[locale]);
	});
});
