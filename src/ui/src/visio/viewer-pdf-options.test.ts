import { describe, expect, it } from 'vitest';
import {
	pdfOptionsFor,
	pdfOptionsPanel,
	pdfReportLines,
	readPdfChoice,
	showPdfRangeError,
	showPdfReport,
	syncPdfPanel,
} from './viewer-pdf-options';

const panel = () => {
	const host = document.createElement('div');
	host.append(pdfOptionsPanel(document));
	return host;
};
const choose = (host: HTMLElement, scope: string, from = '1', to = '3') => {
	const select = host.querySelector<HTMLSelectElement>('[data-pdf-scope]')!;
	select.value = scope;
	select.dispatchEvent(new Event('change'));
	host.querySelector<HTMLInputElement>('[data-pdf-from]')!.value = from;
	host.querySelector<HTMLInputElement>('[data-pdf-to]')!.value = to;
};

describe('PDF options panel', () => {
	it('defaults to all pages and shows the range inputs only for a range', () => {
		const host = panel();
		expect(readPdfChoice(host, 4)).toEqual({ choice: { scope: 'all' } });
		const range = host.querySelector<HTMLElement>('[data-pdf-range]')!;
		expect(range.hidden).toBe(true);
		choose(host, 'range');
		expect(range.hidden).toBe(false);
	});

	it('reads the current page and preserves the requested foreground range', () => {
		const host = panel();
		choose(host, 'current');
		expect(readPdfChoice(host, 4)).toEqual({ choice: { scope: 'current' } });
		choose(host, 'range', '2', '4');
		expect(readPdfChoice(host, 4)).toEqual({ choice: { scope: 'range', from: 2, to: 4 } });
	});

	it.each([
		['', '2', 'from'],
		['0', '2', 'from'],
		['1.5', '2', 'from'],
		['5', '4', 'from'],
		['1', '99', 'to'],
		['2', '', 'to'],
		['2', '2.5', 'to'],
		['3', '2', 'to'],
	])('rejects a range from "%s" to "%s" at the %s field', (from, to, field) => {
		const host = panel();
		choose(host, 'range', from, to);
		expect(readPdfChoice(host, 4)).toEqual({ invalid: field });
	});

	it('preserves an empty bound on refresh and clears feedback when the user corrects it', () => {
		const host = panel();
		choose(host, 'range', '1', '');
		syncPdfPanel(host, undefined);
		const end = host.querySelector<HTMLInputElement>('[data-pdf-to]')!;
		const error = host.querySelector<HTMLElement>('[role="alert"]')!;
		expect(end.value).toBe('');
		showPdfRangeError(host, 'to');
		expect(error.hidden).toBe(false);
		expect(end.getAttribute('aria-describedby')).toBe(error.id);
		expect(end.getAttribute('aria-invalid')).toBe('true');
		end.value = '2';
		end.dispatchEvent(new Event('input', { bubbles: true }));
		expect(error.hidden).toBe(true);
		expect(end.hasAttribute('aria-invalid')).toBe(false);
		expect(end.hasAttribute('aria-describedby')).toBe(false);
	});

	it('maps a choice to export options', () => {
		expect(pdfOptionsFor({ scope: 'all' }, 2)).toEqual({});
		expect(pdfOptionsFor({ scope: 'current' }, 2)).toEqual({ scope: 'current', pageIndex: 2 });
		expect(pdfOptionsFor({ scope: 'range', from: 2, to: 3 }, 0)).toEqual({ from: 2, to: 3 });
	});

	it('asks for PDF/A only when its box is checked, with any page range', () => {
		const host = panel();
		const box = host.querySelector<HTMLInputElement>('[data-pdf-archive]')!;
		expect(box.checked).toBe(false);
		expect(box.closest('label')!.textContent).toBe('PDF/A compliant');
		expect(host.querySelector(`#${box.getAttribute('aria-describedby')}`)!.textContent).toMatch(
			/no supplied font covers/,
		);
		box.checked = true;
		expect(readPdfChoice(host, 4)).toEqual({ choice: { scope: 'all', pdfA: true } });
		choose(host, 'range', '2', '3');
		const result = readPdfChoice(host, 4);
		expect(result).toEqual({ choice: { scope: 'range', from: 2, to: 3, pdfA: true } });
		expect(pdfOptionsFor({ scope: 'range', from: 2, to: 3, pdfA: true }, 0)).toEqual({
			from: 2,
			to: 3,
			pdfA: true,
		});
	});

	it('says whether the file is PDF/A, and which page keeps it from being one', () => {
		const summary = { pages: [], embeddedFonts: [], refusedFonts: [] };
		expect(pdfReportLines(summary)).toEqual([]);
		expect(pdfReportLines({ ...summary, pdfA: { conformant: true, oversized: [] } })).toEqual([
			'Saved as PDF/A-2u (ISO 19005-2).',
		]);
		expect(
			pdfReportLines({ ...summary, pdfA: { conformant: false, oversized: ['Site plan'] } }),
		).toEqual([
			'Not saved as PDF/A: a side of Site plan is longer than 200 inches or shorter than 3 points.',
		]);
	});

	it('lists what each page lost and which fonts were embedded', () => {
		const summary = {
			pages: [
				{ index: 0, name: 'Plan', mode: 'vector' as const, fallback: [], degraded: ['Glow x.'] },
				{
					index: 1,
					name: 'Chart',
					mode: 'picture' as const,
					fallback: ['Unsupported content: embedded chart.'],
					degraded: [],
				},
			],
			embeddedFonts: ['Arial'],
			refusedFonts: ['Locked'],
		};
		const lines = pdfReportLines(summary);
		expect(lines[0]).toBe('Plan: drawn as vectors with selectable text.');
		expect(lines).toContain('Plan: Glow x.');
		expect(lines.join('\n')).toMatch(
			/Chart: saved as a picture \(Unsupported content: embedded chart/,
		);
		expect(lines.join('\n')).toMatch(/Fonts embedded: Arial/);
		expect(lines.join('\n')).toMatch(/Fonts not embedded.*Locked/);
		const host = panel();
		showPdfReport(host, summary);
		const report = host.querySelector<HTMLElement>('[data-pdf-report]')!;
		expect(report.hidden).toBe(false);
		expect(report.querySelectorAll('li').length).toBe(lines.length);
		showPdfReport(host, undefined);
		expect(report.hidden).toBe(true);
	});
});
