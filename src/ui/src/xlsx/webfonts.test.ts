// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, putCell, type Workbook } from 'ooxml-core/xlsx';
import { resetWebfontSessionCache } from '../fonts/webfonts';
import { XlsxWebfonts } from './webfonts';
import { XlsxHostFonts } from './host-fonts';

const hosts: HTMLElement[] = [];

function setup(workbook: Workbook | undefined = createWorkbook()) {
	const host = document.createElement('div');
	document.body.append(host);
	hosts.push(host);
	const remeasure = vi.fn();
	const fonts = new XlsxWebfonts({ host, workbook: () => workbook, remeasure });
	return { fonts, remeasure, workbook, link: () => document.getElementById(fonts.linkId) };
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 30));

afterEach(() => {
	for (const host of hosts.splice(0)) host.remove();
	for (const link of document.head.querySelectorAll('link')) link.remove();
	resetWebfontSessionCache();
	vi.restoreAllMocks();
});

describe('XlsxWebfonts', () => {
	it('is off by default: no link, no wait', async () => {
		const { fonts, workbook, link } = setup();
		expect(fonts.option).toBeUndefined();
		expect(fonts.base()).toBeNull();
		const readiness = await fonts.prepare(workbook!);
		expect(readiness).toEqual({ href: null, families: [], unavailable: [], timedOut: false });
		expect(link()).toBeNull();
	});

	it('makes no link for false or an invalid baseUrl', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
		const { fonts, workbook, link } = setup();
		fonts.option = false;
		await fonts.prepare(workbook!);
		expect(link()).toBeNull();
		fonts.option = { baseUrl: 'ftp://fonts.example/css2?x=1' };
		await fonts.prepare(workbook!);
		expect(link()).toBeNull();
		expect(warn).toHaveBeenCalledOnce();
	});

	it('links the workbook fonts (as their clones) to the given base', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		workbook.styles.push({ ...workbook.styles[0]!, font: { name: 'Arial', bold: true } });
		putCell(sheet, 0, 0, { value: 'Total', styleId: 1 });
		const { fonts, link } = setup(workbook);
		fonts.option = { baseUrl: 'https://fonts.example/css2' };
		const readiness = await fonts.prepare(workbook);
		const href = link()?.getAttribute('href') ?? '';
		expect(href.startsWith('https://fonts.example/css2?')).toBe(true);
		expect(decodeURIComponent(href)).toContain('family=Carlito:');
		expect(decodeURIComponent(href)).toContain('family=Arimo:');
		expect(readiness.families).toEqual(expect.arrayContaining(['Carlito', 'Arimo']));
		// Turning it off removes the link.
		fonts.option = false;
		fonts.shown(workbook);
		expect(link()).toBeNull();
	});

	it('measures again once a shown workbook has its faces, and not twice for a waited one', async () => {
		const { fonts, remeasure, workbook } = setup();
		fonts.option = { baseUrl: 'https://fonts.example/css2' };
		fonts.shown(workbook);
		await settle();
		expect(remeasure).toHaveBeenCalledTimes(1);
		// Shown again after the wait settled (a `load()` waits before showing): nothing to redo.
		fonts.shown(workbook);
		await settle();
		expect(remeasure).toHaveBeenCalledTimes(1);
	});

	it('measures again when faces arrive later, coalesced, only while listening', async () => {
		const target = new EventTarget();
		Object.defineProperty(document, 'fonts', { configurable: true, value: target });
		try {
			const { fonts, remeasure } = setup();
			fonts.connect();
			target.dispatchEvent(new Event('loadingdone'));
			target.dispatchEvent(new Event('loadingdone'));
			await settle();
			expect(remeasure).toHaveBeenCalledTimes(1);
			fonts.disconnect();
			target.dispatchEvent(new Event('loadingdone'));
			await settle();
			expect(remeasure).toHaveBeenCalledTimes(1);
		} finally {
			delete (document as { fonts?: unknown }).fonts;
		}
	});

	it('requests a newly picked font when the workbook is edited', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		const { fonts, remeasure, link } = setup(workbook);
		fonts.option = { baseUrl: 'https://fonts.example/css2' };
		await fonts.prepare(workbook);
		expect(decodeURIComponent(link()?.getAttribute('href') ?? '')).not.toContain('Roboto');

		// Non-font edit does not re-request or remeasure.
		fonts.refresh(workbook);
		await settle();
		expect(remeasure).toHaveBeenCalledTimes(0);

		// Picking a new font on a cell requests it immediately and schedules a remeasure.
		workbook.styles.push({ ...workbook.styles[0]!, font: { name: 'Roboto' } });
		putCell(sheet, 0, 0, { value: 'Hi', styleId: workbook.styles.length - 1 });
		fonts.refresh(workbook);
		await settle();
		expect(decodeURIComponent(link()?.getAttribute('href') ?? '')).toContain('family=Roboto');
		expect(remeasure).toHaveBeenCalledTimes(1);
	});
	it('requests no family the host fonts option names, before its file or code has loaded (#446)', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		workbook.styles.push({ ...workbook.styles[0]!, font: { name: 'Arial' } });
		putCell(sheet, 0, 0, { value: 'Total', styleId: 1 });
		const { fonts, link } = setup(workbook);
		const host = new XlsxHostFonts({ host: document.createElement('div'), relayout: vi.fn() });
		// A URL entry on a slow server: the lookup runs while it (and the registration code) loads.
		host.option = [{ family: 'Arial', src: 'https://fonts.host.example/arial.woff2' }];
		try {
			fonts.option = { baseUrl: 'https://fonts.example/css2' };
			await fonts.prepare(workbook);
			const href = decodeURIComponent(link()?.getAttribute('href') ?? '');
			expect(href).toContain('family=Carlito:');
			expect(href).not.toContain('Arimo');
		} finally {
			host.option = null;
		}
	});
});
