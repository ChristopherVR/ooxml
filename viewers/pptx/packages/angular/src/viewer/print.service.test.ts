import { Injector, runInInjectionContext } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import type { ChartPptxElement, PptxHandoutMaster, PptxSlide } from 'pptx-viewer-core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { translationsDe } from '../../../locales/src';
import { DEFAULT_PRINT_SETTINGS } from './print-helpers';
import { PrintService } from './print.service';

/** ngx-translate's `instant` over the German dictionary (`{{name}}` interpolation). */
function germanInstant(key: string, params?: Record<string, unknown>): string {
	let message: string = translationsDe[key] ?? key;
	for (const [name, value] of Object.entries(params ?? {})) {
		message = message.replaceAll(`{{${name}}}`, String(value));
	}
	return message;
}

function chartSlide(): PptxSlide {
	const chart: ChartPptxElement = {
		id: 'chart-1',
		type: 'chart',
		x: 20,
		y: 20,
		width: 400,
		height: 240,
		chartData: {
			chartType: 'bar',
			title: 'Quarterly revenue',
			categories: ['Q1', 'Q2'],
			series: [{ name: 'Revenue', values: [12, 18], color: '#123456' }],
		},
	};
	return { id: 'slide-1', rId: 'rId1', slideNumber: 1, elements: [chart] };
}

describe('printService SVG slides', () => {
	const write = vi.fn();
	const print = vi.fn();

	beforeEach(() => {
		// The shared print job yields to the page between slides.
		vi.useFakeTimers({ shouldAdvanceTime: true });
		write.mockClear();
		print.mockClear();
		vi.spyOn(window, 'open').mockReturnValue({
			document: { open: vi.fn(), write, close: vi.fn(), readyState: 'complete' },
			addEventListener: vi.fn(),
			removeEventListener: vi.fn(),
			focus: vi.fn(),
			print,
			close: vi.fn(),
		} as unknown as Window);
	});

	afterEach(() => {
		vi.useRealTimers();
		vi.restoreAllMocks();
	});

	function service(
		instant: (key: string, params?: Record<string, unknown>) => string = (key) => key,
	): PrintService {
		const injector = Injector.create({
			providers: [{ provide: TranslateService, useValue: { instant } }],
		});
		return runInInjectionContext(injector, () => new PrintService());
	}

	it('prints direct slides as rich SVG without calling captureSlide', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');

		const opened = await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'slides' },
			[chartSlide()],
			0,
			captureSlide,
			{ width: 960, height: 540 },
		);

		expect(opened).toBeTruthy();
		expect(captureSlide).not.toHaveBeenCalled();
		// The placeholder written inside the click, then the document.
		expect(write).toHaveBeenCalledTimes(2);
		const documentHtml = String(write.mock.calls[1][0]);
		expect(documentHtml).toContain('<svg');
		expect(documentHtml).toMatch(/>\s*Q1\s*</u);
		expect(documentHtml).toContain('Quarterly revenue');
	});

	it('draws the slides with the theme font of the deck', async () => {
		const slide = {
			id: 'slide-1',
			elements: [{ id: 't', type: 'text', text: 'Body', x: 0, y: 0, width: 300, height: 50 }],
		} as unknown as PptxSlide;

		await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'slides' },
			[slide],
			0,
			vi.fn(async () => null),
			{ width: 960, height: 540 },
			false,
			undefined,
			{ theme: { fontScheme: { minorFont: { latin: 'Deck Body Font' } } } },
		);

		expect(String(write.mock.calls.at(-1)?.[0])).toContain('Deck Body Font');
	});

	it('keeps notes pages on the raster capture path', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');

		await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'notes' },
			[chartSlide()],
			0,
			captureSlide,
		);

		expect(captureSlide).toHaveBeenCalledOnce();
		// The raster path opens the window with a placeholder BEFORE awaiting
		// `captureSlide` (so it isn't popup-blocked), then writes the real
		// document once ready -- two writes, the real content in the last one.
		expect(write).toHaveBeenCalledTimes(2);
		expect(String(write.mock.calls.at(-1)?.[0])).toContain('data:image/png;base64,raster');
	});

	it('paints the handout master footer text when passed and ftr is enabled', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');
		const handoutMaster: PptxHandoutMaster = {
			path: 'ppt/handoutMasters/handoutMaster1.xml',
			slidesPerPage: 4,
			headerFooter: { hasFooter: true },
			elements: [
				{
					id: 'ftr1',
					type: 'text',
					placeholderType: 'ftr',
					x: 0,
					y: 0,
					width: 100,
					height: 20,
					text: 'Confidential - Acme Corp',
				} as unknown as PptxSlide['elements'][number],
			],
		};

		await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'handouts', slidesPerPage: 4 },
			[chartSlide()],
			0,
			captureSlide,
			{ width: 960, height: 540 },
			false,
			handoutMaster,
		);

		expect(String(write.mock.calls.at(-1)?.[0])).toContain('Confidential - Acme Corp');
	});

	it('captures the slides when the SVG export throws', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		const broken = { ...chartSlide(), elements: undefined } as unknown as PptxSlide;

		const opened = await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'slides' },
			[broken],
			0,
			captureSlide,
		);

		expect(opened).toBeTruthy();
		expect(warn).toHaveBeenCalledWith(
			expect.stringContaining('falling back to raster'),
			expect.anything(),
		);
		expect(captureSlide).toHaveBeenCalledExactlyOnceWith(0);
		expect(String(write.mock.calls.at(-1)?.[0])).toContain('data:image/png;base64,raster');
	});

	it('stops and closes the waiting window when another print starts', async () => {
		const prints = service();
		const settings = { ...DEFAULT_PRINT_SETTINGS, printWhat: 'slides' as const };
		const capture = vi.fn(async () => null);
		const first = prints.print(settings, [chartSlide()], 0, capture);
		const second = prints.print(settings, [chartSlide()], 0, capture);
		await expect(first).resolves.toBeFalsy();
		await expect(second).resolves.toBeTruthy();
	});

	it('titles the print window in the viewer language', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');
		const titles: string[] = [];
		for (const printWhat of ['slides', 'outline', 'notes', 'handouts'] as const) {
			await service(germanInstant).print(
				{ ...DEFAULT_PRINT_SETTINGS, printWhat, slidesPerPage: 4 },
				[chartSlide()],
				0,
				captureSlide,
			);
			const html = String(write.mock.calls.at(-1)?.[0]);
			titles.push(/<title>(?<title>[^<]*)<\/title>/u.exec(html)?.groups?.title ?? '');
		}
		expect(titles).toStrictEqual([
			'Folien',
			'Gliederung',
			'Notizseiten',
			'4 Folien pro Handzettel',
		]);
	});

	it('opens nothing when the range selects only hidden slides', async () => {
		const captureSlide = vi.fn(async () => 'data:image/png;base64,raster');
		const hidden = { ...chartSlide(), hidden: true };

		const opened = await service().print(
			{ ...DEFAULT_PRINT_SETTINGS, printWhat: 'outline' },
			[hidden],
			0,
			captureSlide,
		);

		expect(opened).toBeFalsy();
		expect(window.open).not.toHaveBeenCalled();
	});
});
