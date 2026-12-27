// @vitest-environment jsdom
//
// jsdom gives DOMPurify a window, so the printed pages are sanitised for real.
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { openPendingPrint } from './print-frame';
import { planPrintJob } from './print-job';
import type { PrintJobPlan } from './print-job';
import { runPrintJob } from './run-print-job';
import type { PrintJobRun } from './run-print-job';
import { exportDeckSvgBlobs } from './svg-file';
import { sanitizeSlideSvg } from './svg-print';
import { vectorPrintDocument } from './vector-print';

const PIXEL = 'data:image/png;base64,iVBORw0KGgo=';
const box = { x: 10, y: 10, width: 300, height: 60 };
const size = { width: 960, height: 540 };

function slide(id: string, elements: unknown[], extra: Partial<PptxSlide> = {}): PptxSlide {
	return { id, rId: id, slideNumber: 1, elements, ...extra } as unknown as PptxSlide;
}

function planned(slides: PptxSlide[]): PrintJobPlan {
	const plan = planPrintJob({}, { slides, activeSlideIndex: 0, includeHiddenSlides: true });
	if (!plan.ok) throw new Error(plan.reason);
	return plan;
}

const failureLabel = (slideNumber: number, failure: string) => `Slide ${slideNumber} ${failure}`;
const notes = (html: string | undefined) =>
	// Only the pictures are encoded; a style sheet has a bare percent sign.
	[
		...(html ?? '')
			.replaceAll(/(?:%[0-9a-f]{2})+/giu, (part) => decodeURIComponent(part))
			.matchAll(/>(Slide \d+ (?:failed|tooLarge))</gu),
	].map((match) => match[1]);

const print = (slides: PptxSlide[], extra: object = {}, run?: object) =>
	vectorPrintDocument(planned(slides), 'Slides', { slides, size, ...extra }, run);

afterEach(() => {
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
});

describe('vectorPrintDocument', () => {
	it('draws the slides with the theme, the fields and the slide numbers of the deck', async () => {
		const field = {
			id: 'n',
			type: 'text',
			...box,
			text: '1',
			textSegments: [{ text: '1', fieldType: 'slidenum', style: {} }],
		};
		const html = await print(
			[
				{ ...slide('a', [field]), slideNumber: 1 },
				{ ...slide('b', [field]), slideNumber: 2 },
			],
			{ theme: { fontScheme: { minorFont: { latin: 'Deck Body Font' } } }, firstSlideNumber: 5 },
		);
		expect(html).toContain('Deck Body Font');
		expect(html).toMatch(/>5<[\s\S]*>6</u);
	});

	it('writes a picture held at a blob: address into the document', async () => {
		vi.stubGlobal(
			'fetch',
			// The runtime's Response does not know jsdom's Blob.
			vi.fn(
				async () =>
					new Response(new Uint8Array([1, 2, 3]), { headers: { 'content-type': 'image/png' } }),
			),
		);
		const picture = { id: 'p', type: 'picture', ...box, imageData: 'blob:https://app.test/1' };
		const html = await print([slide('a', [picture])]);
		expect(html).toContain('data:image/png;base64,AQID');
		expect(html).not.toContain('blob:');
	});

	it('keeps filters, and gives every slide its own ids', async () => {
		const shape = {
			id: 's',
			type: 'shape',
			shapeType: 'rect',
			...box,
			shapeStyle: { fillColor: '#336699', glowColor: '#FF0000', glowRadius: 8 },
		};
		const html = (await print([slide('a', [shape]), slide('b', [shape])])) ?? '';
		expect(html).toMatch(/<filter\b/u);
		expect(html).toMatch(/<fe[A-Z]/u);
		const ids = [...html.matchAll(/\sid="([^"]+)"/gu)].map((match) => match[1]);
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('captures only the slides that would lack something', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		const text = { id: 't', type: 'text', ...box, text: 'Drawn' };
		const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
		const equation = {
			...text,
			text: 'x',
			textSegments: [{ text: 'x', style: {}, equationXml: { 'm:oMath': {} } }],
		};
		const vertical = { ...text, text: '\u6587', textStyle: { textDirection: 'eaVert' } };
		const flat = { ...text, type: 'shape', shapeType: 'rect', shapeStyle: { scene3d: {} } };
		const capture = vi.fn(async () => PIXEL);
		const html =
			(await print(
				[
					slide('a', [text]),
					slide('b', [linked]),
					slide('c', [equation]),
					slide('d', [vertical]),
					{ ...slide('e', []), elements: undefined } as unknown as PptxSlide,
					slide('f', [flat]),
				],
				{},
				{ capture },
			)) ?? '';
		expect(capture.mock.calls).toStrictEqual([[1], [2], [4]]);
		expect(html.match(/class="print-slide-page"/gu)).toHaveLength(6);
		expect(html.split(PIXEL)).toHaveLength(4);
		expect(html).toContain('Drawn');
		expect(html).toContain('\u6587');
		expect(html).not.toContain('example.com');
		expect(warn).toHaveBeenCalledTimes(3);
	});

	it('prints what was drawn when a slide cannot be captured, and never an empty page', async () => {
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
		const broken = { ...slide('b', []), elements: undefined } as unknown as PptxSlide;
		const html = (await print([slide('a', [linked]), broken])) ?? '';
		expect(html.match(/class="print-slide-page"/gu)).toHaveLength(1);
		await expect(print([broken])).resolves.toBeUndefined();
	});

	it('prints a note in place of a slide that cannot be drawn or captured', async () => {
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const text = { id: 't', type: 'text', ...box, text: 'Drawn' };
		const broken = { ...slide('b', []), elements: undefined } as unknown as PptxSlide;
		const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
		const slides = [slide('a', [text]), broken, broken, slide('d', [text, linked])];
		// A canvas past the browser's limit gives `data:,`.
		const capture = vi.fn(async (index: number) => {
			if (index === 1) throw new Error('capture');
			return 'data:,';
		});
		const html = (await print(slides, {}, { capture, failureLabel })) ?? '';
		expect(html.match(/class="print-slide-page"/gu)).toHaveLength(4);
		expect(notes(html)).toStrictEqual(['Slide 2 failed', 'Slide 3 failed']);
		// The last slide stays as far as it was drawn.
		expect(html.split('Drawn')).toHaveLength(3);
	});

	it('ends a document past the size limit with a note, captures counted', async () => {
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
		const slides = ['a', 'b', 'c', 'd'].map((id) => slide(id, [linked]));
		const capture = vi.fn(async () => `data:image/png;base64,${'A'.repeat(20_000)}`);
		const html = await print(slides, {}, { capture, failureLabel, maxCharacters: 41_000 });
		expect(notes(html)).toStrictEqual(['Slide 3 tooLarge']);
		expect(html?.match(/class="print-slide-page"/gu)).toHaveLength(3);
		expect(capture).toHaveBeenCalledTimes(3);
	});

	it('writes a picture that several slides show once', async () => {
		const background = `data:image/png;base64,${'A'.repeat(8000)}`;
		const slides = ['a', 'b', 'c'].map((id) => slide(id, [], { backgroundImage: background }));
		const html = (await print(slides)) ?? '';
		expect(html.split(background)).toHaveLength(2);
		const uses = [...html.matchAll(/<use href="#([^"]+)"/gu)].map((match) => match[1]);
		expect(uses).toHaveLength(2);
		for (const id of uses) expect(html).toContain(`<image id="${id}"`);
	});

	it('reports progress and stops at an abort', async () => {
		const abort = new AbortController();
		const onProgress = vi.fn((current: number) => {
			if (current === 1) abort.abort();
		});
		await expect(
			print(
				[slide('a', []), slide('b', []), slide('c', [])],
				{},
				{ onProgress, signal: abort.signal },
			),
		).rejects.toMatchObject({ name: 'AbortError' });
		expect(onProgress.mock.calls).toStrictEqual([
			[0, 3],
			[1, 3],
		]);
	});
});

describe('exportDeckSvgBlobs', () => {
	it('gives a file per slide with what the export noted', async () => {
		const slides = [
			slide('a', [{ id: 'p', type: 'picture', ...box, imageData: PIXEL }]),
			slide('b', [], { hidden: true }),
		];
		const files = await exportDeckSvgBlobs({ slides, ...size });
		expect(files.slideIndices).toStrictEqual([0]);
		expect(files.warnings).toStrictEqual([]);
		expect(files.blobs.map(({ type }) => type)).toStrictEqual(['image/svg+xml;charset=utf-8']);
	});
});

describe('openPendingPrint', () => {
	const ios = { userAgent: 'iPhone AppleWebKit' };

	it('opens a window inside the click only where a frame cannot print', () => {
		const close = vi.fn();
		const open = vi.spyOn(window, 'open').mockReturnValue({
			document: { open: vi.fn(), write: vi.fn(), close: vi.fn() },
			close,
		} as unknown as Window);
		openPendingPrint('Preparing', { env: { userAgent: 'Chrome' } });
		expect(open).not.toHaveBeenCalled();
		openPendingPrint('Preparing', { env: ios })?.cancel();
		expect(open).toHaveBeenCalledOnce();
		expect(close).toHaveBeenCalledOnce();
	});

	it('answers null when the window is blocked', () => {
		vi.spyOn(window, 'open').mockReturnValue(null);
		expect(openPendingPrint('Preparing', { env: ios })).toBeNull();
	});
});

describe('runPrintJob', () => {
	const text = { id: 't', type: 'text', ...box, text: 'Drawn' };
	const run = (slides: PptxSlide[], extra: Partial<PrintJobRun> = {}) =>
		runPrintJob(planned(slides), {
			title: 'Slides',
			preparingLabel: 'Preparing',
			failureLabel,
			deck: { slides, size },
			capture: vi.fn(async () => PIXEL),
			surface: 'window',
			...extra,
		});
	function waitingWindow() {
		const win = {
			closed: false,
			document: { open: vi.fn(), write: vi.fn(), close: vi.fn(), readyState: 'complete' },
			addEventListener: vi.fn(),
			removeEventListener: vi.fn(),
			focus: vi.fn(),
			print: vi.fn(),
			close: vi.fn(),
		};
		vi.spyOn(window, 'open').mockReturnValue(win as unknown as Window);
		return win;
	}

	it('calls the opener of a host inside the click', () => {
		const openPrintWindow = vi.fn(() => true);
		void run([slide('a', [text])], { host: { openPrintWindow } });
		expect(openPrintWindow).toHaveBeenCalledOnce();
	});

	it('points a host with charts, tables or fields at the form that waits', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		const openPrintWindow = vi.fn(() => true);
		await run([slide('a', [text])], { host: { openPrintWindow } });
		expect(warn).not.toHaveBeenCalled();
		const field = { ...text, textSegments: [{ text: '1', fieldType: 'slidenum', style: {} }] };
		await run([slide('a', [field]), slide('b', [field])], { host: { openPrintWindow } });
		expect(warn).toHaveBeenCalledExactlyOnceWith(expect.stringContaining('openPendingPrint'));
	});

	it('warns when the window of a host is blocked', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		await run([slide('a', [text])], { host: { openPrintWindow: () => false } });
		expect(warn).toHaveBeenCalledExactlyOnceWith(expect.stringContaining('blocked'));
	});

	it('prints a note for a notes page without a capture', async () => {
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const slides = [slide('a', []), slide('b', []), slide('c', [])];
		const plan = planPrintJob({ printWhat: 'notes' }, { slides, activeSlideIndex: 0 });
		if (!plan.ok) throw new Error(plan.reason);
		const openPrintWindow = vi.fn((_html: string) => true);
		await runPrintJob(plan, {
			title: 'Notes',
			preparingLabel: 'Preparing',
			failureLabel,
			deck: { slides, size },
			capture: async (index) => {
				if (index === 1) throw new Error('capture');
				return index === 2 ? 'data:,' : PIXEL;
			},
			surface: 'window',
			host: { openPrintWindow },
		});
		expect(notes(openPrintWindow.mock.calls[0]?.[0])).toStrictEqual([
			'Slide 2 failed',
			'Slide 3 failed',
		]);
	});

	it('keeps a picture of this page for the opener of a host', async () => {
		const openPrintWindow = vi.fn((_html: string) => true);
		const picture = { id: 'p', type: 'picture', ...box, imageData: 'blob:https://app.test/1' };
		await run([slide('a', [picture])], { host: { openPrintWindow } });
		expect(openPrintWindow.mock.calls[0]?.[0]).toContain('href="blob:https://app.test/1"');
	});

	it('opens a surface that waits before it draws, and prints on it later', async () => {
		const print = vi.fn((_html: string) => true);
		const openPendingPrint = vi.fn(() => ({ print, cancel: vi.fn() }));
		const done = run([slide('a', [text])], { host: { openPendingPrint } });
		expect(openPendingPrint).toHaveBeenCalledExactlyOnceWith('Preparing');
		expect(print).not.toHaveBeenCalled();
		await expect(done).resolves.toBe(true);
		expect(print.mock.calls[0]?.[0]).toContain('Drawn');
	});

	it('stops when the waiting window is closed', async () => {
		vi.useFakeTimers();
		try {
			const win = waitingWindow();
			const capture = vi.fn(async () => {
				win.closed = true;
				await new Promise((resolve) => setTimeout(resolve, 600));
				return PIXEL;
			});
			vi.spyOn(console, 'warn').mockImplementation(() => {});
			const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
			const done = run([slide('a', [linked]), slide('b', [linked])], { capture });
			await vi.waitFor(() => expect(capture).toHaveBeenCalledOnce());
			await vi.advanceTimersByTimeAsync(1000);
			await expect(done).resolves.toBe(false);
			expect(capture).toHaveBeenCalledOnce();
			// Only the text of the waiting window.
			expect(win.document.write).toHaveBeenCalledOnce();
		} finally {
			vi.useRealTimers();
		}
	});

	it('closes the waiting window when the caller aborts or a capture fails', async () => {
		const abort = new AbortController();
		const win = waitingWindow();
		const aborted = run([slide('a', [text])], { signal: abort.signal });
		abort.abort();
		await expect(aborted).rejects.toMatchObject({ name: 'AbortError' });
		expect(win.close).toHaveBeenCalledOnce();
		vi.spyOn(console, 'warn').mockImplementation(() => {});
		const capture = vi.fn(async () => Promise.reject(new Error('capture')));
		const broken = { ...slide('a', []), elements: undefined } as unknown as PptxSlide;
		await expect(run([broken], { capture })).rejects.toThrow('capture');
		expect(win.close).toHaveBeenCalledTimes(2);
	});
});

describe('sanitizeSlideSvg', () => {
	const page = (body: string) =>
		sanitizeSlideSvg(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`, 960, 540);

	it('refuses a <use> of another document, however it is written', () => {
		expect(page('<use href="#a"/>')).toContain('<use');
		for (const use of [
			'<use href="https://example.com/a.svg#b"/>',
			'<use x=">" href="https://example.com/a.svg#b"/>',
			'<use x=\'>\' xlink:href="https://example.com/a.svg#b"/>',
			'<use x=1 href=https://example.com/a.svg#b />',
			'<filter id="f"><feImage href="https://example.com/a.png"/></filter>',
		])
			expect(page(use), use).toBeUndefined();
	});
});
