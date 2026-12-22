// @vitest-environment jsdom
//
// jsdom gives DOMPurify a window, so the printed pages are sanitised for real.
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { openPendingPrint } from './print-frame';
import { planPrintJob } from './print-job';
import type { PrintJobPlan } from './print-job';
import { exportDeckSvgBlobs } from './svg-file';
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
				{ ...slide('a', [field]), slideNumber: 5 },
				{ ...slide('b', [field]), slideNumber: 6 },
			],
			{ theme: { fontScheme: { minorFont: { latin: 'Deck Body Font' } } }, firstSlideNumber: 5 },
		);
		expect(html).toContain('Deck Body Font');
		expect(html).toMatch(/>5<[\s\S]*>6</u);
	});

	it('writes a picture held at a blob: address into the document', async () => {
		vi.stubGlobal(
			'fetch',
			vi.fn(async () => new Response(new Blob([new Uint8Array([1, 2, 3])], { type: 'image/png' }))),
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

	it('hands over to the captured slides when something would be missing', async () => {
		const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
		const linked = { id: 'p', type: 'picture', ...box, imageData: 'https://example.com/a.png' };
		await expect(print([slide('a', [linked])])).resolves.toBeUndefined();
		await expect(
			print([{ ...slide('a', []), elements: undefined } as unknown as PptxSlide]),
		).resolves.toBeUndefined();
		expect(warn).toHaveBeenCalledTimes(2);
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
