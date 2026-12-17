// @vitest-environment happy-dom
import { createInitialPresentationSnapshot, MOBILE_PRESENTER_MAIN_PADDING } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, ViewportClientSize } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
/**
 * The phone console's slide fits the phone.
 *
 * It sat in a `max-w-[640px]` box that only fitted the width: in landscape the
 * slide stood taller than the screen. It now fits the pane the shared
 * `mobilePresenterLayout` gives it with the deck's aspect ratio, the width in
 * portrait and the width and height in landscape, beside the notes. The layout
 * measures through the shared `observeViewportClientSize`, stood in here with
 * the sizes a phone reports.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

const measured = vi.hoisted(() => ({
	host: { width: 0, height: 0 },
	pane: { width: 0, height: 0 },
}));

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	return {
		...actual,
		observeViewportClientSize: (
			element: HTMLElement,
			onSize: (size: ViewportClientSize) => void,
		) => {
			onSize(element.hasAttribute('data-pptx-mpresenter-main') ? measured.pane : measured.host);
			return () => undefined;
		},
	};
});

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
	}),
}));

vi.mock(import('./ScaledSlidePreview'), () => ({
	ScaledSlidePreview: (props: { slide: PptxSlide }) => <div data-preview-slide={props.slide.id} />,
}));

const { MobilePresenterView } = await import('./MobilePresenterView');

const PAD = MOBILE_PRESENTER_MAIN_PADDING * 2;
let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
	vi.restoreAllMocks();
});

function renderAt(
	host: ViewportClientSize,
	pane: ViewportClientSize,
	ink: {
		snapshot?: PresentationSnapshot;
		onUpdateSnapshot?: (patch: Partial<PresentationSnapshot>) => void;
	} = {},
): HTMLElement {
	measured.host = host;
	measured.pane = pane;
	act(() => {
		root.render(
			<MobilePresenterView
				slides={[{ id: 'a', slideNumber: 1, elements: [] } as unknown as PptxSlide]}
				currentSlideIndex={0}
				canvasSize={{ width: 960, height: 540 }}
				templateElements={[]}
				presentationStartTime={null}
				onMovePresentationSlide={() => undefined}
				onExit={() => undefined}
				{...ink}
			/>,
		);
	});
	return container.querySelector<HTMLElement>('[data-pptx-presenter-slide]')!;
}

const orientation = () =>
	container.querySelector<HTMLElement>('[data-pptx-mpresenter-orientation]')?.dataset
		.pptxMpresenterOrientation;

describe('the phone presenter slide fit', () => {
	it('fits a 360px-wide phone in portrait with the deck aspect', () => {
		const box = renderAt({ width: 360, height: 740 }, { width: 360, height: 213 });
		expect(orientation()).toBe('portrait');
		const width = Number.parseFloat(box.style.width);
		const height = Number.parseFloat(box.style.height);
		expect(width).toBeCloseTo(360 - PAD);
		expect(width).toBeLessThanOrEqual(360);
		expect(width / height).toBeCloseTo(960 / 540);
	});

	it('fits the height in landscape, beside the notes', () => {
		const box = renderAt({ width: 740, height: 360 }, { width: 600, height: 296 });
		expect(orientation()).toBe('landscape');
		const host = container.querySelector<HTMLElement>('[data-pptx-mpresenter-orientation]')!;
		expect(host.style.display).toBe('grid');
		expect(Number.parseFloat(box.style.height)).toBeCloseTo(296 - PAD);
		expect(Number.parseFloat(box.style.width)).toBeLessThanOrEqual(600 - PAD);
		expect(Number.parseFloat(box.style.width) / Number.parseFloat(box.style.height)).toBeCloseTo(
			960 / 540,
		);
	});

	it('maps an ink point to the same fraction of the fitted slide', () => {
		const patches: Partial<PresentationSnapshot>[] = [];
		const box = renderAt(
			{ width: 360, height: 740 },
			{ width: 360, height: 213 },
			{
				snapshot: {
					...createInitialPresentationSnapshot(),
					pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
				},
				onUpdateSnapshot: (patch) => patches.push(patch),
			},
		);
		const width = Number.parseFloat(box.style.width);
		const height = Number.parseFloat(box.style.height);
		vi.spyOn(box, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 12, y: 120, width, height }),
		);
		const at = (type: string, fx: number, fy: number, buttons = 1) =>
			new PointerEvent(type, {
				bubbles: true,
				clientX: 12 + width * fx,
				clientY: 120 + height * fy,
				buttons,
				pointerId: 1,
			});
		act(() => {
			box.dispatchEvent(at('pointerdown', 0.25, 0.5));
			box.dispatchEvent(at('pointermove', 0.75, 0.25));
			box.dispatchEvent(at('pointerup', 0.75, 0.25, 0));
		});
		const points = patches.at(-1)?.inkStrokes?.[0]?.points ?? [];
		expect(points).toHaveLength(2);
		expect(points[0]?.x).toBeCloseTo(0.25);
		expect(points[0]?.y).toBeCloseTo(0.5);
		expect(points[1]?.x).toBeCloseTo(0.75);
		expect(points[1]?.y).toBeCloseTo(0.25);
	});
});
