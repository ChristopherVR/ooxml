import {
	createInitialPresentationSnapshot,
	MOBILE_PRESENTER_INK_CONTROLS,
	PRESENTATION_PEN_WIDTH,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
// @vitest-environment happy-dom
/**
 * The phone console obeys the DESKTOP console's navigation rules.
 *
 * `PresenterNotesRail.test.tsx` pins those rules for the split-screen console:
 * Previous is dead only on the first slide, and Next is never dead, because
 * PowerPoint advances from the last slide to the end-of-show screen and then
 * out of the show. This layout was written against a near-duplicate helper
 * (`isLastSlide`) and disabled Next on the last slide, so the same deck
 * stranded a presenter on a phone and let them finish on a laptop.
 *
 * Both controls also carry `data-pptx-presenter-control`, the neutral contract
 * `e2e/presenter-view-parity.spec.ts` measures every binding through: without
 * it the phone console is invisible to the parity suite, which is how the
 * divergence survived a whole parity pass.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
	}),
}));

// The panes render whole slides through ResizeObserver-driven scaling; this
// layout's contract is the controls, so stand the preview in.
vi.mock(import('./ScaledSlidePreview'), () => ({
	ScaledSlidePreview: (props: { slide: PptxSlide }) => <div data-preview-slide={props.slide.id} />,
}));

const { MobilePresenterView } = await import('./MobilePresenterView');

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
});

function slide(id: string): PptxSlide {
	return { id, slideNumber: 1, elements: [] } as unknown as PptxSlide;
}

function renderConsole(
	slides: PptxSlide[],
	current: number,
	ink: {
		endOfShowVisible?: boolean;
		snapshot?: PresentationSnapshot;
		onUpdateSnapshot?: (patch: Partial<PresentationSnapshot>) => void;
	} = {},
): void {
	act(() => {
		root.render(
			<MobilePresenterView
				slides={slides}
				currentSlideIndex={current}
				canvasSize={{ width: 960, height: 540 }}
				templateElements={[]}
				presentationStartTime={null}
				onMovePresentationSlide={() => undefined}
				onExit={() => undefined}
				{...ink}
			/>,
		);
	});
}

function navButton(id: string): HTMLButtonElement | null {
	return container.querySelector<HTMLButtonElement>(`[data-pptx-presenter-control="${id}"]`);
}

describe('the phone presenter console', () => {
	it('shows the session timer, so a pause or reset on the desktop console holds here', () => {
		renderConsole([slide('a')], 0, {
			snapshot: { ...createInitialPresentationSnapshot(), paused: true, elapsedMs: 65_000 },
		});
		expect(container.textContent).toContain('01:05');
	});

	it('keeps the navigation row unselectable for quick presses', () => {
		renderConsole([slide('a')], 0);
		expect(navButton('next')?.parentElement?.classList.contains('select-none')).toBeTruthy();
	});

	it('disables Previous only on the first slide', () => {
		renderConsole([slide('a'), slide('b')], 0);
		expect(navButton('prev')?.disabled).toBeTruthy();

		renderConsole([slide('a'), slide('b')], 1);
		expect(navButton('prev')?.disabled).toBeFalsy();
	});

	it('never disables Next, including on the last slide', () => {
		renderConsole([slide('a'), slide('b')], 1);
		const next = navButton('next');
		expect(next).not.toBeNull();
		expect(next?.disabled).toBeFalsy();
	});

	it('says when the show has run past its last slide', () => {
		renderConsole([slide('a')], 0);
		expect(container.querySelector('[data-pptx-end-of-show]')).toBeNull();
		renderConsole([slide('a')], 0, { endOfShowVisible: true });
		expect(container.querySelector('[data-pptx-end-of-show]')).not.toBeNull();
	});

	it('never disables Next on a one-slide deck either', () => {
		// The predicate that was wrong, `isLastSlide(0, 1)`, is true here.
		renderConsole([slide('a')], 0);
		expect(navButton('next')?.disabled).toBeFalsy();
	});
});

/**
 * The phone console draws. It had no ink capture at all, so a presenter on a
 * phone could arm nothing and the audience display had nothing to mirror. It
 * now carries the desktop strip's ink tools and captures on its slide box
 * through the shared `createPresenterInkInput`, like the desktop console.
 */
describe('the phone presenter console ink', () => {
	const armed = (tool: 'pen' | 'laser'): PresentationSnapshot => ({
		...createInitialPresentationSnapshot(),
		pointer: { tool, x: 0.5, y: 0.5, color: '#00ff00' },
	});
	function slideBox(): HTMLElement {
		const box = container.querySelector<HTMLElement>('[data-pptx-presenter-slide]')!;
		vi.spyOn(box, 'getBoundingClientRect').mockReturnValue(
			DOMRect.fromRect({ x: 100, y: 50, width: 400, height: 200 }),
		);
		return box;
	}
	function pointer(type: string, x: number, y: number, buttons = 1): PointerEvent {
		return new PointerEvent(type, { bubbles: true, clientX: x, clientY: y, buttons, pointerId: 1 });
	}

	afterEach(() => {
		vi.restoreAllMocks();
	});

	it('draws a pen stroke measured against the slide box', () => {
		const update = vi.fn<(patch: Partial<PresentationSnapshot>) => void>();
		renderConsole([slide('a')], 0, { snapshot: armed('pen'), onUpdateSnapshot: update });
		const box = slideBox();
		act(() => {
			box.dispatchEvent(pointer('pointerdown', 200, 100));
			box.dispatchEvent(pointer('pointermove', 300, 150));
			box.dispatchEvent(pointer('pointerup', 300, 150, 0));
		});
		const strokes = update.mock.calls.at(-1)?.[0].inkStrokes;
		expect(strokes).toHaveLength(1);
		expect(strokes?.[0]).toMatchObject({
			tool: 'pen',
			color: '#00ff00',
			width: PRESENTATION_PEN_WIDTH,
			points: [
				{ x: 0.25, y: 0.25 },
				{ x: 0.5, y: 0.5 },
			],
		});
	});

	it('moves the laser and mirrors the snapshot ink on its slide', () => {
		const update = vi.fn<(patch: Partial<PresentationSnapshot>) => void>();
		renderConsole([slide('a')], 0, {
			snapshot: {
				...armed('laser'),
				inkStrokes: [
					{
						id: 'i',
						slideIndex: 0,
						tool: 'pen',
						color: '#000',
						width: 3,
						points: [
							{ x: 0, y: 0 },
							{ x: 1, y: 1 },
						],
					},
				],
			},
			onUpdateSnapshot: update,
		});
		const box = slideBox();
		act(() => {
			box.dispatchEvent(pointer('pointermove', 200, 200, 0));
		});
		expect(update.mock.calls.at(-1)?.[0].pointer).toMatchObject({
			tool: 'laser',
			x: 0.25,
			y: 0.75,
		});
		expect(box.querySelector('[data-pptx-ink-mirror] path')).not.toBeNull();
		expect(box.querySelector('[data-pptx-laser]')).not.toBeNull();
	});

	it('arms the tools from the desktop strip, limited to the ink tools', () => {
		const update = vi.fn<(patch: Partial<PresentationSnapshot>) => void>();
		renderConsole([slide('a')], 0, { snapshot: armed('pen'), onUpdateSnapshot: update });
		const strip = container.querySelector('pptx-ui-presenter-console')!;
		const ids = [
			...strip.shadowRoot!.querySelectorAll<HTMLElement>('[data-pptx-presenter-control]'),
		].map((node) => node.dataset.pptxPresenterControl);
		expect(ids).toStrictEqual([...MOBILE_PRESENTER_INK_CONTROLS]);
		const control = (id: string) =>
			strip.shadowRoot!.querySelector<HTMLButtonElement>(`[data-pptx-presenter-control="${id}"]`)!;
		expect(control('pen').getAttribute('aria-pressed')).toBe('true');
		expect(control('pen').getAttribute('aria-label')).toBe(translationsEn['pptx.presentation.pen']);
		act(() => control('highlighter').click());
		expect(update.mock.calls.at(-1)?.[0].pointer).toMatchObject({ tool: 'highlighter' });
		act(() => control('pen').click());
		expect(update.mock.calls.at(-1)?.[0].pointer).toMatchObject({ tool: 'none' });
	});
});
