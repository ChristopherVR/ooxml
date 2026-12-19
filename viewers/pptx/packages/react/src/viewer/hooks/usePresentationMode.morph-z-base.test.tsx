// @vitest-environment happy-dom
/**
 * Issue #1145: the loaded deck keeps layout and master shapes apart from the
 * slides, and `PresentationStage` paints them behind the slide's own elements
 * (`zIndex = templateElements.length + index`). This pins the WIRING: both
 * slides reach `buildMorphTransitionPlan` as they are painted, so those shapes
 * morph too and an element's index is its z-index. The journey maths itself is
 * covered in shared (`morph-z-order.test.ts`).
 */
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import React, { act, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

import { usePresentationMode } from './usePresentationMode';
import type { UsePresentationModeResult } from './usePresentationMode';

const buildMorphTransitionPlan = vi.hoisted(() => vi.fn());

vi.mock(import('ooxml-ui/pptx'), async (importOriginal) => {
	const actual = await importOriginal();
	buildMorphTransitionPlan.mockImplementation(actual.buildMorphTransitionPlan);
	return { ...actual, buildMorphTransitionPlan };
});

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	buildMorphTransitionPlan.mockClear();
	templates = templateElementsBySlideId;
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

function shape(id: string): PptxElement {
	return { id, type: 'shape', x: 0, y: 0, width: 100, height: 100 } as PptxElement;
}

const slides: PptxSlide[] = [
	{ id: 's1', rId: 'rId1', elements: [shape('a')] } as PptxSlide,
	{
		id: 's2',
		rId: 'rId2',
		elements: [shape('b')],
		transition: { type: 'morph', duration: 500 },
	} as PptxSlide,
];

const templateElementsBySlideId: Record<string, PptxElement[]> = {
	s1: [shape('layout-1')],
	s2: [shape('layout-2'), shape('layout-3'), shape('layout-4')],
};

let templates = templateElementsBySlideId;
let latest: UsePresentationModeResult | undefined;

function Harness(): React.ReactElement {
	const containerRef = useRef<HTMLDivElement | null>(null);
	latest = usePresentationMode({
		mode: 'present',
		slides,
		templateElementsBySlideId: templates,
		visibleSlideIndexes: [0, 1],
		activeSlideIndex: 0,
		containerRef,
		onSetMode: () => {},
		onSetActiveSlideIndex: () => {},
	});
	return <div ref={containerRef} />;
}

describe('usePresentationMode morph of template shapes', () => {
	it('hands both slides to the morph plan with their template shapes behind their own', () => {
		act(() => {
			root.render(<Harness />);
		});
		act(() => {
			latest?.movePresentationSlide(1);
		});
		expect(latest?.transitionOverlay?.transition.type).toBe('morph');
		const [outgoing, incoming, ...rest] = buildMorphTransitionPlan.mock.lastCall as [
			PptxSlide,
			PptxSlide,
			...unknown[],
		];
		expect(outgoing.elements.map(({ id }) => id)).toStrictEqual(['layout-1', 'a']);
		expect(incoming.elements.map(({ id }) => id)).toStrictEqual([
			'layout-2',
			'layout-3',
			'layout-4',
			'b',
		]);
		expect(rest).toStrictEqual([500, 'object', {}]);
	});

	it('animates a layout shape from its place on the leaving layout', () => {
		const badge = (id: string, x: number): PptxElement =>
			({ ...shape(id), name: '!!badge', x }) as PptxElement;
		templates = { s1: [badge('layout-1', 0)], s2: [badge('layout-2', 500)] };
		act(() => {
			root.render(<Harness />);
		});
		act(() => {
			latest?.movePresentationSlide(1);
		});
		expect(latest?.morphPlan?.incomingAnimations.has('layout-2')).toBeTruthy();
		expect(latest?.presentationElementStates.get('layout-2')?.cssAnimation).toMatch(/morph/u);
	});

	it('hands the slide size to the morph plan, the camera a turning flip is seen through', () => {
		function Sized(): React.ReactElement {
			const containerRef = useRef<HTMLDivElement | null>(null);
			latest = usePresentationMode({
				mode: 'present',
				slides,
				templateElementsBySlideId,
				visibleSlideIndexes: [0, 1],
				activeSlideIndex: 0,
				canvasSize: { width: 960, height: 720 },
				containerRef,
				onSetMode: () => {},
				onSetActiveSlideIndex: () => {},
			});
			return <div ref={containerRef} />;
		}
		act(() => {
			root.render(<Sized />);
		});
		act(() => {
			latest?.movePresentationSlide(1);
		});
		expect(buildMorphTransitionPlan).toHaveBeenLastCalledWith(
			expect.objectContaining({ id: 's1' }),
			expect.objectContaining({ id: 's2' }),
			500,
			'object',
			{ slideSize: { width: 960, height: 720 } },
		);
	});
});
