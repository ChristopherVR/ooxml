// @vitest-environment happy-dom
import { LASER_POINTER_DOT_SIZE_PX } from 'ooxml-ui/pptx';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { PresentationAnnotationOverlay } from './PresentationAnnotationOverlay';
import type { PresentationAnnotationOverlayProps } from './PresentationAnnotationOverlay';

/**
 * Pins the repoint onto the shared `buildStrokePathD` / `cursorForTool`
 * (packages/shared/src/render/annotation-overlay.ts): the stroke path `d`
 * attribute and the overlay cursor must still match what the formerly-private
 * local copies produced.
 */

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

function baseProps(overrides: Partial<PresentationAnnotationOverlayProps> = {}) {
	return {
		canvasSize: { width: 960, height: 540 },
		editorScale: 1,
		presentationTool: 'pen',
		blackout: 'none',
		annotationStrokes: [
			{
				id: 's1',
				points: [
					{ x: 0, y: 0 },
					{ x: 10, y: 5 },
				],
				color: '#ff0000',
				width: 2,
				opacity: 1,
			},
		],
		currentStroke: null,
		laserPosition: null,
		onPointerDown: () => {},
		onPointerMove: () => {},
		onPointerUp: () => {},
		onLaserMove: () => {},
		onLaserLeave: () => {},
		onEraseAtPoint: () => {},
		...overrides,
	} as unknown as PresentationAnnotationOverlayProps;
}

describe('presentationAnnotationOverlay', () => {
	it('builds the stroke path d attribute via the shared buildStrokePathD', () => {
		act(() => root.render(<PresentationAnnotationOverlay {...baseProps()} />));
		const path = container.querySelector('path');

		expect(path?.getAttribute('d')).toBe('M 0 0 L 10 5');
	});

	it('resolves the cursor style via the shared cursorForTool', () => {
		act(() =>
			root.render(<PresentationAnnotationOverlay {...baseProps({ presentationTool: 'laser' })} />),
		);
		const overlay = container.querySelector('[data-pptx-annotation-overlay]') as HTMLElement;
		expect(overlay.style.cursor).toBe('none');

		act(() =>
			root.render(<PresentationAnnotationOverlay {...baseProps({ presentationTool: 'pen' })} />),
		);
		const overlayPen = container.querySelector('[data-pptx-annotation-overlay]') as HTMLElement;
		expect(overlayPen.style.cursor).toBe('crosshair');
		// A stroke by touch must not become a pan of the slide halfway.
		expect(overlayPen.style.touchAction).toBe('none');
	});

	it.each([
		{ canvasSize: { width: 960, height: 540 }, editorScale: 2 },
		{ canvasSize: { width: 720, height: 540 }, editorScale: 0.5 },
	])(
		'draws the laser as a fixed-size round dot whatever the slide size ($canvasSize.width x $canvasSize.height at $editorScale)',
		({ canvasSize, editorScale }) => {
			act(() =>
				root.render(
					<PresentationAnnotationOverlay
						{...baseProps({
							presentationTool: 'laser',
							canvasSize,
							editorScale,
							laserPosition: { x: 100, y: 50 },
						})}
					/>,
				),
			);
			const dot = container.querySelector<HTMLElement>('[data-pptx-laser]')!;

			expect(dot.closest('svg')).toBeNull();
			expect(dot.style.width).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
			expect(dot.style.height).toBe(dot.style.width);
			expect(dot.style.borderRadius).toBe('50%');
			expect(dot.style.left).toBe(`${100 * editorScale}px`);
			expect(dot.style.top).toBe(`${50 * editorScale}px`);
		},
	);
});
