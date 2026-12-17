/**
 * presentation-annotation-overlay.component.test.ts: the slide-show laser dot,
 * Angular binding.
 *
 * No Angular TestBed (see `vitest.config.ts`): the component is instantiated
 * directly with a stub service and its `zoom` input stubbed as a signal.
 * Pins #1137: the dot is a fixed pixel size and round whatever the slide's
 * zoom or aspect, drawn beside the ink SVG rather than inside it.
 */
import { Injector, runInInjectionContext, signal } from '@angular/core';
import type { InputSignal } from '@angular/core';
import { LASER_POINTER_DOT_SIZE_PX } from 'ooxml-ui/pptx';
import type { CanvasSize } from 'ooxml-ui/pptx';
import { describe, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';
import { PresentationAnnotationOverlayComponent } from './presentation-annotation-overlay.component';
import { PresentationAnnotationsService } from './presentation-annotations.service';

function createOverlay(
	zoom: number,
	canvasSize: CanvasSize,
): PresentationAnnotationOverlayComponent {
	const overlay = runInInjectionContext(
		Injector.create({
			providers: [{ provide: PresentationAnnotationsService, useValue: {} }],
		}),
		() => new PresentationAnnotationOverlayComponent(),
	);
	Object.assign(overlay, {
		zoom: signal(zoom) as unknown as InputSignal<number>,
		canvasSize: signal(canvasSize) as unknown as InputSignal<CanvasSize>,
	});
	return overlay;
}

describe('presentationAnnotationOverlayComponent laser dot', () => {
	it.each([
		{ zoom: 2, canvasSize: { width: 960, height: 540 } },
		{ zoom: 0.5, canvasSize: { width: 720, height: 540 } },
	])(
		'is a fixed-size round dot at zoom $zoom ($canvasSize.width x $canvasSize.height)',
		({ zoom, canvasSize }) => {
			const style = createOverlay(zoom, canvasSize)['laserDotStyle'](100, 50);

			expect(style.width).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
			expect(style.height).toBe(style.width);
			expect(style.borderRadius).toBe('50%');
			expect(style.left).toBe(`${100 * zoom}px`);
			expect(style.top).toBe(`${50 * zoom}px`);
		},
	);

	it('draws the dot beside the ink SVG, not inside it', () => {
		const source = componentSource(
			import.meta.dirname,
			'presentation-annotation-overlay.component.ts',
		);
		expect(source.indexOf('pptx-ng-laser-dot', source.indexOf('</svg>'))).toBeGreaterThan(-1);
		expect(source).not.toMatch(/<circle/u);
		// The marker the framework-neutral browser spec finds the dot by.
		expect(source).toMatch(/class="pptx-ng-laser-dot" data-pptx-laser/u);
	});
});
