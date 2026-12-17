/**
 * Audience effects are painted over the running show, so none of them may
 * accept pointer input.
 *
 * The blackout sheet is the one that bites: PowerPoint advances the show when
 * the presenter clicks a blanked screen, and the shared blackboard rules raise
 * the ink overlay ABOVE the blackout while blanked so strokes stay visible. A
 * sheet that swallowed presses would strand a blacked-out show with nothing
 * clickable, which is exactly what three of the five bindings shipped.
 */
import { LASER_POINTER_DOT_SIZE_PX, PRESENT_BLACKOUT_Z, PRESENTER_MIRROR_Z } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { beforeEach, describe, expect, it, test } from 'vitest';

import { renderAudienceEffects } from './presenter-console';

function snapshot(overrides: Partial<PresentationSnapshot> = {}): PresentationSnapshot {
	return {
		blackout: 'none',
		slideIndex: 0,
		subtitlesVisible: false,
		...overrides,
	} as PresentationSnapshot;
}

describe('renderAudienceEffects', () => {
	let container: HTMLElement;

	beforeEach(() => {
		container = document.createElement('div');
		document.body.append(container);
	});

	it('paints nothing while the show is live', () => {
		renderAudienceEffects(container, snapshot());

		expect(container.querySelector('[data-pptx-blackout]')).toBeNull();
	});

	it('stacks the blackout sheet at the shared level and lets presses through it', () => {
		renderAudienceEffects(container, snapshot({ blackout: 'black' }));

		const blackout = container.querySelector<HTMLElement>('[data-pptx-blackout]');
		expect(blackout).not.toBeNull();
		expect(blackout?.style.zIndex).toBe(String(PRESENT_BLACKOUT_Z));
		expect(blackout?.style.pointerEvents).toBe('none');
	});

	it('replaces the previous effects rather than stacking a second sheet', () => {
		renderAudienceEffects(container, snapshot({ blackout: 'black' }));
		renderAudienceEffects(container, snapshot({ blackout: 'white' }));

		expect(container.querySelectorAll('[data-pptx-blackout]')).toHaveLength(1);
	});
});

test('mirrors one stroke for the audience, but leaves local ink to the input surface', () => {
	const container = document.createElement('div');
	const slide = document.createElement('div');
	container.append(slide);
	const effects = snapshot({
		blackout: 'black',
		inkStrokes: [
			{
				id: 'stroke',
				slideIndex: 0,
				tool: 'pen',
				color: '#ef4444',
				width: 2.5,
				points: [
					{ x: 0.1, y: 0.1 },
					{ x: 0.6, y: 0.6 },
				],
			},
		],
	});

	renderAudienceEffects(container, effects);

	expect(container.querySelectorAll('[data-pptx-ink-mirror] path')).toHaveLength(1);
	expect(container.querySelector('[data-pptx-blackout]')?.parentElement).toBe(container);

	renderAudienceEffects(container, effects, { blackoutContainer: slide });

	expect(container.querySelectorAll('[data-pptx-ink-mirror] path')).toHaveLength(0);
	expect(container.querySelector('[data-pptx-blackout]')?.parentElement).toBe(slide);
});

test('draws the mirrored ink and laser in the letterboxed slide box, not over the display', () => {
	// A square display with a 16:9 slide letterboxed in its middle: the snapshot
	// holds fractions of the SLIDE, so the mirror must be placed in the slide box.
	const display = document.createElement('div');
	const slideBox = document.createElement('div');
	Object.assign(slideBox.style, { position: 'relative', width: '1000px', height: '562.5px' });
	display.append(slideBox);
	const effects = snapshot({
		blackout: 'black',
		subtitlesVisible: true,
		caption: 'live',
		pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
		inkStrokes: [
			{
				id: 'stroke',
				slideIndex: 0,
				tool: 'highlighter',
				color: '#ff0',
				width: 14,
				points: [
					{ x: 0, y: 0 },
					{ x: 1, y: 1 },
				],
			},
		],
	});

	renderAudienceEffects(display, effects, undefined, slideBox);

	const laser = display.querySelector<HTMLElement>('[data-pptx-laser]')!;
	expect(slideBox.contains(laser)).toBeTruthy();
	expect(laser.style.left).toBe('25%');
	expect(laser.style.top).toBe('75%');
	expect(laser.style.width).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
	const path = slideBox.querySelector('[data-pptx-ink-mirror] path')!;
	expect(path.getAttribute('d')).toBe('M 0 0 L 100 100');
	expect(path.getAttribute('vector-effect')).toBe('non-scaling-stroke');
	expect(path.getAttribute('opacity')).toBe('0.4');
	expect(slideBox.querySelector<HTMLElement>('[data-pptx-ink-mirror]')?.style.zIndex).toBe(
		String(PRESENTER_MIRROR_Z),
	);
	// The blank screen and the caption still cover the whole display.
	expect(display.querySelector('[data-pptx-blackout]')?.parentElement).toBe(display);
	expect(display.querySelector('.caption')?.parentElement).toBe(display);

	// A repaint replaces the mirror rather than stacking another one.
	renderAudienceEffects(display, { ...effects, inkMarkupVisible: false }, undefined, slideBox);
	expect(slideBox.querySelectorAll('[data-pptx-ink-mirror]')).toHaveLength(1);
	expect(slideBox.querySelector('[data-pptx-ink-mirror] path')).toBeNull();
});
