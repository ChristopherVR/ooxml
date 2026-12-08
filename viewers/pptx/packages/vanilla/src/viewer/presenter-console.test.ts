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
import { PRESENT_BLACKOUT_Z } from 'ooxml-ui/pptx';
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

	expect(container.querySelectorAll('polyline')).toHaveLength(1);
	expect(container.querySelector('[data-pptx-blackout]')?.parentElement).toBe(container);

	renderAudienceEffects(container, effects, { blackoutContainer: slide });

	expect(container.querySelectorAll('polyline')).toHaveLength(0);
	expect(container.querySelector('[data-pptx-blackout]')?.parentElement).toBe(slide);
});
