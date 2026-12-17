// @vitest-environment happy-dom
/**
 * The presenter's ink and laser, mirrored onto the audience display. The
 * snapshot carries fractions of the SLIDE, so the mirror is drawn in the slide
 * box: placed over a letterboxed display it drifted off the content it marks.
 */
import { LASER_POINTER_DOT_SIZE_PX, PRESENTER_MIRROR_Z } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';

import { PresentationAudienceEffects } from './PresentationAudienceEffects';
import { PresentationInkMirror } from './PresentationInkMirror';

function snapshot(overrides: Partial<PresentationSnapshot> = {}): PresentationSnapshot {
	return {
		blackout: 'none',
		slideIndex: 0,
		subtitlesVisible: false,
		...overrides,
	} as PresentationSnapshot;
}

function render(node: React.ReactElement): HTMLElement {
	const host = document.createElement('div');
	host.innerHTML = renderToStaticMarkup(node);
	return host;
}

const pen = {
	id: 'a',
	slideIndex: 0,
	tool: 'pen' as const,
	color: '#000',
	width: 4,
	points: [
		{ x: 0, y: 0 },
		{ x: 1, y: 1 },
	],
};

describe('PresentationInkMirror', () => {
	it('mirrors the laser as a fixed-size round dot placed by fraction of the slide', () => {
		const host = render(
			<PresentationInkMirror
				snapshot={snapshot({ pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' } })}
			/>,
		);
		const dot = host.querySelector<HTMLElement>('[data-pptx-laser]')!;
		expect(dot.style.width).toBe(`${LASER_POINTER_DOT_SIZE_PX}px`);
		expect(dot.style.height).toBe(dot.style.width);
		expect(dot.style.borderRadius).toBe('50%');
		expect(dot.style.left).toBe('25%');
		expect(dot.style.top).toBe('75%');
	});

	it('keeps mirrored ink a constant width in the stretched SVG, above the blackout', () => {
		const host = render(<PresentationInkMirror snapshot={snapshot({ inkStrokes: [pen] })} />);
		const path = host.querySelector('path')!;
		expect(path.getAttribute('vector-effect')).toBe('non-scaling-stroke');
		expect(path.getAttribute('stroke-width')).toBe('4');
		expect(path.getAttribute('d')).toBe('M 0 0 L 100 100');
		const layer = host.querySelector<HTMLElement>('[data-pptx-ink-mirror]')!;
		expect(layer.style.zIndex).toBe(String(PRESENTER_MIRROR_Z));
		expect(layer.style.pointerEvents).toBe('none');
	});

	it('draws nothing for an idle snapshot or while Ctrl+M hides the markup', () => {
		expect(render(<PresentationInkMirror snapshot={snapshot()} />).innerHTML).toBe('');
		expect(
			render(
				<PresentationInkMirror
					snapshot={snapshot({ inkStrokes: [pen], inkMarkupVisible: false })}
				/>,
			).querySelector('path'),
		).toBeNull();
	});

	it('is no longer part of the whole-screen effects layer', () => {
		const host = render(
			<PresentationAudienceEffects
				snapshot={snapshot({
					inkStrokes: [pen],
					pointer: { tool: 'laser', x: 0.5, y: 0.5, color: '#ef4444' },
				})}
			/>,
		);
		expect(host.querySelector('[data-pptx-laser]')).toBeNull();
		expect(host.querySelector('path')).toBeNull();
	});
});
