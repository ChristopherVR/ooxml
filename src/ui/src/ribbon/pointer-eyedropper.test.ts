import { afterEach, describe, expect, it, vi } from 'vitest';
import { pickColorByClickFallback, sampleColorFromSlide } from './pointer-eyedropper';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

/** Sample over the innermost element of `markup`. */
function sample(markup: string): string | undefined {
	document.body.innerHTML = markup;
	let target: Element = document.body;
	while (target.firstElementChild) target = target.firstElementChild;
	vi.spyOn(document, 'elementFromPoint').mockReturnValue(target);
	return sampleColorFromSlide(5, 5)?.hex;
}

describe('the eyedropper that samples the page', () => {
	it('looks through a transparent text box to what is behind it', () => {
		expect(
			sample(
				'<div style="background-color: rgb(1, 2, 3)"><p style="fill: rgb(0, 0, 0)">a</p></div>',
			),
		).toBe('#010203');
		expect(
			sample(
				'<div style="background-color: rgb(1, 2, 3)"><p style="background-color: rgba(9, 9, 9, 0)"></p></div>',
			),
		).toBe('#010203');
	});

	it('takes the fill of a shape and never a black one that is not painted', () => {
		expect(sample('<svg><path style="fill: rgb(237, 125, 49)"></path></svg>')).toBe('#ed7d31');
		expect(sample('<svg><path style="fill: none; stroke: rgb(7, 8, 9)"></path></svg>')).toBe(
			'#070809',
		);
		expect(sample('<p style="fill: rgb(0, 0, 0); color: rgb(4, 5, 6)">a</p>')).toBe('#040506');
	});

	it('gives nothing for Escape, which the page does not see', async () => {
		const seen = vi.fn();
		document.body.addEventListener('keydown', seen);
		const picked = pickColorByClickFallback();
		document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		await expect(picked).resolves.toBeNull();
		expect(seen).not.toHaveBeenCalled();
		document.body.removeEventListener('keydown', seen);
	});
});
