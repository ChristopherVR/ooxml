// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { createLiveColorInput, handleLiveColorEvent } from './live-color-input';
import { showMixedControl } from './inspector/mixed-control';

interface Style {
	color: string;
}

let input: HTMLInputElement;

beforeEach(() => {
	input = document.createElement('input');
	input.type = 'color';
	document.body.append(input);
	// Nothing keeps the focus while jsdom reports a blur.
	vi.spyOn(document, 'hasFocus').mockReturnValue(true);
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

/** The colour box of a selection whose first element is `color`, and the edits made through it. */
function box(color: string, mixed: boolean): string[] {
	let style: Style = { color };
	const committed: string[] = [];
	const control = createLiveColorInput<Style, Partial<Style>>({
		read: () => ({ key: 'a', color: style.color, value: style }),
		patch: (_value, hex) => ({ color: hex }),
		lookup: () => style,
		preview(patch) {
			style = { ...style, ...patch };
			// The shade is on every element now: the box is not mixed any more.
			showMixedControl(input, false, 'Mixed');
		},
		commit: (_patch, _key, hex) => committed.push(hex),
		remember: () => undefined,
	});
	for (const type of ['input', 'change', 'blur']) {
		input.addEventListener(type, (event) => handleLiveColorEvent(control, event));
	}
	input.value = color;
	showMixedControl(input, mixed, 'Mixed');
	return committed;
}

/** What a browser does with a pick: no event for the colour the input holds. */
function pickColor(...shades: string[]): void {
	let moved = false;
	for (const shade of shades) {
		if (input.value !== shade) {
			input.value = shade;
			moved = true;
			input.dispatchEvent(new Event('input', { bubbles: true }));
		}
	}
	if (moved) {
		input.dispatchEvent(new Event('change', { bubbles: true }));
	}
}

describe('a pick in a colour box of several colours', () => {
	it("gives the others the first element's colour", () => {
		const committed = box('#ff0000', true);
		input.click();
		pickColor('#ff0000');
		expect(committed).toStrictEqual(['#ff0000']);
	});

	it('counts a drag that ends on that colour as a pick', () => {
		const committed = box('#ff0000', true);
		input.click();
		pickColor('#00ff00', '#ff0000');
		expect(committed).toStrictEqual(['#ff0000']);
	});

	it('changes nothing, and keeps its colour, when the picker is left without a pick', () => {
		const committed = box('#ff0000', true);
		input.click();
		expect(input.value).not.toBe('#ff0000');
		input.dispatchEvent(new FocusEvent('blur'));
		expect(input.value).toBe('#ff0000');
		expect(committed).toStrictEqual([]);
	});

	it('leaves a box of one colour as it is', () => {
		const committed = box('#ff0000', false);
		input.click();
		expect(input.value).toBe('#ff0000');
		pickColor('#00ff00', '#ff0000');
		expect(committed).toStrictEqual([]);
	});

	it('takes the next pick for one of a single colour', () => {
		const committed = box('#ff0000', true);
		input.click();
		pickColor('#ff0000');
		input.dispatchEvent(new FocusEvent('blur'));
		input.click();
		pickColor('#00ff00', '#ff0000');
		expect(committed).toStrictEqual(['#ff0000']);
	});
});
