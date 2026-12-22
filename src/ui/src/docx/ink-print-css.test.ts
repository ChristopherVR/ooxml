import { expect, it } from 'vitest';
import css from './styles/document.css?raw';

it('hides ink on the screen only, so it prints', () => {
	const rule = css.indexOf('[data-hide-ink]');
	const before = css.slice(0, rule);
	const screen = before.lastIndexOf('@media screen');
	expect(screen).toBeGreaterThan(-1);
	const between = before.slice(screen);
	expect(between.split('{').length - between.split('}').length).toBe(1);
	expect(css.indexOf('[data-hide-ink]', rule + 1)).toBe(-1);
});
